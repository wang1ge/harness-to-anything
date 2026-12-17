# 编排（M4）语义探针：配方、参数注入、回滚、断点续跑、per-app 授权、嵌套上限。
# 注意：本文件必须存成 UTF-8 with BOM（Windows PowerShell 5.1 按 GBK 解析无 BOM 脚本会乱码）。
#
# 为什么单独一个文件：
#   examples\benchmarks 那 138 条是全量回归，跑一轮 4~5 分钟；
#   编排语义都是"报错文本 / 结果字段"层面的断言，用基准的 ok 判定表达不出来
#   （回滚和 apps 守卫的成功恰恰是 ok:false），所以这里直接发 RPC 看 JSON。
#
# 用法（必须 Medium：要拉 Excel/Word/记事本宿主进程）：
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-orch.ps1
#   powershell ... -File scripts\test-orch.ps1 -Filter rollback     # 只跑名字含 rollback 的
#   powershell ... -File scripts\test-orch.ps1 -NoServe             # 复用 9336 上已有的守护进程
#
# 产物：artifacts\tmp\orch\serve.*.txt（守护进程日志）、artifacts\tmp\orch\last.json（最后一次响应）
param(
    [int]$Port = 9336,
    [string]$Filter = '',
    [switch]$NoServe
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$env:HTA_REPO = $root
if (-not $env:HTA_HOME) { $env:HTA_HOME = Join-Path $root '.tools\hta' }
if (-not $env:DOTNET_ROOT) { $env:DOTNET_ROOT = Join-Path $root '.tools\dotnet' }
if (-not $env:DOTNET_CLI_HOME) { $env:DOTNET_CLI_HOME = Join-Path $root '.tools\dotnet-home' }
if (-not $env:NUGET_PACKAGES) { $env:NUGET_PACKAGES = Join-Path $root '.tools\nuget' }

$outDir = Join-Path $root 'artifacts\tmp\orch'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$wall = [Diagnostics.Stopwatch]::StartNew()

# ---------- 守护进程：和 scripts\bench.ps1 同一套做法 ----------
# 直接跑仓库里的 hta.exe 会让 Excel/Word 变成低完整性（60 秒起不来一个窗口），
# 所以先把 bin 复制到 %LOCALAPPDATA%\hta\bin（复制件是 Medium）再跑；只在副本与本次
# 构建的 hta.dll + Hta.Core.dll 完全一致时才用副本，否则退回仓库 exe。
function Resolve-HtaExe([string]$root) {
    $bin = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows'
    $repoExe = Join-Path $bin 'hta.exe'
    $repoDll = Join-Path $bin 'hta.dll'
    $repoCore = Join-Path $bin 'Hta.Core.dll'
    if (-not (Test-Path $repoExe)) { throw '还没构建：先跑 scripts\build.cmd' }
    $run = Join-Path $env:LOCALAPPDATA 'hta\bin'
    $runExe = Join-Path $run 'hta.exe'
    $runDll = Join-Path $run 'hta.dll'
    $runCore = Join-Path $run 'Hta.Core.dll'
    try {
        New-Item -ItemType Directory -Force -Path $run | Out-Null
        $same = (Test-Path $runExe) -and (Test-Path $runDll) -and (Test-Path $runCore) -and
            ((Get-FileHash $repoDll -Algorithm SHA256).Hash -eq (Get-FileHash $runDll -Algorithm SHA256).Hash) -and
            ((Get-FileHash $repoCore -Algorithm SHA256).Hash -eq (Get-FileHash $runCore -Algorithm SHA256).Hash)
        if (-not $same) {
            Copy-Item -Path (Join-Path $bin '*') -Destination $run -Recurse -Force -ErrorAction Stop
            $same = ((Get-FileHash $repoDll -Algorithm SHA256).Hash -eq (Get-FileHash $runDll -Algorithm SHA256).Hash) -and
                ((Get-FileHash $repoCore -Algorithm SHA256).Hash -eq (Get-FileHash $runCore -Algorithm SHA256).Hash)
        }
        if ($same) { return $runExe }
    }
    catch { }
    return $repoExe
}

function Test-Port([int]$port) {
    try {
        $client = New-Object Net.Sockets.TcpClient
        $connected = $client.ConnectAsync('127.0.0.1', $port).Wait(400)
        $client.Close()
        return $connected
    }
    catch { return $false }
}

$htaExe = Resolve-HtaExe $root
$serveUrl = "http://127.0.0.1:$Port"
$serveProc = $null

if (-not $NoServe) {
    if (-not (Test-Port $Port)) {
        $serveOut = Join-Path $outDir 'serve.out.txt'
        $serveErr = Join-Path $outDir 'serve.err.txt'
        $serveProc = Start-Process -FilePath $htaExe `
            -ArgumentList @('serve', '--allow', 'destructive', '--http', '--port', "$Port") `
            -RedirectStandardOutput $serveOut -RedirectStandardError $serveErr -PassThru -NoNewWindow
        $ready = $false
        for ($i = 0; $i -lt 40; $i++) {
            Start-Sleep -Milliseconds 300
            if (Test-Port $Port) { $ready = $true; break }
        }
        if (-not $ready) {
            if ($serveProc) { try { $serveProc | Stop-Process -Force } catch { } }
            throw "守护进程没起来（见 $serveErr）"
        }
    }
}

$tokenFile = Join-Path $env:HTA_HOME 'token'
if (-not (Test-Path $tokenFile)) { throw "拿不到守护进程 token：$tokenFile 不存在" }
$script:token = ([IO.File]::ReadAllText($tokenFile)).Trim()

Add-Type -AssemblyName System.Net.Http
$script:http = New-Object System.Net.Http.HttpClient
$script:http.Timeout = [TimeSpan]::FromSeconds(120)
$script:http.DefaultRequestHeaders.Add('X-HTA-Token', $script:token)

function Send-Raw([string]$opsJson) {
    $envelope = '{"command":"run","token":"' + $script:token + '","ops":' + $opsJson +
        ',"opts":{"consent":"destructive","continueOnError":false}}'
    [IO.File]::WriteAllText((Join-Path $outDir 'last.json'), $envelope, (New-Object Text.UTF8Encoding($false)))
    $content = New-Object System.Net.Http.ByteArrayContent (,([Text.Encoding]::UTF8.GetBytes($envelope)))
    $content.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse('application/json; charset=utf-8')
    $resp = $script:http.PostAsync(($serveUrl + '/rpc'), $content).GetAwaiter().GetResult()
    $text = $resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
    if (-not $resp.IsSuccessStatusCode) { throw ("守护进程返回 HTTP {0}：{1}" -f [int]$resp.StatusCode, $text) }
    return ($text | ConvertFrom-Json)
}

function Send-Ops($ops) {
    $json = ConvertTo-Json -InputObject @($ops) -Depth 30 -Compress
    return Send-Raw $json
}

function Send-Script($scriptArgs) {
    $op = [ordered]@{ op = 'exec.script'; args = $scriptArgs }
    return Send-Ops @($op)
}

# ---------- 断言 ----------
$script:pass = 0; $script:fail = 0; $script:skip = 0

function Check([bool]$cond, [string]$message) {
    if (-not $cond) { throw $message }
}

function Check-Contains([string]$text, [string]$needle) {
    if ($null -eq $text -or $text.IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
        throw ("应包含「{0}」，实际：{1}" -f $needle, $text)
    }
}

function Check-NotContains([string]$text, [string]$needle) {
    if ($null -ne $text -and $text.IndexOf($needle, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
        throw ("不应包含「{0}」，实际：{1}" -f $needle, $text)
    }
}

# 失败原因可能在两条路上：顶层 error（脚本还没开始跑就报），或 results[0].error。
function Get-Error($resp) {
    if ($resp.PSObject.Properties['error'] -and $resp.error) { return [string]$resp.error }
    $first = @($resp.results)[0]
    if ($first -and $first.error) { return [string]$first.error }
    return ''
}

function Get-Steps($resp) {
    $first = @($resp.results)[0]
    if ($first -and $first.data -and $first.data.steps) { return @($first.data.steps) }
    return @()
}

function Case([string]$id, [string]$title, [scriptblock]$body) {
    if ($Filter -and $id -notlike "*$Filter*" -and $title -notlike "*$Filter*") { $script:skip++; return }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        & $body
        $script:pass++
        Write-Host ("PASS  {0,-24} {1,6:N0} ms  {2}" -f $id, $sw.ElapsedMilliseconds, $title) -ForegroundColor Green
    }
    catch {
        $script:fail++
        Write-Host ("FAIL  {0,-24} {1,6:N0} ms  {2}" -f $id, $sw.ElapsedMilliseconds, $title) -ForegroundColor Red
        Write-Host ("      " + $_.Exception.Message) -ForegroundColor DarkYellow
    }
}

function Get-ClipboardText() {
    $r = Send-Ops @([ordered]@{ op = 'clipboard.read' })
    return [string](@($r.results)[0].data.text)
}

function Set-ClipboardText([string]$text) {
    $null = Send-Ops @([ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = $text } })
}

# ---------- 用例 ----------
Write-Host ("编排语义探针：{0}" -f $serveUrl) -ForegroundColor Cyan

Case 'recipe-steps' '配方自带 steps 能一条命令跑完' {
    $r = Send-Script ([ordered]@{ recipe = 'clipboard.剪贴板文本' })
    Check ($r.ok -eq $true) ("应成功，实际：" + (Get-Error $r))
    $steps = Get-Steps $r
    Check ($steps.Count -eq 3) ("应 3 步，实际 {0}" -f $steps.Count)
    Check ([string]@($r.results)[0].data.recipe -ne '') '结果里应带 recipe 名'
    Check ($steps[0].status -eq 'ok') '第 1 步应 ok'
}

Case 'recipe-ops-only' '只列了 op 的配方要说清怎么补参数' {
    $r = Send-Script ([ordered]@{ recipe = 'excel.透视' })
    Check ($r.ok -eq $false) '只有 ops 的配方应拒绝执行'
    $err = Get-Error $r
    Check-Contains $err '只列了 op'
    Check-Contains $err '跑不起来'
}

Case 'recipe-many' '配方名太宽要列候选' {
    $r = Send-Script ([ordered]@{ recipe = 'excel' })
    Check ($r.ok -eq $false) '只给包名不应命中一条'
    Check-Contains (Get-Error $r) '匹配到 3 条配方'
}

Case 'args-inject' '按步号注入参数' {
    $r = Send-Script ([ordered]@{
            steps = @(
                [ordered]@{ op = 'clipboard.write' },
                [ordered]@{ op = 'clipboard.read' }
            )
            args  = [ordered]@{ '1' = [ordered]@{ text = 'INJ-A' } }
        })
    Check ($r.ok -eq $true) ('应成功，实际：' + (Get-Error $r))
    Check ((Get-ClipboardText) -eq 'INJ-A') '第 1 步应被注入 INJ-A'
}

Case 'rollback-undo' '出错时逆序执行 undo（undo 是步骤的兄弟字段）' {
    Set-ClipboardText 'BEFORE'
    $r = Send-Script ([ordered]@{
            steps = @(
                [ordered]@{
                    op   = 'clipboard.write'
                    args = [ordered]@{ text = 'FIRST' }
                    undo = [ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = 'UNDO-TARGET' } }
                },
                [ordered]@{ op = 'clipboard.read'; args = [ordered]@{ format = 'nope' } }
            )
        })
    Check ($r.ok -eq $false) '第 2 步失败，整体应失败'
    Check-Contains (Get-Error $r) '已回滚 1 步'
    Check ((Get-ClipboardText) -eq 'UNDO-TARGET') '撤销后剪贴板应为 UNDO-TARGET'
}

Case 'rollback-off' 'rollback=false 时不退' {
    Set-ClipboardText 'BEFORE'
    $r = Send-Script ([ordered]@{
            rollback = $false
            steps    = @(
                [ordered]@{
                    op   = 'clipboard.write'
                    args = [ordered]@{ text = 'FIRST' }
                    undo = [ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = 'UNDO-TARGET' } }
                },
                [ordered]@{ op = 'clipboard.read'; args = [ordered]@{ format = 'nope' } }
            )
        })
    Check ($r.ok -eq $false) '仍应失败'
    Check-NotContains (Get-Error $r) '已回滚'
    Check ((Get-ClipboardText) -eq 'FIRST') '关掉回滚后剪贴板应停在 FIRST'
}

Case 'checkpoint-resume' '断点续跑跳过已完成步骤' {
    $name = 'orch-case-resume'
    $ckFile = Join-Path $env:HTA_HOME ('scripts\' + $name + '.json')
    if (Test-Path $ckFile) { Remove-Item $ckFile -Force }
    $script1 = [ordered]@{
        checkpoint = $name
        steps      = @(
            [ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = 'CK-1' } },
            [ordered]@{ op = 'clipboard.read' }
        )
    }
    $r1 = Send-Script $script1
    Check ($r1.ok -eq $true) ('第一次应成功，实际：' + (Get-Error $r1))
    Check ([bool]@($r1.results)[0].data.resumed -eq $false) '第一次不应标记 resumed'
    Check ([int]@($r1.results)[0].data.skipped -eq 0) '第一次不应跳过'

    $r2 = Send-Script $script1
    Check ($r2.ok -eq $true) ('第二次应成功，实际：' + (Get-Error $r2))
    Check ([bool]@($r2.results)[0].data.resumed -eq $true) '第二次应标记 resumed'
    Check ([int]@($r2.results)[0].data.skipped -eq 2) '第二次应跳过 2 步'
    $steps2 = Get-Steps $r2
    Check ($steps2.Count -eq 2 -and $steps2[0].status -eq 'skipped') '第二次两步都应是 skipped'
}

Case 'checkpoint-fingerprint' '脚本改了断点就作废' {
    $name = 'orch-case-fingerprint'
    $ckFile = Join-Path $env:HTA_HOME ('scripts\' + $name + '.json')
    if (Test-Path $ckFile) { Remove-Item $ckFile -Force }
    $a = [ordered]@{
        checkpoint = $name
        steps      = @([ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = 'FP-A' } })
    }
    $b = [ordered]@{
        checkpoint = $name
        steps      = @([ordered]@{ op = 'clipboard.write'; args = [ordered]@{ text = 'FP-B' } })
    }
    $r1 = Send-Script $a
    Check ($r1.ok -eq $true) ('第一次应成功，实际：' + (Get-Error $r1))
    $r2 = Send-Script $b
    Check ($r2.ok -eq $true) ('改完应成功，实际：' + (Get-Error $r2))
    Check ([bool]@($r2.results)[0].data.resumed -eq $false) '脚本变了旧进度应作废'
    Check ([int]@($r2.results)[0].data.skipped -eq 0) '脚本变了不应跳过'
}

Case 'apps-guard' '声明只碰某包，越界要报错' {
    $r = Send-Script ([ordered]@{
            apps  = @('excel')
            steps = @([ordered]@{ op = 'clipboard.read' })
        })
    Check ($r.ok -eq $false) '越界应拒绝'
    $err = Get-Error $r
    Check-Contains $err '脚本声明只碰 excel'
    Check-Contains $err 'clipboard.read'
}

Case 'apps-unknown' '声明了没装的包要报错' {
    $r = Send-Script ([ordered]@{
            apps  = @('excel', 'nosuchapp')
            steps = @([ordered]@{ op = 'clipboard.read' })
        })
    Check ($r.ok -eq $false) '应拒绝'
    Check-Contains (Get-Error $r) 'nosuchapp'
}

Case 'nested-limit' '脚本嵌套最多 3 层' {
    $deep = '{"op":"clipboard.read"}'
    for ($i = 0; $i -lt 4; $i++) {
        $deep = '{"op":"exec.script","args":{"steps":[' + $deep + ']}}'
    }
    $r = Send-Raw ('[' + $deep + ']')
    Check ($r.ok -eq $false) '四层嵌套应拒绝'
    Check-Contains (Get-Error $r) '最多嵌套 3 层'
}

# ---------- 收尾 ----------
foreach ($f in @(Get-ChildItem -Path (Join-Path $env:HTA_HOME 'scripts') -Filter 'orch-*.json' -ErrorAction SilentlyContinue)) {
    Remove-Item $f.FullName -Force -ErrorAction SilentlyContinue
}
if ($serveProc) { try { $serveProc | Stop-Process -Force } catch { } }

Write-Host ''
Write-Host ("通过 {0} / {1}（跳过 {2} 组），用时 {3:N1} 秒" -f `
        $script:pass, ($script:pass + $script:fail), $script:skip, ($wall.ElapsedMilliseconds / 1000)) `
    -ForegroundColor $(if ($script:fail -eq 0) { 'Green' } else { 'Red' })
exit $(if ($script:fail -eq 0) { 0 } else { 1 })
