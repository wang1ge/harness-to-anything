# 浏览器包冒烟：装包 → 起守护进程 → 起浏览器 → 打开本地表单 → 填/选/点 → 读回结果 → 关掉
#
# 为什么要连守护进程（hta serve）：launch 和后面的 navigate/click 必须落在**同一个适配器实例**上
# ——要复用同一个会话、同一个 ref 表。而 `hta run` 是一次性进程，跑完会话就没了；
# 走 --via-http 后每条命令都落到守护进程里那一个适配器上。
#
# 为什么必须在普通 PowerShell（Medium）里跑：Low 完整性下 Chrome 直接崩、Edge 的调试端口
# 开得出来但很快消失（见 docs/browser.md §5）。
#
# 用法：
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-browser.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-browser.ps1 -Headless
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-browser.ps1 -BrowserExe "C:\Program Files\Google\Chrome\Application\chrome.exe"

param(
    [string]$BrowserExe = '',
    [switch]$Headless,
    [int]$Port = 9433,
    [int]$TimeoutSec = 60
)

# 注意：这里必须是 Continue 而不是 Stop——hta 每次都会往 stderr 打一行「低完整性」提示，
# Stop 下会被 PowerShell 当成 NativeCommandError 抛出，连 2>$null 都挡不住。
# 失败判定一律走下面显式的 throw 与 JSON 里的 ok 字段。
$ErrorActionPreference = 'Continue'
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo

$exe = Join-Path $repo 'src\Hta.Cli\bin\Debug\net10.0-windows\hta.exe'
$pkg = Join-Path $repo 'artifacts\packs\browser-0.1.0.htapkg'
$apps = Join-Path $repo 'artifacts\apps'
$tmp = Join-Path $repo 'artifacts\tmp'
$page = Join-Path $tmp 'browser-smoke.html'
$serveUrl = "http://127.0.0.1:$Port"

New-Item -ItemType Directory -Force -Path $apps, $tmp | Out-Null
# 整轮输出同时落到文件里：Write-Host 只在屏幕上，贴回来常常只剩尾巴，
# 排查「哪一步慢 / 哪个 op 重试了」时没证据（2026-12-11 实测）。
$script:logFile = Join-Path $tmp 'verify-browser.log'
try { Start-Transcript -Path $script:logFile -Force | Out-Null } catch { }
$env:HTA_APPS = $apps
# HTA_HOME 必须显式指到工作区里：低完整性下 %LOCALAPPDATA%\hta 不可写（实测
# 「没有权限：Access to the path '…\AppData\Local\hta\token' is denied.」），
# 而且签名信任列表是按 HTA_HOME 分账的，指到 .tools\hta 才能复用仓库里的 dev 公钥。
if (-not $env:HTA_HOME) { $env:HTA_HOME = (Join-Path $repo '.tools\hta') }
# 打开适配器的 TraceLine：浏览器连接的问题基本只能靠 trace 看清（连的是哪个 target、
# 每次 enable 的结果、连接为什么断）。守护进程把它写到 browser-serve.err.txt，失败时会打印末尾。
$env:HTA_TRACE = '1'
$env:TEMP = $tmp
$env:TMP = $tmp
if (-not $env:DOTNET_ROOT) { $env:DOTNET_ROOT = (Get-Command dotnet).Source | Split-Path -Parent }

if (-not (Test-Path $exe)) { throw "找不到 $exe，先跑 scripts\build.ps1" }

# exe 带 Low 完整性标签时，Windows 会把**从这里启动的进程**也压到 Low——即使父终端是
# Medium（实测：Medium 终端里直接跑仓库里的 hta.exe，doctor 报 integrity=Low，浏览器
# 于是起得来但页面是死的）。仓库里的 bin 是沙箱构建产物，都带这个标签。
# 复制一份到别处会按目标目录重新打标签，然后当场验证一次；还不行就把标签显式提到 Medium。
function Get-FileIntegrity([string]$Path) {
    $out = (icacls $Path 2>&1 | Out-String)
    if ($out -match 'Low Mandatory') { return 'Low' }
    if ($out -match 'Medium Mandatory') { return 'Medium' }
    if ($out -match 'High Mandatory') { return 'High' }
    return ''
}

function Resolve-RunnableExe([string]$Path) {
    $level = Get-FileIntegrity $Path
    if ($level -ne 'Low') { return $Path }

    $srcDir = Split-Path -Parent $Path
    # 复制到用户自己的 %LOCALAPPDATA%\Temp（不能用 $env:TEMP：本脚本上面把它改到了
    # artifacts\tmp，那是沙箱建的目录，同样带 Low 标签）。新复制的文件按目标目录继承
    # Medium，标签就干净了；实在不行再显式提一次，仍失败才报错。
    $destinations = @(
        (Join-Path $env:LOCALAPPDATA ('Temp\hta-bin-run-' + $PID)),
        (Join-Path $repo ('artifacts\bin-run-' + $PID))
    )
    $lastDir = $null
    foreach ($destDir in $destinations) {
        $lastDir = $destDir
        try {
            if (Test-Path $destDir) { Remove-Item $destDir -Recurse -Force -ErrorAction SilentlyContinue }
            New-Item -ItemType Directory -Force -Path $destDir -ErrorAction Stop | Out-Null
            Copy-Item (Join-Path $srcDir '*') $destDir -Recurse -Force -ErrorAction Stop
        } catch {
            continue
        }

        $destExe = Join-Path $destDir (Split-Path -Leaf $Path)
        $after = Get-FileIntegrity $destExe
        if ($after -eq 'Low') {
            icacls $destDir /setintegritylevel "(OI)(CI)M" /T *> $null
            $after = Get-FileIntegrity $destExe
        }
        if ($after -eq 'Low') { continue }
        Write-Host ("  仓库的 exe 带 Low 标签（沙箱构建产物），已复制到 {0} 再跑" -f $destDir) -ForegroundColor DarkYellow
        return $destExe
    }

    throw ("仓库里的 {0} 带 Low 完整性标签（沙箱构建产物），复制到 {1} 之后还是 Low、" +
        "提标签也失败。请在这个终端里跑 scripts\build.ps1（它会重打标签），" +
        "或对 bin 目录执行 icacls <bin> /setintegritylevel (OI)(CI)M /T。") -f (Split-Path -Leaf $Path), $lastDir
}

$exe = Resolve-RunnableExe $exe

$serveProc = $null
$serveToken = $null
# 收尾只杀我们自己起的：记下开跑前的 hta 进程，别把用户自己开着的守护进程/客户端一起杀了。
$htaBeforeIds = @(Get-Process hta -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)

function Invoke-Op {
    # 参数名不能叫 $Args：那是 PowerShell 的自动变量，绑定时直接报
    # 「无法将 System.Object[] 转换为 Hashtable」（2026-12-11 实测踩到）。
    param([string]$Op, [hashtable]$Spec = @{})
    $json = if ($Spec.Count -gt 0) { $Spec | ConvertTo-Json -Depth 8 -Compress } else { '{}' }
    # 为什么走 run + 临时文件，而不是「hta call <op> <json>」：Windows PowerShell 5.1
    # 往原生 exe 传带双引号的参数时会把引号吞掉（实测 hta 收到 {url:about:blank}，
    # 报「参数不是合法 JSON：'u' is an invalid start of a property name」）。
    $opFile = Join-Path $tmp 'browser-smoke-op.json'
    # 局部变量别叫 $spec：函数参数 $Spec 是强类型变量，大小写不敏感的同名赋值会被
    # 强制转成 Hashtable 而报错（2026-12-11 实测）。
    $opText = '[{"op":"' + $Op + '","args":' + $json + '}]'
    [IO.File]::WriteAllText($opFile, $opText, (New-Object Text.UTF8Encoding($false)))

    $runArgs = @('run', $opFile, '--allow-write', '--allow-destructive', '--via-http', '--url', $serveUrl)
    if ($serveToken) { $runArgs += @('--token', $serveToken) }
    # 2>&1：失败时 hta 只往 stderr 打「错误: …」，stdout 是空的。
    # 低完整性提示也是 stderr，所以从合并结果里挑最后一行以 { 开头的当 JSON。
    $raw = & $exe @runArgs 2>&1
    $lines = @($raw | ForEach-Object { "$_" })
    $text = ($lines | Where-Object { $_.TrimStart().StartsWith('{') } | Select-Object -Last 1)
    if (-not $text) {
        $detail = ($lines | Where-Object { $_ -notmatch '低完整性' } | Select-Object -Last 3) -join ' / '
        throw "$Op 没有返回 JSON：$detail"
    }
    $resp = $null
    try { $resp = $text | ConvertFrom-Json } catch { throw "$Op 的输出不是 JSON：$text" }
    if (-not $resp.ok) {
        $err = if ($resp.error) { $resp.error } elseif ($resp.results -and $resp.results[0].error) { $resp.results[0].error } else { '未知错误' }
        throw "$Op 失败：$err"
    }
    if ($resp.results -and $resp.results.Count -gt 0) { return $resp.results[0].data }
    return $null
}

function Find-Node {
    param($Snapshot, [string[]]$Roles)
    foreach ($n in $Snapshot.nodes) { if ($Roles -contains $n.role) { return $n } }
    return $null
}

function Start-Serve {
    # 9433 是冒烟专用端口。上一轮遗留的守护进程（可能在沙箱里是 Low）会让这一轮悄悄
    # 连到它身上：健康检查立刻通过、自己的 serve 绑定失败退出，后面的 op 全跑在错的进程里。
    # 实测症状就是「浏览器起来了但永远空白、三握手全超时」。所以先收掉监听者。
    $stale = @()
    try {
        $stale = @(Get-NetTCPConnection -LocalPort $Port -State Listen -ErrorAction Stop |
            Select-Object -ExpandProperty OwningProcess -Unique)
    } catch { }
    foreach ($pid0 in $stale) {
        $p0 = Get-Process -Id $pid0 -ErrorAction SilentlyContinue
        if ($p0) {
            Write-Host ("  收掉占用 :{0} 的旧守护进程 pid={1} {2}" -f $Port, $pid0, $p0.ProcessName) -ForegroundColor DarkYellow
            try { Stop-Process -Id $pid0 -Force -ErrorAction Stop } catch { }
        }
    }
    if ($stale.Count -gt 0) { Start-Sleep -Milliseconds 300 }

    $outFile = Join-Path $tmp 'browser-serve.out.txt'
    $errFile = Join-Path $tmp 'browser-serve.err.txt'
    $script:serveProc = Start-Process -FilePath $exe -PassThru -NoNewWindow `
        -ArgumentList @('serve', '--allow', 'destructive', '--http', '--port', $Port) `
        -RedirectStandardOutput $outFile -RedirectStandardError $errFile
    $script:serveStarted = $true
    for ($i = 0; $i -lt 60; $i++) {
        Start-Sleep -Milliseconds 300
        try {
            $health = Invoke-WebRequest -Uri "$serveUrl/health" -UseBasicParsing -TimeoutSec 2
            if ($health.StatusCode -eq 200) { return $true }
        } catch { }
        if ($script:serveProc.HasExited) {
            # stderr 是 UTF-8，Get-Content 在 PS 5.1 里按 ANSI 读会变成乱码；
            # 另外 cmd 包装器/重定向下 ExitCode 有时读回空，所以不硬写 exit 码。
            $err = if (Test-Path $errFile) { [IO.File]::ReadAllText($errFile, [Text.Encoding]::UTF8).Trim() } else { '' }
            $code = $script:serveProc.ExitCode
            $tail = if ($code) { "（exit $code）" } else { '' }
            throw "守护进程起来就退了$tail：$err"
        }
    }
    throw "守护进程 18 秒没就绪（$serveUrl），看 $errFile"
}

function Stop-StrayBrowsers {
    # 只杀命令行里带我们这个 profile 路径的浏览器进程：用户自己开着的 Edge/Chrome
    # 命令行里不会有这个目录，所以不会被误伤。
    param([string]$ProfileDir)
    if (-not $ProfileDir) { return 0 }
    $count = 0
    try {
        $procs = Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -ErrorAction SilentlyContinue
        foreach ($p in $procs) {
            if ($p.CommandLine -and $p.CommandLine.IndexOf($ProfileDir, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
                try { Stop-Process -Id $p.ProcessId -Force -ErrorAction Stop; $count++ } catch { }
            }
        }
    } catch { }
    return $count
}

function Stop-Serve {
    if ($script:serveProc -and -not $script:serveProc.HasExited) {
        try { Stop-Process -Id $script:serveProc.Id -Force } catch { }
        Start-Sleep -Milliseconds 300
    }
    # 守护进程拉起的 app-host 子进程会活下来：只按「开跑后新出现的 hta 进程」收，
    # 不动用户自己的。
    Get-Process hta -ErrorAction SilentlyContinue |
        Where-Object { $htaBeforeIds -notcontains $_.Id } |
        Stop-Process -Force -ErrorAction SilentlyContinue
    $script:serveProc = $null
}

$fail = 0
$step = 0
$totalSteps = 13
function Step([string]$Name) {
    $script:step++
    Write-Host ("[{0}/{1}] {2}" -f $script:step, $script:totalSteps, $Name) -ForegroundColor Cyan
}

try {
    # 1. 包
    Step '确认 browser 包已安装'
    $appsLines = @(& $exe apps 2>&1 | ForEach-Object { "$_" })
    $appsText = ($appsLines | Where-Object { $_.TrimStart().StartsWith('{') } | Select-Object -Last 1)
    $listed = if ($appsText) { $appsText | ConvertFrom-Json } else { $null }
    if (-not ($listed -and ($listed.apps | Where-Object { $_.app -eq 'browser' }))) {
        if (-not (Test-Path $pkg)) { throw "没装 browser 包，也找不到 $pkg；先跑 scripts\pack.ps1" }
        Write-Host '  装包：' -NoNewline
        $inst = & $exe pack install $pkg --force --allow-sandbox-change 2>&1
        if ($LASTEXITCODE -ne 0 -and (($inst -join ' ') -match '不受信任')) {
            # 换过 HTA_HOME 的机器上信任列表是空的：把仓库里的 dev 公钥加进去再装一次
            $pub = Get-ChildItem (Join-Path $repo '.tools\hta\keys\trusted\*.pub') -ErrorAction SilentlyContinue |
                Select-Object -First 1
            if ($pub) {
                Write-Host ''
                Write-Host "  签名密钥不在信任列表，先 hta pack trust $($pub.Name)"
                & $exe pack trust $pub.FullName 2>&1 | Out-Null
                $inst = & $exe pack install $pkg --force --allow-sandbox-change 2>&1
            }
        }
        Write-Host (($inst | Select-Object -Last 1) -join ' ')
        if ($LASTEXITCODE -ne 0) { throw "装包失败：$($inst -join "`n")" }
    } else {
        Write-Host '  已安装'
    }

    # 完整性是浏览器能不能跑的前提：Low 下 Edge/Chrome 起得来，但页面是死的——
    # 调试命令永远没有回执（实测 3 次握手全超时，窗口还留着两个空白页）。
    # 与其等 30 秒再报错，不如在这里直接说清楚。
    $doctorRaw = @(& $exe doctor 2>&1 | ForEach-Object { "$_" })
    $doctorText = ($doctorRaw | Where-Object { $_.TrimStart().StartsWith('{') } | Select-Object -Last 1)
    $integrity = ''
    if ($doctorText) {
        try {
            $facts = ($doctorText | ConvertFrom-Json).facts
            $integrity = ($facts | Where-Object { $_ -like 'integrity=*' } | Select-Object -First 1)
        } catch { }
    }
    Write-Host ("  {0}" -f $(if ($integrity) { $integrity } else { 'integrity=（没读到）' }))
    if ($integrity -and $integrity -notmatch 'Medium|High|System') {
        # Low 是继承来的：指出是哪个窗口的问题，比只说「请用普通 PowerShell」有用。
        throw ("这个终端是低完整性（{0}）。低完整性会一路继承给 hta 和浏览器：Edge 能启动，" +
            "但页面是死的（调试命令永远没有回执）。请新开一个普通桌面窗口——Win+X → 终端，" +
            "或 Win+R 输入 powershell——先跑 whoami /groups | findstr /i mandatory，" +
            "看到 Medium 或 High 再跑这个脚本。") -f $integrity
    }

    # 2. 守护进程
    Step "起守护进程（$serveUrl）"
    if (Start-Serve) {
        $homeDir = if ($env:HTA_HOME) { $env:HTA_HOME } else { Join-Path $env:LOCALAPPDATA 'hta' }
        $tokenFile = Join-Path $homeDir 'token'
        if (Test-Path $tokenFile) { $serveToken = (Get-Content $tokenFile -Raw).Trim() }
        Write-Host ("  就绪（token {0}）" -f $(if ($serveToken) { '已读' } else { '未读' }))
    }

    # 3. 本地表单页
    Step '写冒烟页面'
    $html = @"
<!doctype html>
<meta charset="utf-8">
<title>hta 浏览器冒烟</title>
<label>名字 <input id="name" type="text"></label>
<label>语言 <select id="lang"><option value="zh">中文</option><option value="us">English</option></select></label>
<button id="go">提交</button>
<label>附件 <input id="file" type="file"></label>
<a id="dl" href="data:text/plain;charset=utf-8,hello-download" download="hta-download.txt">下载</a>
<p id="out"></p>
<script>
document.getElementById('go').addEventListener('click', function () {
  document.getElementById('out').textContent =
    '填了 ' + document.getElementById('name').value + ' / ' + document.getElementById('lang').value;
});
</script>
"@
    [IO.File]::WriteAllText($page, $html, (New-Object Text.UTF8Encoding($false)))
    Write-Host "  $page"

    # 4. 起浏览器
    Step '启动浏览器（独立 profile）'
    $launch = @{ url = 'about:blank' }
    if ($BrowserExe) { $launch.exe = $BrowserExe }
    if ($Headless) { $launch.headless = $true }
    $st = Invoke-Op 'browser.launch' $launch
    Write-Host ("  {0}  pid={1}  port={2}  running={3}  refs={4}" -f $st.exe, $st.pid, $st.port, $st.running, $st.refs)
    Write-Host ("  profile：{0}" -f $st.profile)
    Write-Host ("  适配器进程完整性：{0}" -f $st.integrity)
    $profileDir = $st.profile
    # 只看 pid：running 是「进程在 + 调试 WebSocket 还开着」，刚启动那一瞬可能还是 false；
    # pid 为空才一定意味着进程已经没了。
    if (-not $st.pid) {
        throw ("浏览器进程启动后就退出了（{0}）。低完整性（Low 沙箱）下就是这样；请用普通 PowerShell（Medium）跑，或先手动开一次浏览器看有没有报错。" -f $st.exe)
    }

    # 5. 打开页面
    Step '打开冒烟页面'
    $uri = ([Uri]$page).AbsoluteUri
    $nav = Invoke-Op 'browser.navigate' @{ url = $uri }
    Write-Host ("  {0}  （{1}，{2}）" -f $nav.url, $nav.title, $nav.readyState)

    # 6. 快照 → 填 → 选
    Step '快照并填表'
    $snap = Invoke-Op 'browser.snapshot' @{ max = 60 }
    Write-Host ("  节点 {0} 个" -f $snap.count)
    $box = Find-Node $snap @('textbox', 'searchbox')
    if (-not $box) { throw "快照里没找到输入框：$(($snap.nodes | ForEach-Object { $_.role }) -join ',')" }
    $fill = Invoke-Op 'browser.fill' @{ ref = $box.ref; text = '测试' }
    Write-Host ("  fill {0}（{1}）= {2}" -f $box.ref, $box.role, $fill.value)

    $snap2 = Invoke-Op 'browser.snapshot' @{ max = 60 }
    $sel = Find-Node $snap2 @('combobox')
    if (-not $sel) { throw "快照里没找到下拉框：$(($snap2.nodes | ForEach-Object { $_.role }) -join ',')" }
    $picked = Invoke-Op 'browser.select' @{ ref = $sel.ref; value = 'us' }
    Write-Host ("  select {0} = {1}" -f $sel.ref, $picked.value)

    # 7. 点按钮、读结果
    Step '点提交并读回正文'
    $snap3 = Invoke-Op 'browser.snapshot' @{ max = 60 }
    $btn = Find-Node $snap3 @('button')
    if (-not $btn) { throw "快照里没找到按钮：$(($snap3.nodes | ForEach-Object { $_.role }) -join ',')" }
    Invoke-Op 'browser.click' @{ ref = $btn.ref } | Out-Null
    Start-Sleep -Milliseconds 300
    $body = Invoke-Op 'browser.text' @{}
    $text = $body.text
    if ($text -notmatch '填了\s*测试\s*/\s*us') {
        throw "正文里没有预期结果。实际：$text"
    }
    Write-Host "  正文匹配：填了 测试 / us"

    # 8. eval
    Step 'eval：算一次、再从 DOM 读回值'
    $calc = Invoke-Op 'browser.eval' @{ expression = '6*7' }
    if ("$($calc.value)" -ne '42') { throw "eval 6*7 期望 42，实际 $($calc.value)" }
    $read = Invoke-Op 'browser.eval' @{ expression = "document.getElementById('out').textContent" }
    if ("$($read.value)" -notmatch '填了\s*测试\s*/\s*us') { throw "eval 读回正文不对：$($read.value)" }
    Write-Host ("  6*7 = {0}；DOM 读回：{1}" -f $calc.value, $read.value)

    # 9. pages
    Step '列页面：应该只有一个'
    $list = Invoke-Op 'browser.pages' @{}
    $baseCount = $list.count
    if ($baseCount -lt 1) { throw "pages 返回 $baseCount 个页面" }
    Write-Host ("  {0} 个页面，活动页 {1}（{2}）" -f $baseCount, $list.pages[0].id, $list.pages[0].url)

    # 10. 新标签 / 切页 / 关页
    Step '开新标签、切回去、再关掉它'
    $opened = Invoke-Op 'browser.new_page' @{ url = 'about:blank' }
    $list2 = Invoke-Op 'browser.pages' @{}
    if ($list2.count -ne $baseCount + 1) { throw "新开标签后 pages 期望 $($baseCount + 1)，实际 $($list2.count)" }
    $sw = Invoke-Op 'browser.switch_page' @{ page = '1' }
    $list3 = Invoke-Op 'browser.pages' @{}
    if ($list3.active -ne $list3.pages[0].id) { throw "切页后活动页应为 $($list3.pages[0].id)，实际 $($list3.active)" }
    Invoke-Op 'browser.close_page' @{ page = '2' } | Out-Null
    $list4 = Invoke-Op 'browser.pages' @{}
    if ($list4.count -ne $baseCount) { throw "关掉新标签后 pages 期望 $baseCount，实际 $($list4.count)" }
    Write-Host ("  {0} → 2 个 → 切到页 1 → 关掉页 2 → {1} 个" -f $baseCount, $list4.count)

    # 11. 上传
    Step '上传：把临时文件塞进 <input type=file>'
    $uploadFile = Join-Path $tmp 'hta-upload.txt'
    [IO.File]::WriteAllText($uploadFile, 'upload-ok', (New-Object Text.UTF8Encoding($false)))
    # 重新导航一次：上一步切过页、关过标签，ref 已经作废
    Invoke-Op 'browser.navigate' @{ url = $uri } | Out-Null
    $snap4 = Invoke-Op 'browser.snapshot' @{ max = 90 }
    $fileInput = $null
    foreach ($n in $snap4.nodes) { if ("$($n.name)" -match '附件') { $fileInput = $n; break } }
    if (-not $fileInput) { throw "快照里没找到文件框：$(($snap4.nodes | ForEach-Object { "$($_.role):$($_.name)" }) -join ', ')" }
    $up = Invoke-Op 'browser.upload' @{ ref = $fileInput.ref; files = @($uploadFile) }
    Write-Host ("  {0}（{1}）← {2} 个文件：{3}" -f $fileInput.ref, $fileInput.role, $up.count, (@($up.files) -join ', '))

    # 12. 下载
    Step '下载：点带 download 的链接，文件落到指定目录'
    $dlDir = Join-Path $tmp 'downloads'
    if (Test-Path $dlDir) { Remove-Item $dlDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $dlDir | Out-Null
    $snap5 = Invoke-Op 'browser.snapshot' @{ max = 90 }
    $link = Find-Node $snap5 @('link')
    if (-not $link) { throw "快照里没找到下载链接：$(($snap5.nodes | ForEach-Object { "$($_.role):$($_.name)" }) -join ', ')" }
    $dl = Invoke-Op 'browser.download' @{ ref = $link.ref; path = $dlDir; timeout = 15000 }
    $got = @(Get-ChildItem $dlDir -File -ErrorAction SilentlyContinue)
    if ($got.Count -lt 1) { throw "下载目录里没有文件：$dlDir" }
    Write-Host ("    链接 {0} → {1} 个文件，{2} 字节" -f $link.ref, $got.Count, ($got | Measure-Object Length -Sum).Sum)

    # 13. attach：手动开一个带调试端口的浏览器，再附着上去
    Step 'attach：附着到另一个自己开的调试端口'
    $script:attachProfile = Join-Path $tmp 'attach-profile'
    $script:attachPort = 9444
    if (Test-Path $script:attachProfile) { Remove-Item $script:attachProfile -Recurse -Force -ErrorAction SilentlyContinue }
    $script:attachProc = Start-Process -FilePath $st.exe -PassThru -ArgumentList @(
        "--remote-debugging-port=$($script:attachPort)",
        "--user-data-dir=$($script:attachProfile)",
        '--no-first-run', '--no-default-browser-check', 'about:blank')
    $ready = $false
    for ($i = 0; $i -lt 60; $i++) {
        Start-Sleep -Milliseconds 250
        try {
            $r = Invoke-WebRequest -Uri "http://127.0.0.1:$($script:attachPort)/json/version" -UseBasicParsing -TimeoutSec 2
            if ($r.StatusCode -eq 200) { $ready = $true; break }
        } catch { }
        if ($script:attachProc.HasExited) { throw "用作 attach 的浏览器启动后退出了（exit $($script:attachProc.ExitCode)）" }
    }
    if (-not $ready) { throw "attach 用的浏览器 15 秒没开调试端口（:$($script:attachPort)）" }
    $at = Invoke-Op 'browser.attach' @{ endpoint = "http://127.0.0.1:$($script:attachPort)" }
    if (-not $at.attached) { throw "attach 返回 attached=false：$($at | ConvertTo-Json -Depth 4 -Compress)" }
    $atList = Invoke-Op 'browser.pages' @{}
    if ($atList.count -lt 1) { throw "附着后 pages 返回 0 个页面" }
    Write-Host ("  已附着 {0}，{1} 个页面；原来的浏览器会话已断开" -f $at.endpoint, $atList.count)
} catch {
    $fail = 1
    Write-Host ''
    Write-Host "失败：$($_.Exception.Message)" -ForegroundColor Red
    # 把守护进程的 trace 尾巴打出来：连的是哪个 target、enable 有没有过、断在哪一步
    # 守护进程还在写这个文件（重定向），必须用 FileShare.ReadWrite 打开，
    # 否则 ReadAllLines 直接抛「正由另一进程使用」（2026-12-11 实测）。
    $serveErr = Join-Path $tmp 'browser-serve.err.txt'
    if ($script:serveStarted -and (Test-Path $serveErr)) {
        $tail = @()
        try {
            $fs = [IO.File]::Open($serveErr, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            try {
                $sr = New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)
                $all = @($sr.ReadToEnd().Split("`n"))
                $tail = @($all | Select-Object -Last 25 | ForEach-Object { $_.TrimEnd("`r") } | Where-Object { $_ })
            } finally { $fs.Dispose() }
        } catch { $tail = @("(读不出来：$($_.Exception.Message))") }
        if ($tail.Count -gt 0) {
            Write-Host ''
            Write-Host '--- 守护进程 stderr（末尾 20 行）---' -ForegroundColor DarkGray
            $tail | ForEach-Object { Write-Host "  $_" -ForegroundColor DarkGray }
        }
    }
} finally {
    # 守护进程根本没起（比如第 1 步就发现是 Low），就别再对着空气发 close。
    if ($script:serveStarted) {
        try {
            $closed = Invoke-Op 'browser.close' @{}
            Write-Host ''
            if ($closed.detached) {
                # 第 13 步 attach 过：close 只断开连接，对方进程由下面按 profile 收
                Write-Host "已断开附着的浏览器（对方的进程不关，按 profile 收尾）"
            } else {
                Write-Host ("浏览器已关闭（closed={0} pid={1}）" -f $closed.closed, $closed.pid)
            }
        } catch {
            Write-Host "（browser.close 没成功：$($_.Exception.Message)）" -ForegroundColor DarkYellow
        }
    }
    # 浏览器半路崩掉时 close 找不到会话，子进程会活下来；只按 profile 路径认自己的，
    # 不碰用户自己开着的 Edge/Chrome。
    $stray = Stop-StrayBrowsers $profileDir
    if ($stray -gt 0) { Write-Host ("  清掉残留浏览器进程 {0} 个（profile 匹配）" -f $stray) -ForegroundColor DarkYellow }
    # attach 用的那个浏览器是我们自己开的，close 只断开连接，进程要单独收
    if ($script:attachProc) {
        try { Stop-Process -Id $script:attachProc.Id -Force -ErrorAction SilentlyContinue } catch { }
        $killed = Stop-StrayBrowsers $script:attachProfile
        if ($killed -gt 0) { Write-Host ("  清掉 attach 用的浏览器进程 {0} 个" -f $killed) -ForegroundColor DarkYellow }
    }
    Stop-Serve
    try { Stop-Transcript | Out-Null } catch { }
}

Write-Host ''
if ($fail -ne 0) {
    Write-Host '冒烟：失败' -ForegroundColor Red
    exit 2
}
Write-Host '冒烟：全部通过' -ForegroundColor Green
exit 0
