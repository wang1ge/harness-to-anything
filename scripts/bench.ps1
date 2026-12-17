# 任务基准跑分器：逐条跑 examples/benchmarks/*.json，汇总成功率 / 耗时 / token。
# 注意：本文件必须存成 UTF-8 with BOM。Windows PowerShell 5.1 按系统代码页（GBK）解析没有 BOM 的脚本，
# 中文全变乱码并报 Unexpected token —— 用各种工具改完这个文件后记得把 BOM 补回来。
#
# 用法（建议在 Medium 会话里跑，Excel/Word/PPT/UIA 都需要）：
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench.ps1
#   powershell ... -File scripts\bench.ps1 -Only 03,31     # 只跑编号含 03 或 31 的（逗号分隔多选）
#   powershell ... -File scripts\bench.ps1 -Out artifacts\bench -TimeoutSec 300 -NoGroup -NoServe
#
# 守护进程（默认开）：整个基准跑在一个常驻的 `hta serve --http` 里，每条任务用 `--via-http` 交给它。
#   每条 `hta run` 单起进程要 1.5–2 秒（.NET 启动 + 加载包），26 条就是 40 多秒白等；
#   守护进程把这份开销摊到一次，并且 Excel/Word/PPT 的 COM 连接也一直热着。
#   走 HTTP 是因为沙箱里的进程连不上命名管道，但都能连 127.0.0.1。
#   -NoServe 回到"每条任务起一个独立 hta 进程"的老行为（排查守护进程相关问题时用）。
#
# 约定：
#   <任务>.json        交给 `hta run` 的 op 序列（第一个块注释写清验收标准）
#   <任务>.pre.ps1     跑之前执行（起应用、清现场），可选
#   <任务>.post.ps1    跑之后执行（兜底关应用），可选
#
# 分组（默认开）：同一批应用的任务连着跑，进程只起一次。
#   分组的键是"这条任务用到的应用集合"（从 ops 的 `app.op` 前缀算出来，比如 excel、
#   clipboard+excel）。启动 Office 一次要 1.5–3 秒、热起来之后每条只要 100–300 ms，
#   所以 11 条 Excel 任务连着跑比逐条重起省 20 多秒。
#   跨组时才重置：下一组用不到的 Office 应用会被优雅 Quit 再强杀，用得到的留着。
#   -NoGroup 回到"每条任务前都清空 Office"的老行为（排查隔离问题时用）。
#
# 隔离（分组之后依然保证"11 的数据不会串到 12"）：
#   1. 每条任务跑完只关掉它自己的文档（Excel Workbook / Word Document / PPT Presentation），
#      下一条任务开跑时实例是活的、但桌面上没有别人的文档；
#   2. 每条任务开跑前删掉它自己的旧产物、杀掉标题以它编号开头的窗口；
#   3. 跑完核对一遍 <Out> 下 `NN-*` 文件的修改时间：别的编号的文件被改过就在备注里报出来。
#
# 产物：<Out>\latest.json（机器可读）+ <Out>\summary.md（表格）+ <Out>\_raw\*.txt（原始输出）
param(
    [string]$Dir = 'examples\benchmarks',
    [string]$Out = 'artifacts\bench',
    [string[]]$Only = @(),
    [int]$TimeoutSec = 300,
    [switch]$NoGroup,
    [switch]$NoServe,
    [switch]$NoDirect,
    [int]$Port = 9325
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# [IO.File]/[IO.Path] 这类 .NET API 按「进程工作目录」解析相对路径，而 Set-Location 只改
# PowerShell 的当前位置——用户从 %USERPROFILE% 用 `cd repo` 进来时两者不一致：Start-Process 的
# 重定向（走 PSPath）写到仓库里，[IO.File]::ReadAllText 却去 %USERPROFILE%\artifacts 找，
# 于是 Test-Serve 读不到 ping 输出（误判「守护进程没起来」）、判分读 stderr 时直接抛
# DirectoryNotFoundException（2026-12-14 Medium 实测）。两处都对齐，目录参数也固化成绝对路径。
[Environment]::CurrentDirectory = $root
if ($Dir -and -not [IO.Path]::IsPathRooted($Dir)) { $Dir = Join-Path $root $Dir }
if ($Out -and -not [IO.Path]::IsPathRooted($Out)) { $Out = Join-Path $root $Out }

# 适配器（Excel/Word/PPT/UIA）是独立进程里加载的包，hta 默认从 %HTA_HOME%\apps 找。
# 那份可能是很久以前装下的旧副本：改了 ExcelAdapter 再跑基准，跑的还是旧 dll，
# 于是「改完还是老行为」这种坑很难查（2026-12-14 实测：.tools\hta\apps\excel 停在 14:41）。
# 开发期一律指向本次构建的产物目录；用户自己设了 HTA_APPS 就尊重他的。
if (-not $env:HTA_APPS) {
    $env:HTA_APPS = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows\apps'
}
# 实际耗时从脚本一进来就开始算：包括起守护进程、分组清场、最后收尾。
# 各任务的 ms 加起来只能说明"任务本身花了多少"，用户真正关心的是从按回车到看见结果。
# 另记几笔账（起守护进程 / 钩子 / 重置 Office / 收尾），最后一起报，免得"累计 38.8 秒、
# 实际 103 秒"这种数字对不上又没人知道多出来的部分花在哪。
$wall = [Diagnostics.Stopwatch]::StartNew()
$statServe = 0
$statHook = 0
$statReset = 0
$statTeardown = 0
$statPrep = 0
$statTask = 0

# 完整性检查：Low 下 Office 会被拖慢到 100 秒级（甚至驱动失败），必须提前说清楚。
$groups = (whoami /groups) -join "`n"
if ($groups -match 'S-1-16-4096') {
    Write-Host '警告：当前是 Low 完整性，Excel/Word/PPT/UIA 会异常慢或直接失败；请在普通（Medium）PowerShell 里跑。' -ForegroundColor Yellow
}

$files = @(Get-ChildItem -Path $Dir -Filter '*.json' | Sort-Object Name)
$terms = @($Only | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if ($terms.Count -gt 0) {
    # 编号按整串数字比，不做前缀/子串匹配：`-Only 10` 只跑 10 号，不会把 100–110 一起带上
    # （PowerShell 里 `-Only 10,20` 会把 10 变成整数 10，再做子串匹配就会匹配到 106/107）。
    # 非数字的过滤词仍然按子串匹配，方便 `-Only excel` 这种按名字挑。
    $files = @($files | Where-Object {
            $name = $_.BaseName
            $num = -1
            if ($name -match '^(\d+)-') { $num = [int]$Matches[1] }
            @($terms | Where-Object {
                    if ($_ -match '^\d+$') { $num -eq [int]$_ }
                    else { $name -match [regex]::Escape($_) }
                }).Count -gt 0
        })
}
if ($files.Count -eq 0) { Write-Host "没有任务文件（目录 $Dir，过滤 $($Only -join ",")）" -ForegroundColor Yellow; exit 1 }
New-Item -ItemType Directory -Force -Path $Out | Out-Null
$rawDir = Join-Path $Out '_raw'
New-Item -ItemType Directory -Force -Path $rawDir | Out-Null

function Invoke-Hook([string]$path, [string]$tag) {
    if (-not (Test-Path $path)) { return }
    # 钩子的输出别吞掉：关窗/清理失败时要能从 _raw 里查原因。
    $hookLog = Join-Path $rawDir ($tag + ".hook.log")
    $watch = [Diagnostics.Stopwatch]::StartNew()
    # 在基准进程里直接跑（`& 脚本` 会开一个新的作用域，钩子里的 $ErrorActionPreference、
    # return 都只影响它自己），不再为每个钩子起一个 PowerShell 进程——实测 5 个钩子
    # 光启动就 2~3 秒。钩子脚本自己别调 exit（那会连基准一起退掉）。
    try { & $path *> $hookLog } catch { "hook 失败：" + $_.Exception.Message | Out-File -FilePath $hookLog -Append -Encoding utf8 }
    $script:statHook += $watch.ElapsedMilliseconds
}

# 任务用到的应用集合，例如 "excel"、"clipboard+excel"、"ppt+word"。
# 只解析到 op 名字，不执行；`//` 注释行先剔掉（任务文件允许行注释）。
function Get-AppSet([IO.FileInfo]$file) {
    $lines = @(Get-Content -LiteralPath $file.FullName -Encoding UTF8 |
        Where-Object { $_.TrimStart() -notlike '//*' })
    $apps = @()
    try {
        $json = ($lines -join "`n") | ConvertFrom-Json
        $ops = if ($json -is [array]) { $json } elseif ($null -ne $json.ops) { @($json.ops) } else { @() }
        $apps = @($ops | ForEach-Object { ([string]$_.op).Split('.')[0] } |
            Where-Object { $_ } | Select-Object -Unique | Sort-Object)
    }
    catch {
        Write-Host ("  解析 {0} 失败，按单独一组处理：{1}" -f $file.Name, $_.Exception.Message) -ForegroundColor Yellow
        return 'unknown'
    }
    if ($apps.Count -eq 0) { return 'unknown' }
    return ($apps -join '+')
}

$officeApps = [ordered]@{
    excel = @('EXCEL', 'Excel.Application')
    word  = @('WINWORD', 'Word.Application')
    ppt   = @('POWERPNT', 'PowerPoint.Application')
}

# 关掉一个 Office 应用：先请它自己 Quit（强杀会留下「文档恢复」记录，Excel 下次启动会弹恢复窗，
# 刚插入的图表被打断，excel.chart 报「该对象无标题」），Quit 不掉再强杀并等进程归零。
#
# 只做"尽力而为"：进程已经没了就直接返回；杀完最多等 3 秒（等太久没意义——旧对象死了，
# 适配器会自己重连，多等只是把基准的墙上时间拖长）。
function Reset-App([string]$app) {
    $pair = $officeApps[$app]
    if (-not $pair) { return }
    $procName = $pair[0]
    $progId = $pair[1]

    $procs = @(Get-Process -Name $procName -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) { return }
    $watch = [Diagnostics.Stopwatch]::StartNew()

    try {
        $obj = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
        try { $obj.DisplayAlerts = 0 } catch { }
        if ($app -eq 'ps') {
            # Photoshop 的 Quit 对未保存文档会弹「要在退出之前存储…吗?」模态框，一开就把 COM
            # 通道堵死（后续任务 RPC_E_SERVERCALL_RETRYLATER / 超时 300 秒）。基准收尾只要清场：
            # 先用 DONOTSAVECHANGES 关掉所有文档（脏文档不落盘），再走下面的强杀，不调 Quit。
            try {
                $null = $obj.DoJavaScript(
                    'var ds = app.documents; for (var i = ds.length - 1; i >= 0; i--) { try { ds[i].close(SaveOptions.DONOTSAVECHANGES); } catch (e) {} }',
                    $null)
            } catch { }
        }
        else {
            try { $obj.Quit() } catch { }
        }
    }
    catch { }
    Start-Sleep -Milliseconds 300

    Get-Process -Name $procName -ErrorAction SilentlyContinue |
        ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch { } }
    $waitUntil = (Get-Date).AddSeconds(3)
    while ((Get-Date) -lt $waitUntil) {
        if (@(Get-Process -Name $procName -ErrorAction SilentlyContinue).Count -eq 0) { break }
        Start-Sleep -Milliseconds 100
    }
    $script:statReset += $watch.ElapsedMilliseconds
    if ($watch.ElapsedMilliseconds -ge 2000) {
        Write-Host ("  重置 {0} 用了 {1:N1} 秒" -f $app, ($watch.ElapsedMilliseconds / 1000)) -ForegroundColor DarkGray
    }
}

# ps 卡在「要在退出之前存储…吗?」模态框上时，COM 调用（连 GetActiveObject/DoJavaScript）
# 都不返回，Reset-App 那一套会自己挂住。上一轮的残留只能按进程清：这一步不碰文档，
# 基准本来就要求 ps 从零开始（ps 任务的产物都由任务自己 open/create）。
function Reset-StalePs {
    $procs = @(Get-Process -Name 'Photoshop' -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) { return }
    foreach ($p in $procs) { try { Stop-Process -Id $p.Id -Force } catch { } }
    $waitUntil = (Get-Date).AddSeconds(3)
    while ((Get-Date) -lt $waitUntil) {
        if (@(Get-Process -Name 'Photoshop' -ErrorAction SilentlyContinue).Count -eq 0) { break }
        Start-Sleep -Milliseconds 100
    }
}

# 浏览器不是常驻 COM 对象，也没有 ROT 可查；收尾只能按命令行认：
# 只杀"拿我们这个 profile 目录起的"msedge/chrome，用户自己开的浏览器一根毛都不动。
function Reset-Browser {
    if (-not $env:HTA_HOME) { return }
    # 认两个前缀：默认 profile（.tools\hta\browser\profile）和基准自己给任务分的 profile
    # （artifacts\tmp\browser-profile-NN）。用户自己开的浏览器两条都不沾。
    $marks = @(
        (Join-Path (Join-Path $env:HTA_HOME 'browser') 'profile'),
        (Join-Path $root 'artifacts\tmp\browser-profile-')
    )
    try {
        $procs = @(Get-CimInstance Win32_Process -Filter "Name='msedge.exe' OR Name='chrome.exe'" -ErrorAction SilentlyContinue |
            Where-Object {
                $cmd = $_.CommandLine
                $cmd -and ($marks | Where-Object { $cmd.Contains($_) } | Select-Object -First 1)
            })
    }
    catch { return }
    if ($procs.Count -eq 0) { return }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $procs | ForEach-Object { try { Stop-Process -Id $_.ProcessId -Force } catch { } }
    $script:statReset += $watch.ElapsedMilliseconds
}

# Windows 11 记事本默认「继续上次会话」：强杀带未保存内容的记事本后，下次启动会把那段文字原样恢复。
# 基准 103 号写的是「旧页内容-103」，于是后面每一条 UIA 任务新起的记事本都先带着这段旧文字
# （表现就是"旧页内容-103 反复开了好多次"）。状态在 LocalState 的 TabState / WindowState 里，
# 记事本不在跑时删掉这两个目录下的文件，下一次启动就是干净的空白页。
# 注意：只能在 Medium 里跑（钩子和基准都在执行器里，权限够）；Low 会话删不掉这些文件。
function Reset-Notepad {
    $procs = @(Get-Process -ErrorAction SilentlyContinue |
        Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
    foreach ($p in $procs) { & taskkill.exe /F /PID $p.Id *> $null }
    if ($procs.Count -gt 0) { Start-Sleep -Milliseconds 300 }
    $state = Join-Path $env:LOCALAPPDATA 'Packages\Microsoft.WindowsNotepad_8wekyb3d8bbwe\LocalState'
    foreach ($sub in @('TabState', 'WindowState')) {
        Get-ChildItem (Join-Path $state $sub) -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Extension -in '.bin', '.tmp' } |
            Remove-Item -Force -ErrorAction SilentlyContinue
    }
    return $procs.Count
}

# 强杀 Office 会留下「文档恢复」记录：注册表 Resiliency\DocumentRecovery 下一条，外加
# %APPDATA%\Microsoft\Excel 里的 *.xlsb（Word 是 *.asd）。下次 Excel/Word 启动时恢复窗格
# 会先冒出来，运气不好还会把上一轮的旧文件带回来——用户看到的就是"做 30 的时候又弹出 27"。
# 只清路径里带 artifacts / bench 的记录：用户自己崩掉没保存的文档，一根毛都不动。
function Reset-OfficeRecovery {
    $hit = 0
    foreach ($app in @('Excel', 'Word', 'PowerPoint')) {
        $key = "HKCU:\Software\Microsoft\Office\16.0\$app\Resiliency\DocumentRecovery"
        foreach ($item in @(Get-ChildItem $key -ErrorAction SilentlyContinue)) {
            # 记录的值是一段二进制：路径按 UTF-16（里面也夹着 UTF-8 残片）编在里面。
            # 直接 Out-String 只能拿到「{4, 0, 0, 0...}」，匹配不到路径，所以两种编码都解一遍再找关键字。
            $text = ''
            try {
                $props = Get-ItemProperty $item.PSPath -ErrorAction SilentlyContinue
                foreach ($pv in $props.PSObject.Properties) {
                    if ($pv.Name -like 'PS*') { continue }
                    $v = $pv.Value
                    if ($v -is [byte[]]) {
                        $text += [Text.Encoding]::Unicode.GetString($v)
                        $text += [Text.Encoding]::UTF8.GetString($v)
                    }
                    elseif ($v -is [string]) { $text += $v }
                }
            }
            catch { }
            if ($text -notmatch 'artifacts|bench') { continue }
            Remove-Item $item.PSPath -Recurse -Force -ErrorAction SilentlyContinue
            $hit++
        }
    }

    foreach ($spec in @(@('Microsoft\Excel', '*.xlsb'), @('Microsoft\Word', '*.asd'))) {
        Get-ChildItem (Join-Path $env:APPDATA $spec[0]) -File -Filter $spec[1] -ErrorAction SilentlyContinue |
            Where-Object { $_.BaseName -match '^\d+-|^20-' } |
            ForEach-Object { Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue; $hit++ }
    }

    return $hit
}

# 进入一个新组之前：把下一组用不到的 Office 关掉；用得到的留着复用。
function Reset-ForGroup([string]$set) {
    $keep = @($set -split '\+' | Where-Object { $_ })
    foreach ($app in $officeApps.Keys) {
        if ($keep -notcontains $app) { Reset-App $app }
    }
    # 浏览器任务同理：下一组不用浏览器，就把用我们 profile 起的进程收掉。
    if ($keep -notcontains 'browser') { Reset-Browser }
    # 上一组留下的记事本（UIA 任务用的）在没有 uia 的组里没有意义，顺手收掉。
    if ($keep -notcontains 'uia') { $null = Reset-Notepad }
    # 被强杀留下的恢复记录/恢复文件会在下次启动时弹恢复窗、甚至把旧文件带回来，一并清掉
    # （只清基准自己的路径，用户自己的恢复记录不动）。
    $null = Reset-OfficeRecovery
}

# 只关掉这条任务自己的文档，实例留着给下一条用：这样"没先 open 就写"的下一条会当场失败，
# 而不是把数据写进上一条的工作簿里。
# 返回"关完文档后已经不能用了"的应用：PowerPoint 关掉最后一份文稿会自己退出，
# Word/PPT 在 0 文档时也可能掉出 ROT —— 这种下一条 `open` 会报「检测到已在运行，但它没有登记进 ROT」，
# 要整个重置。判断依据不是猜"0 文档就一定坏"，而是**真的试着附着一次**：
# 能附着上（GetActiveObject + 读一次 Version 都没炸）就留着复用，省掉 2~3 秒冷启动。
function Close-TaskDocuments([string]$prefix, [string[]]$apps) {
    $dead = @()
    $targets = @(
        @('excel', 'Excel.Application', 'Workbooks'),
        @('word', 'Word.Application', 'Documents'),
        @('ppt', 'PowerPoint.Application', 'Presentations')
    )
    foreach ($spec in $targets) {
        # 这条任务没碰的应用就别去探了：每次 GetActiveObject + 读属性都是跨进程 COM 调用，
        # 三个应用都探一遍要 0.3 秒左右，27 条就是好几秒。
        if ($apps -and ($apps -notcontains $spec[0])) { continue }
        $app = $spec[0]; $progId = $spec[1]; $coll = $spec[2]
        try {
            $obj = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
            foreach ($item in @($obj.$coll)) {
                $full = ''
                try { $full = [string]$item.FullName } catch {
                    try { $full = [string]$item.Path; if (-not $full) { throw } } catch { $full = '' }
                }
                if (-not $full) { continue }
                $leaf = Split-Path $full -Leaf
                if ($leaf -notmatch "^$prefix-") { continue }
                try { $item.Close(0) } catch { try { $item.Close() } catch { } }
            }
        }
        catch { }

        # Excel 允许"开着但一份工作簿都没有"，下一条 open 会自己 Add。
        if ($app -eq 'excel') { continue }

        # 探活：还能拿到 Application 且能读属性，就说明它仍然"能接活"，不必重置。
        try {
            $obj = [Runtime.InteropServices.Marshal]::GetActiveObject($progId)
            $null = $obj.Version
            $null = @($obj.$coll).Count
        }
        catch { $dead += $app }
    }
    return $dead
}

# <Out> 里所有 `NN-*` 文件的修改时间快照，用来发现"某条任务偷偷改了别人编号的文件"。
function Get-ArtifactStamp {
    $stamp = @{}
    Get-ChildItem -Path $Out -File -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -match '^\d+-' } |
        ForEach-Object { $stamp[$_.Name] = $_.LastWriteTimeUtc.Ticks }
    return $stamp
}

function Get-StrayChanges([hashtable]$before, [hashtable]$after, [string]$prefix) {
    $stray = @()
    foreach ($name in $after.Keys) {
        if ($name.StartsWith("$prefix-")) { continue }
        if (-not $before.ContainsKey($name) -or $before[$name] -ne $after[$name]) { $stray += $name }
    }
    foreach ($name in $before.Keys) {
        if ($name.StartsWith("$prefix-")) { continue }
        if (-not $after.ContainsKey($name)) { $stray += "$name（被删）" }
    }
    return $stray
}

# ---------- 排计划：按应用集合分组，组内按名字 ----------
$plan = @()
foreach ($f in $files) {
    $plan += [pscustomobject]@{
        File   = $f
        Name   = $f.BaseName
        # 编号是文件名开头那串数字，不是"前两个字符"：三位数任务（100–137）按两个字符截会变成
        # "10"/"12"/"13"，于是 103 的窗口被当成 10 号、120 的文档被当成 12 号——按 "12-" 前缀关文档
        # 永远匹配不到 "120-new.docx"，120/121 的 Word 文档就一路开着，跑到后面五十几号时还在桌面上。
        Prefix = [regex]::Match($f.BaseName, '^\d+').Value
        Set    = (Get-AppSet $f)
    }
}
if (-not $NoGroup) {
    $plan = @($plan | Sort-Object -Property @{ Expression = 'Set' }, @{ Expression = 'Name' })
}

if (-not $NoGroup) {
    Write-Host ("分组：{0}" -f (($plan | Group-Object Set | ForEach-Object { "$($_.Name)×$($_.Count)" }) -join '，')) -ForegroundColor DarkGray
}

# ---------- 常驻守护进程：把"每条一次 .NET 启动 + 加载包"摊成一次 ----------
# 走 HTTP 而不是命名管道：沙箱里的进程连不上管道，但都能连 127.0.0.1；
# 两者都是 `hta serve` 的同一个引擎，热着的适配器/COM 连接是一样的。
# 直接调 hta.exe，不走 scripts\hta.cmd：那个 .cmd 每次都要 xcopy 一遍二进制
# （约 0.3~0.5 秒），27 条任务就是十几秒。这里把 .cmd 干的三件事做一次：
#   ① 设 HTA_HOME / HTA_REPO / DOTNET_* 环境变量；
#   ② 把 exe 复制到 %LOCALAPPDATA%\hta\bin —— 从沙箱里编出来的 exe 带 Low 标签，
#      直接跑会让 Excel 变成低完整性（60 秒起不来一个窗口）。复制件是 Medium；
#   ③ 只在复制件与本次构建的 hta.dll 完全一致时才用它，否则退回仓库里的 exe。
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
        # 只比 hta.dll 会漏掉「引擎在 Hta.Core.dll 里」的改动：旧副本于是悄悄跑老引擎。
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

$env:HTA_REPO = $root
if (-not $env:HTA_HOME) { $env:HTA_HOME = Join-Path $root '.tools\hta' }
if (-not $env:DOTNET_ROOT) { $env:DOTNET_ROOT = Join-Path $root '.tools\dotnet' }
if (-not $env:DOTNET_CLI_HOME) { $env:DOTNET_CLI_HOME = Join-Path $root '.tools\dotnet-home' }
if (-not $env:NUGET_PACKAGES) { $env:NUGET_PACKAGES = Join-Path $root '.tools\nuget' }
$htaExe = Resolve-HtaExe $root
$serveUrl = "http://127.0.0.1:$Port"
$serveProc = $null
$viaServe = $false

# 探测守护进程在不在。三个坑：
#   ① `& $htaExe ping 2>&1` 会把 stderr 的「低完整性」警告变成 NativeCommandError 抛出来；
#   ② Start-Process -Wait 在受限环境里抛「Access is denied」（内部还是 Wait-Process）；
#   ③ cmd 包装器的 ExitCode 读回来是空的。所以就:自己等进程 + 直接看 ping 打出来的 JSON。
function Test-Serve([string]$url) {
    # 先探端口。之前直接起客户端去 ping：连不上时客户端内部要等 2~3 秒才回一句
    # 「连不上守护进程」，每次跑基准都白等这么久（实测 2.5 秒）。
    try {
        $u = [Uri]$url
        $client = New-Object Net.Sockets.TcpClient
        $connected = $client.ConnectAsync($u.Host, $u.Port).Wait(400)
        $client.Close()
        if (-not $connected) { return $false }
    }
    catch { return $false }

    $o = Join-Path $Out 'ping.out.txt'
    $e = Join-Path $Out 'ping.err.txt'
    try {
        $p = Start-Process -FilePath $htaExe -ArgumentList @('ping', '--via-http', '--url', $url) `
            -RedirectStandardOutput $o -RedirectStandardError $e -PassThru -NoNewWindow
        try { $p.WaitForExit(20000) | Out-Null } catch { }
        for ($attempt = 0; $attempt -lt 20; $attempt++) {
            try {
                $text = [IO.File]::ReadAllText($o, [Text.Encoding]::UTF8)
                return ($text -match '"pong"\s*:\s*true')
            }
            catch { Start-Sleep -Milliseconds 100 }
        }
        return $false
    }
    catch { return $false }
}

# 直接把任务发给守护进程，不再每条起一个 `hta run` 客户端进程。
# 客户端本身只干三件事：读任务文件、POST /rpc、把响应打出来——每条要 ~0.3 秒的 .NET 启动，
# 27 条就是 8 秒。这里用 Invoke-WebRequest 说完这三件事，协议与客户端完全一致：
#   POST <serveUrl>/rpc，头 X-HTA-Token，体 {command:"run",token,ops:[{op,args,expect}],opts:{consent,...}}
# 用 -NoDirect 可以退回"起客户端"的老路径（排查协议/授权问题时用）。
function Get-RpcBody([string]$taskFile) {
    $raw = [IO.File]::ReadAllText($taskFile, [Text.Encoding]::UTF8)
    $raw = (@($raw -split "`n" | Where-Object { $_.TrimStart() -notlike '//*' }) -join "`n")
    $doc = $raw | ConvertFrom-Json
    # 注意：不要写成 `$ops = if (...) { @(...) }`——管道会把单元素数组展开成标量，
    # 于是只有一条 op 的任务被序列化成对象 "ops":{…}，服务端报「请求不是合法 JSON」。
    $ops = @()
    if ($doc -is [array]) { $ops = @($doc) } elseif ($null -ne $doc.ops) { $ops = @($doc.ops) }
    $envelope = [ordered]@{
        command = 'run'
        token   = $script:serveToken
        ops     = $ops
        opts    = [ordered]@{ consent = 'destructive'; continueOnError = $true }
    } | ConvertTo-Json -Depth 20 -Compress
    return [Text.Encoding]::UTF8.GetBytes($envelope)
}

# 少数任务是"负向"的：要验证的操作正确结果就是报错（比如写入尺寸和区域不一致）。
# 任务对象根上写 "expectError":"要出现的片段"，这条任务在报错且片段命中时算 PASS，
# 反过来"本该报错却成功了"也算 FAIL——否则负向任务永远是通红或者永远没人跑。
function Get-TaskExpectError([string]$taskFile) {
    $raw = [IO.File]::ReadAllText($taskFile, [Text.Encoding]::UTF8)
    $raw = (@($raw -split "`n" | Where-Object { $_.TrimStart() -notlike '//*' }) -join "`n")
    try { $doc = $raw | ConvertFrom-Json } catch { return $null }
    if ($doc -is [array]) { return $null }
    if ($doc.PSObject.Properties['expectError']) { return [string]$doc.expectError }
    return $null
}

# 一条长活的 HttpClient：PowerShell 的 Invoke-WebRequest 每次都要新建 handler、
# 走一遍代理探测，实测比复用一个 client 多花 5–10 倍时间（这里从 150 ms 级降到 10 ms 级）。
function Invoke-RunDirect([string]$taskFile, [string]$outPath) {
    if (-not $script:rpcClient) {
        Add-Type -AssemblyName System.Net.Http
        $script:rpcClient = New-Object System.Net.Http.HttpClient
        $script:rpcClient.Timeout = [TimeSpan]::FromSeconds($TimeoutSec)
        $script:rpcClient.DefaultRequestHeaders.Add('X-HTA-Token', $script:serveToken)
    }
    $body = Get-RpcBody $taskFile
    $content = New-Object System.Net.Http.ByteArrayContent (,$body)
    $content.Headers.ContentType = [System.Net.Http.Headers.MediaTypeHeaderValue]::Parse('application/json; charset=utf-8')
    $resp = $script:rpcClient.PostAsync(($serveUrl + '/rpc'), $content).GetAwaiter().GetResult()
    $text = $resp.Content.ReadAsStringAsync().GetAwaiter().GetResult()
    if (-not $resp.IsSuccessStatusCode) {
        throw ('守护进程返回 HTTP {0}：{1}' -f [int]$resp.StatusCode, $text)
    }
    [IO.File]::WriteAllText($outPath, $text, (New-Object Text.UTF8Encoding($false)))
}
if (-not $NoServe) {
    $htaBefore = @(Get-Process hta -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    if (Test-Serve $serveUrl) {
        Write-Host "守护进程已经在 $serveUrl 上跑，复用现有的（跑完不会停掉它）" -ForegroundColor DarkGray
        $viaServe = $true
    }
    else {
        $serveOut = Join-Path $Out 'serve.out.txt'
        $serveErr = Join-Path $Out 'serve.err.txt'
        $boot = [Diagnostics.Stopwatch]::StartNew()
        $serveProc = Start-Process -FilePath $htaExe `
            -ArgumentList @('serve', '--allow', 'destructive', '--http', '--port', "$Port") `
            -RedirectStandardOutput $serveOut -RedirectStandardError $serveErr -PassThru -NoNewWindow
        $ready = $false
        for ($i = 0; $i -lt 40; $i++) {
            Start-Sleep -Milliseconds 300
            if (Test-Serve $serveUrl) { $ready = $true; break }
        }
        $statServe = $boot.ElapsedMilliseconds
        if ($ready) {
            $viaServe = $true
            Write-Host ("守护进程已就绪（{0}，用了 {1:N1} 秒；任务直发 HTTP，不再每条起一个 hta 进程）" -f `
                $serveUrl, ($statServe / 1000)) -ForegroundColor DarkGray
        }
        else {
            Write-Host '守护进程没起来，退回每条任务单起进程（看 serve.err.txt）' -ForegroundColor Yellow
            if ($serveProc) { try { $serveProc | Stop-Process -Force } catch { } ; $serveProc = $null }
        }
    }
}

# 直发 HTTP 需要 token（守护进程写在 <HTA_HOME>\token 里）。拿不到就退回起客户端。
$directHttp = $false
if ($viaServe -and -not $NoDirect) {
    $tokenFile = Join-Path $env:HTA_HOME 'token'
    if (Test-Path $tokenFile) { $script:serveToken = ([IO.File]::ReadAllText($tokenFile)).Trim() }
    if ($script:serveToken) { $directHttp = $true }
    else { Write-Host '拿不到守护进程 token，退回每条起一个 hta 客户端' -ForegroundColor Yellow }
}

$rows = @()
$currentSet = ''
$index = 0

# ps 一旦卡在「要在退出之前存储…吗?」模态框上，COM 通道就是死的：第一条 ps 任务会直接挂到
# 超时（实测 360 秒），而 Reset-ForGroup('ps') 恰好把 ps 当成"下一组要用、留着复用"的应用，
# 不会碰它。开工前先单独把 ps 清一遍。
Reset-StalePs

foreach ($item in $plan) {
    $f = $item.File
    $index++
    $pre = [IO.Path]::ChangeExtension($f.FullName, '.pre.ps1')
    $post = [IO.Path]::ChangeExtension($f.FullName, '.post.ps1')

    if ($NoGroup -or $item.Set -ne $currentSet) {
        if (-not $NoGroup -and $item.Set -ne $currentSet) {
            Write-Host ("— 组 {0}（{1} 条，进程复用）" -f $item.Set, @($plan | Where-Object Set -eq $item.Set).Count) -ForegroundColor DarkGray
        }
        Reset-ForGroup $item.Set
        if ($NoGroup) {
            # 老行为：每条任务前把三个 Office 全清掉
            foreach ($app in $officeApps.Keys) { Reset-App $app }
        }
        $currentSet = $item.Set
    }

    # 每条任务开跑前清掉它自己上一次的产物：基准必须能重复跑——上次留下的透视表、图表、
    # 已填过的模板会让下一次直接失败（CreatePivotTable 0x800A03EC 就是这么来的）。
    $prefix = $item.Prefix
    $prepWatch = [Diagnostics.Stopwatch]::StartNew()
    Get-ChildItem -Path $Out -File -Filter "$prefix-*" -ErrorAction SilentlyContinue |
        Remove-Item -Force -ErrorAction SilentlyContinue
    Get-Process EXCEL, WINWORD, POWERPNT -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowTitle -and $_.MainWindowTitle -match "^$prefix-" } |
        ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch { } }

    # 任务 JSON 里的产物路径多数写死在 artifacts\bench 下，所以 -Out 换目录时也要清那一份，
    # 否则上一次留下的工作簿/模板会让这次直接失败（透视表 0x800A03EC、工作表已存在）。
    $legacy = Join-Path $root 'artifacts\bench'
    if ($legacy -ne $Out) {
        Get-ChildItem -Path $legacy -File -Filter "$prefix-*" -ErrorAction SilentlyContinue |
            Remove-Item -Force -ErrorAction SilentlyContinue
    }
    # 独立套件（examples\bench-excel 等）的产物目录和 $Out 不是同一个：它们的 JSON 里写死了
    # artifacts\bench-excel\21-detail.xlsx 这类路径。只清 $Out 会让上一次的产物留下来——
    # 表现是「add 数据：此名称已被使用」「区域无效：A1:C7」这种只有重复跑才出现的怪错。
    # 这里按任务文件正文里出现过的 artifacts\<目录>\ 逐个清同名前缀。
    $taskText = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8)
    $productDirs = [regex]::Matches($taskText, 'artifacts[\\/]+[A-Za-z0-9_.\-]+[\\/]') |
        ForEach-Object { Join-Path $root ($_.Value -replace '/', '\') } |
        Sort-Object -Unique
    foreach ($dir in $productDirs) {
        if ((Test-Path $dir) -and ($dir.TrimEnd('\') -ne $Out.TrimEnd('\'))) {
            Get-ChildItem -Path $dir -File -Filter "$prefix-*" -ErrorAction SilentlyContinue |
                Remove-Item -Force -ErrorAction SilentlyContinue
        }
    }
    # UIA 任务要的是干净记事本：先把上一个任务留下的窗和"继续上次会话"里的旧文字清掉，
    # 再让 .pre.ps1 起新窗——否则 103 写进去的旧文字会跟着后面每一条 UIA 任务复现。
    if ($prefix -and ($item.Set -match '(^|\+)uia(\+|$)')) { $null = Reset-Notepad }
    # Office 任务同理：上一条如果被强杀过，恢复记录会让这条一启动就弹恢复窗；
    # 顺手把路径指向基准产物的那些记录清掉，保证这条从干净状态开始。
    if ($item.Set -match '(^|\+)(excel|word|ppt)(\+|$)') { $null = Reset-OfficeRecovery }
    Invoke-Hook $pre ($f.BaseName + ".pre")

    $stampBefore = Get-ArtifactStamp
    $script:statPrep += $prepWatch.ElapsedMilliseconds

    $stdout = Join-Path $rawDir ($f.BaseName + '.out.txt')
    $stderr = Join-Path $rawDir ($f.BaseName + '.err.txt')
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $timedOut = $false
    $procExit = 0
    if ($directHttp) {
        # 直接 POST 给守护进程：省掉每条一个客户端进程的 0.3 秒。
        try {
            Invoke-RunDirect $f.FullName $stdout
        }
        catch {
            $timedOut = $_.Exception.Message -match '超时|timeout'
            [IO.File]::WriteAllText($stderr, ('直接请求守护进程失败：' + $_.Exception.Message), (New-Object Text.UTF8Encoding($false)))
        }
    }
    else {
        $runArgs = @('run', $f.FullName, '--allow-write', '--allow-destructive', '--pretty')
        if ($viaServe) { $runArgs += @('--via-http', '--url', $serveUrl) }
        $proc = Start-Process -FilePath $htaExe -ArgumentList $runArgs `
            -RedirectStandardOutput $stdout -RedirectStandardError $stderr -PassThru -NoNewWindow
        # 不能用 Wait-Process -InputObject：在受限环境里它会抛「Access is denied」，
        # 被 SilentlyContinue 吞掉后立刻judge 成超时（实测 19 ms 就报「超时 300 秒」）。
        $timedOut = -not $proc.WaitForExit($TimeoutSec * 1000)
        if ($timedOut) { try { $proc | Stop-Process -Force } catch { } }
        try { $proc.WaitForExit(5000) | Out-Null } catch { }
        $procExit = $proc.ExitCode
    }
    $sw.Stop()
    $script:statTask += $sw.ElapsedMilliseconds
    $postWatch = [Diagnostics.Stopwatch]::StartNew()
    Invoke-Hook $post ($f.BaseName + ".post")

    # UIA 任务跑完就把记事本连同"继续上次会话"的状态一起清掉；别的任务只在带 post 钩子时
    # 兜底扫一遍有窗口的记事本（钩子没关干净才会留下）。
    if ($item.Set -match '(^|\+)uia(\+|$)') {
        $null = Reset-Notepad
    }
    elseif (Test-Path $post) {
        $leftNotepad = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' -and $_.MainWindowTitle })
        foreach ($p in $leftNotepad) { & taskkill.exe /F /PID $p.Id *> $null }
        if ($leftNotepad.Count -gt 0) { Write-Host ("  兜底清理残留记事本 " + $leftNotepad.Count + " 个") -ForegroundColor DarkGray }
    }

    # 关掉这条任务自己的文档（实例留着），并核对没串到别人的文件。
    $stray = @()
    if (-not $NoGroup) {
        $empties = @(Close-TaskDocuments $prefix ($item.Set -split '\+'))
        # 关完文档后附着不上了（PowerPoint 常常直接退出）——整个重置掉，下一条会自己拉起。
        # 只看这条任务真用到的应用：别把守护进程里别的、这轮根本没碰的应用给关了。
        foreach ($app in $empties) {
            if ($item.Set -notmatch "(^|\+)$app(\+|$)") { continue }
            Write-Host ("  关闭 {0} 后附着不上了，重置 {0}（下一条会冷启动 2~3 秒）" -f $app) -ForegroundColor DarkGray
            Reset-App $app
        }
        $stampAfter = Get-ArtifactStamp
        $stray = @(Get-StrayChanges $stampBefore $stampAfter $prefix)
        if ($stray.Count -gt 0) {
            Write-Host ("  串任务告警：这些别的编号的文件被改动过 → " + ($stray -join ', ')) -ForegroundColor Yellow
        }
    }
    $script:statPrep += $postWatch.ElapsedMilliseconds

    $text = ''
    if (Test-Path $stdout) {
        for ($attempt = 0; $attempt -lt 20; $attempt++) {
            try { $text = [IO.File]::ReadAllText($stdout, [Text.Encoding]::UTF8); break }
            catch { Start-Sleep -Milliseconds 250 }
        }
    }
    $parsed = $null
    $open = $text.IndexOf('{'); $close = $text.LastIndexOf('}')
    if ($open -ge 0 -and $close -gt $open) {
        try { $parsed = $text.Substring($open, $close - $open + 1) | ConvertFrom-Json } catch { $parsed = $null }
    }

    $ok = $false; $ops = 0; $failed = 0; $ms = [long]$sw.ElapsedMilliseconds; $tok = 0; $err = ''
    if ($parsed) {
        $ok = [bool]$parsed.ok
        $ops = [int]$parsed.cost.ops
        $failed = [int]$parsed.cost.failed
        $ms = [long]$parsed.cost.ms
        $tok = [int]$parsed.cost.estTokens
        $err = [string]$parsed.error
    }
    if ($timedOut) { $ok = $false; $err = "超时（$TimeoutSec 秒）" }
    if (-not $ok -and -not $err -and $parsed) {
        $bad = @($parsed.results | Where-Object { $_.status -eq 'error' })
        if ($bad.Count -gt 0) { $err = ("op {0}：{1}" -f $bad[0].op, $bad[0].error) }
    }
    if (-not $ok -and -not $err) {
        $errText = ''
        if (Test-Path $stderr) { $errText = ([IO.File]::ReadAllText($stderr, [Text.Encoding]::UTF8)).Trim() }
        $err = if ($errText) { $errText.Split("`n")[0] } else { "退出码 $procExit，没有解析到 JSON" }
    }
    if ($stray.Count -gt 0) {
        $note = "串任务：$($stray -join ',')"
        $err = if ($err) { "$err；$note" } else { $note }
    }

    # 负向任务（根上写了 expectError）：报错里命中片段才算 PASS。
    $expectError = Get-TaskExpectError $f.FullName
    if ($expectError) {
        $detail = $err
        if (-not $detail -and $parsed) {
            $detail = (@($parsed.results |
                        Where-Object { $_.status -eq 'error' } |
                        ForEach-Object { [string]$_.error }) -join '；')
        }
        if ($ok) {
            $ok = $false
            $err = "预期失败（含「$expectError」），实际成功了"
        }
        elseif ($detail -and $detail.IndexOf($expectError, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $ok = $true
            $err = "按预期失败：$expectError"
        }
        else {
            $err = "预期报错含「$expectError」，实际：$detail"
        }
    }
    # op 级断言（expect）：fail 算失败，skipped 只记数——写错断言不该悄悄通过。
    if ($parsed) {
        $expectBad = @($parsed.results |
                Where-Object { [string]$_.expect -like 'fail:*' } |
                ForEach-Object { "$($_.op)：$([string]$_.expect)" })
        if ($expectBad.Count -gt 0) {
            $ok = $false
            $msg = "断言失败 " + ($expectBad -join '；')
            $err = if ($err) { "$err；$msg" } else { $msg }
        }
        $skipped = @($parsed.results | Where-Object { [string]$_.expect -like 'skipped:*' }).Count
        if ($skipped -gt 0 -and $ok) { $err = "$skipped 个断言没认出来（skipped）" }
    }
    if ($err.Length -gt 160) { $err = $err.Substring(0, 160) + '…' }

    $row = [pscustomobject]@{
        task = $f.BaseName; group = $item.Set; ok = $ok; ops = $ops; failed = $failed
        ms = $ms; tokens = $tok; error = $err
    }
    $rows += $row

    $mark = if ($ok) { 'PASS' } else { 'FAIL' }
    $color = if ($ok) { 'Green' } else { 'Red' }
    Write-Host ("{0}  {1,-24} {2,3} op  {3,7:N0} ms  {4,6} tok  {5}" -f $mark, $row.task, $ops, $ms, $tok, $err) -ForegroundColor $color
}

$pass = @($rows | Where-Object ok).Count
$totalMs = ($rows | Measure-Object -Property ms -Sum).Sum
$totalTok = ($rows | Measure-Object -Property tokens -Sum).Sum
$wallMs = [long]$wall.ElapsedMilliseconds
$summary = [ordered]@{
    at = (Get-Date).ToString('s')
    dir = $Dir
    total = $rows.Count
    passed = $pass
    failed = $rows.Count - $pass
    totalMs = $totalMs
    wallMs = $wallMs
    totalTokens = $totalTok
    grouped = (-not $NoGroup)
    rows = $rows
}
$summary | ConvertTo-Json -Depth 5 | Set-Content -Path (Join-Path $Out 'latest.json') -Encoding UTF8

$md = @()
$md += "# 任务基准（$($summary.at)）"
$md += ""
$md += "通过 **$pass / $($rows.Count)**；实际耗时 $([math]::Round($wallMs / 1000, 1)) 秒（各任务累计 $([math]::Round($totalMs / 1000, 1)) 秒）；总 token **$totalTok**。"
$md += ""
$md += "实际耗时是从脚本开始到全部任务跑完的墙上时间，包含起守护进程、分组清场；表格里的「耗时」是单条任务自己的毫秒数，加起来不等于实际耗时。"
$md += ""
$md += "多出来的时间：起守护进程 $([math]::Round($statServe / 1000, 1)) 秒，钩子 $([math]::Round($statHook / 1000, 1)) 秒，重置 Office $([math]::Round($statReset / 1000, 1)) 秒，逐条准备（清产物/关文档/核对，含上面单列的钩子与重置）$([math]::Round($statPrep / 1000, 1)) 秒，其中任务内部（请求+op）$([math]::Round($statTask / 1000, 1)) 秒；收尾 $([math]::Round($statTeardown / 1000, 1)) 秒，其它 $([math]::Round([math]::Max(0, $wallMs - $statTask - $statServe - $statTeardown - $statPrep) / 1000, 1)) 秒。"
$md += ""
$md += "| 任务 | 组 | 结果 | op | 耗时 | token | 备注 |"
$md += "|---|---|---|---|---|---|---|"
foreach ($r in $rows) {
    $md += ("| {0} | {1} | {2} | {3} | {4:N0} ms | {5} | {6} |" -f $r.task, $r.group, $(if ($r.ok) { '✅' } else { '❌' }), $r.ops, $r.ms, $r.tokens, ($r.error -replace '\|', '\|'))
}
$md += ""
$md | Set-Content -Path (Join-Path $Out 'summary.md') -Encoding UTF8

# 收工：我们起的守护进程自己关掉（别人起的别动），再把三个 Office 清干净。
$teardown = [Diagnostics.Stopwatch]::StartNew()
if ($serveProc) {
    try { $serveProc | Stop-Process -Force } catch { }
    Start-Sleep -Milliseconds 300
    # serve 会拉起 app-host 子进程（EXCEL/WINWORD/POWERPNT 的宿主）；cmd 包装器一死它们会变孤儿，
    # 所以按"开跑前不在、现在在"的差集再收一遍。
    Get-Process hta -ErrorAction SilentlyContinue |
        Where-Object { $htaBefore -notcontains $_.Id } |
        ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch { } }
}
foreach ($app in $officeApps.Keys) { Reset-App $app }
Reset-Browser
$statTeardown = $teardown.ElapsedMilliseconds
$wallMs = [long]$wall.ElapsedMilliseconds

Write-Host ''
Write-Host ("通过 {0}/{1}，实际耗时 {2:N1} 秒（各任务累计 {3:N1} 秒），总 token {4}" -f `
    $pass, $rows.Count, ($wallMs / 1000), ($totalMs / 1000), $totalTok) `
    -ForegroundColor $(if ($pass -eq $rows.Count) { 'Green' } else { 'Yellow' })
Write-Host ("  多出来的时间：起守护进程 {0:N1} 秒，钩子 {1:N1} 秒，重置 Office {2:N1} 秒，收尾 {3:N1} 秒，逐条准备（清产物/关文档/核对，含上面单列的钩子与重置）{5:N1} 秒，其中任务内部（请求+op）{6:N1} 秒，其它 {4:N1} 秒" -f `
    ($statServe / 1000), ($statHook / 1000), ($statReset / 1000), ($statTeardown / 1000), `
    ([math]::Max(0, $wallMs - $statTask - $statServe - $statTeardown - $statPrep) / 1000), ($statPrep / 1000), ($statTask / 1000)) -ForegroundColor DarkGray
if ($serveProc) { Write-Host '守护进程已停止' -ForegroundColor DarkGray }
Write-Host "产物：$(Join-Path $Out 'summary.md')"

if ($pass -ne $rows.Count) { exit 2 }
