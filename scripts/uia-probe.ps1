param(
    [string[]]$Targets = @('notepad', 'UV4', 'explorer', 'msedge', 'chrome'),
    [int]$Depth = 4
)

$ErrorActionPreference = 'Stop'

# UIA 覆盖率探针：对每个正在运行的目标进程跑一次 uia.tree(all=true)，
# 统计节点数、命名率、可交互节点数、耗时。用来判断某个应用值不值得做 UIA 适配。
# 必须在普通（Medium）PowerShell 里运行；沙箱（Low）看不到交互桌面。\n# Office 三件套默认不测：它们有 L0 的 COM 适配器，UIA 树又大又慢（Excel 网格可达数万节点）。

$root = Split-Path -Parent $PSScriptRoot
$hta = Join-Path $root 'scripts\hta.cmd'
if (-not (Test-Path $hta)) { throw "找不到 $hta" }

$interactive = @('Button', 'Edit', 'MenuItem', 'ListItem', 'Tab', 'TabItem',
    'ComboBox', 'CheckBox', 'RadioButton', 'Slider', 'TreeItem', 'Hyperlink',
    'Spinner', 'SplitButton', 'DataItem')

Write-Host ''
Write-Host ("{0,-12} {1,-28} {2,6} {3,7} {4,6} {5,8} {6,9}" -f 'process', 'window', 'nodes', 'named%', 'id%', 'clickable', 'ms')
Write-Host ('-' * 88)

$total = 0
$usable = 0

foreach ($name in $Targets) {
    $procs = @(Get-Process -Name $name -ErrorAction SilentlyContinue)
    if ($procs.Count -eq 0) {
        Write-Host ("{0,-12} {1}" -f $name, '(not running, skipped)')
        continue
    }

    # PS 5.1 的坑：单个元素的数组经管道会给 ConvertTo-Json 拆成对象，必须手工包 [ ]，
    # 否则 hta 收到的是 {op:...} 而不是 [{op:...}]，会当成 0 个 op、返回空结果。
    $one = @{ op = 'uia.tree'; args = @{ process = $name; depth = $Depth; all = $true } } | ConvertTo-Json -Depth 6 -Compress
    $ops = '[' + $one + ']'
    $tmp = Join-Path $env:TEMP ("uia-probe-{0}.json" -f $name)
    [IO.File]::WriteAllText($tmp, $ops, (New-Object System.Text.UTF8Encoding($false)))

    $watch = [Diagnostics.Stopwatch]::StartNew()
    # PS 5.1 的坑：原生命令的 stderr 在 ErrorActionPreference=Stop 下会变成终止错误，
    # 即使已经 2>$null。这里临时放宽，只为了安静地丢掉 hta 的告警。
    $saved = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    $raw = & $hta run $tmp 2>$null
    $ErrorActionPreference = $saved
    $watch.Stop()
    Remove-Item $tmp -Force -ErrorAction SilentlyContinue

    $parsed = $null
    try { $parsed = ($raw | Out-String) | ConvertFrom-Json } catch { }
    if ($null -eq $parsed -or -not $parsed.ok) {
        $err = if ($parsed) { $parsed.results[0].error } else { '输出不是 JSON' }
        Write-Host ("{0,-12} {1,-28} ERROR: {2}" -f $name, '-', $err)
        continue
    }

    $r = $parsed.results[0]
    $data = $r.data
    $nodes = @($data.nodes)
    $count = [int]$data.count
    $total++
    if ($count -eq 0) {
        Write-Host ("{0,-12} {1,-28} {2,6} (empty tree)" -f $name, $data.window.title, $count)
        continue
    }

    $named = @($nodes | Where-Object { $_.name -ne '' }).Count
    $withId = @($nodes | Where-Object { $_.id -ne '' }).Count
    $clickable = @($nodes | Where-Object { $interactive -contains $_.type }).Count
    $namedPct = [math]::Round(100.0 * $named / $count, 1)
    $idPct = [math]::Round(100.0 * $withId / $count, 1)

    $title = [string]$data.window.title
    if ($title.Length -gt 26) { $title = $title.Substring(0, 26) + '..' }

    Write-Host ("{0,-12} {1,-28} {2,6} {3,6}% {4,5}% {5,8} {6,9}" -f $name, $title, $count, $namedPct, $idPct, $clickable, $r.ms)

    if ($namedPct -ge 50 -and $clickable -ge 5) { $usable++ }
}

Write-Host ('-' * 88)
Write-Host ("扫描了 {0} 个进程；其中 {1} 个看起来值得做 UIA（命名率>=50% 且可交互节点>=5）。" -f $total, $usable)
Write-Host '说明：named% 低说明控件没有可读名字，只能靠 id/class/位置猜；clickable 是按钮/输入框/菜单项等可操作节点的数量。'

exit 0
