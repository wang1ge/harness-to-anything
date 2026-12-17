<#
每包加宽基准（E1）：examples\bench-wide 下 30 条（Word/PPT/剪贴板/UIA/浏览器/PS 各 5–6 条），
独立于 examples\benchmarks 那 138 条——那套已经通过，不必每轮重跑。

用法：
    powershell -File scripts\bench-wide.ps1            跑全部
    powershell -File scripts\bench-wide.ps1 301,305    只跑指定的几条（按编号前缀精确匹配）
    powershell -File scripts\bench-wide.ps1 -Only 302  等价写法
    powershell -File scripts\bench-wide.ps1 -Out artifacts\bench-x   换个产物目录（默认 artifacts\bench-wide）
需要 Medium（普通桌面 PowerShell 或 scripts\submit-job.ps1 执行器）：Low 下 COM 会慢到 100 秒级。
#>
param([Parameter(Position = 0)][string[]]$Only = @(), [string]$Out = '')

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo

if (-not $Out) { $Out = 'artifacts\bench-wide' }
& (Join-Path $PSScriptRoot 'bench.ps1') -Dir 'examples\bench-wide' -Out $Out -Only $Only
exit $LASTEXITCODE
