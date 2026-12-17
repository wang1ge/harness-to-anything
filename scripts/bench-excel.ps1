<#
Excel 加宽基准（E1）：examples\bench-excel 下 32 条（21–52），独立于 examples\benchmarks 那 138 条。
只跑这一套很快（约 32 秒），改 Excel 包时先跑它，不用整轮 4~5 分钟。

用法：
    powershell -File scripts\bench-excel.ps1            跑全部 32 条
    powershell -File scripts\bench-excel.ps1 21,26      只跑指定的几条
    powershell -File scripts\bench-excel.ps1 -Only 23   等价写法
    powershell -File scripts\bench-excel.ps1 -Out artifacts\bench-x   换个产物目录（默认 artifacts\bench-excel）
需要 Medium（普通桌面 PowerShell 或 scripts\submit-job.ps1 执行器）：Low 下 COM 会慢到 100 秒级。
#>
param([Parameter(Position = 0)][string[]]$Only = @(), [string]$Out = '')

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo

if (-not $Out) { $Out = 'artifacts\bench-excel' }
& (Join-Path $PSScriptRoot 'bench.ps1') -Dir 'examples\bench-excel' -Out $Out -Only $Only
exit $LASTEXITCODE