# 宏基准跑分（30/31）：一条命令跑两个开放式组合任务，各自独立输出目录。
# 由 Medium 完整性环境拉起（WScript.Shell 建 .lnk 后 explorer 启动），因为低完整性进程里 Office 起不来。
param()
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
foreach ($n in 30, 31) {
    $out = Join-Path 'artifacts\bench' "macro$n"
    New-Item -ItemType Directory -Force -Path $out | Out-Null
    & $ps -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'bench.ps1') `
        -Out $out -Only $n -TimeoutSec 180 -NoGroup
    "macro$n exit=$LASTEXITCODE" | Out-File (Join-Path $out 'run.log') -Encoding utf8 -Append
}
"done" | Out-File (Join-Path $root 'artifacts\bench\macro-done.txt') -Encoding utf8