# 把一条命令丢给常驻执行器（artifacts\runner\HtaRunnerFx.exe），等它跑完并返回结果。
# 用途：在低完整性会话里干活时，借执行器的普通权限去驱动 Photoshop / Office 等应用。
# 执行器只需手动双击启动一次；之后所有任务都走这里，不再弹任何窗口或安全警告。
param(
    [Parameter(Mandatory = $true)][string]$File,
    [ValidateSet('exe', 'powershell')][string]$Kind = 'exe',
    [string]$Args = '',
    [int]$TimeoutSec = 1800,
    [string]$Id = '',
    [string]$Cwd = '',
    [string]$Note = '',
    [int]$WaitSec = 0
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$queue = Join-Path $root 'artifacts\queue'
$inDir = Join-Path $queue 'in'
$outDir = Join-Path $queue 'out'
New-Item -ItemType Directory -Force -Path $inDir, $outDir | Out-Null

# 低完整性会话看不到普通权限进程的 Name，改用心跳判断执行器是否还活着
$heartbeat = Join-Path $queue 'runner.heartbeat'
$alive = $false
if (Test-Path $heartbeat) {
    $age = (Get-Date) - (Get-Item $heartbeat).LastWriteTime
    $alive = $age.TotalSeconds -lt 8
}
if (-not $alive) {
    throw "执行器没在跑。请先手动双击一次：$(Join-Path $root 'artifacts\runner\HtaRunnerFx.exe')"
}

if ([string]::IsNullOrWhiteSpace($Id)) {
    $Id = 'job-' + (Get-Date).ToString('MMdd-HHmmss-fff')
}
$jobPath = Join-Path $inDir ($Id + '.job')
$resultPath = Join-Path $outDir ($Id + '.result.json')
if (Test-Path $resultPath) { Remove-Item $resultPath -Force }

$lines = @(
    "kind=$Kind",
    "file=$File",
    "args=$Args",
    "timeoutSec=$TimeoutSec",
    "note=$Note"
)
if ($Cwd) { $lines += "cwd=$Cwd" }
# job 文件用 UTF-8（无 BOM）写：ASCII 会把中文路径/备注变成 ?，执行器读回来就是错的
[IO.File]::WriteAllText($jobPath, ($lines -join "`r`n"), (New-Object Text.UTF8Encoding($false)))

if ($WaitSec -le 0) { $WaitSec = $TimeoutSec + 60 }
$deadline = (Get-Date).AddSeconds($WaitSec)
while ((Get-Date) -lt $deadline) {
    if (Test-Path $resultPath) { break }
    Start-Sleep -Milliseconds 400
}
if (-not (Test-Path $resultPath)) {
    Write-Host "任务 $Id 还没结束（已等 $WaitSec 秒），可稍后看：$resultPath"
    exit 3
}

$raw = Get-Content $resultPath -Raw -Encoding UTF8
Write-Output $raw
$result = $raw | ConvertFrom-Json
if ($result.status -ne 'ok') { exit 1 }
exit 0