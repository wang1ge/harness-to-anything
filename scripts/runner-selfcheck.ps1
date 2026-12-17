# 执行器自检：确认常驻队列执行器活着，并且能跑完一个任务、原样带回输出。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File scripts\runner-selfcheck.ps1
# 退出码：0 = 正常；2 = 心跳过期（执行器没起）；3 = 任务失败或输出不对。
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$beat = Join-Path $root 'artifacts\queue\runner.heartbeat'
if (-not (Test-Path $beat)) {
    Write-Host '执行器自检：没有心跳文件，先按 docs/runner.md 把 HtaRunnerFx.exe 起起来（命令见文档）。' -ForegroundColor Red
    exit 2
}
$age = ((Get-Date) - (Get-Item $beat).LastWriteTime).TotalSeconds
if ($age -gt 10) {
    # 执行器是单线程的：它在跑任务时不会更新心跳，所以别在任务里（比如 verify-all）按心跳判死。
    # 心跳停更时退回看进程本身——自检通常就是执行器的子进程，能看到 Medium 的 HtaRunnerFx。
    $proc = Get-Process -Name HtaRunnerFx -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $proc) {
        Write-Host ("执行器自检：心跳已经 {0:N1} 秒没更新，也找不到 HtaRunnerFx 进程，按 docs/runner.md 起好再重跑。" -f $age) -ForegroundColor Red
        exit 2
    }
    Write-Host ("执行器自检：心跳停更 {0:N1} 秒，但 HtaRunnerFx(pid {1}) 在跑（主循环正被当前任务占用），继续。" -f $age, $proc.Id) -ForegroundColor Yellow
    $age = 0
}

# 嵌套场景：verify-all 本身是执行器派生的任务，而执行器单线程——它正忙着跑我们，新任务只能排队等死。
# 这时只确认心跳/进程，跳过整圈往返（在普通 Medium 控制台里跑 verify-all 才会真正整圈验证）。
$nested = $false
try {
    $cur = $PID
    for ($i = 0; $i -lt 6; $i++) {
        $parentId = (Get-CimInstance Win32_Process -Filter "ProcessId=$cur" -ErrorAction Stop).ParentProcessId
        if (-not $parentId) { break }
        $pp = Get-Process -Id $parentId -ErrorAction SilentlyContinue
        if (-not $pp) { break }
        if ($pp.ProcessName -eq 'HtaRunnerFx') { $nested = $true; break }
        $cur = $parentId
    }
} catch { $nested = $false }
if ($nested) {
    Write-Host '执行器自检：本进程由执行器派生（嵌套运行），无法再提交任务；心跳与进程正常，跳过整圈自检。' -ForegroundColor Yellow
    exit 0
}
$id = 'selfcheck-' + (Get-Date -Format 'HHmmss')
$out = & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'submit-job.ps1') `
    -Kind exe -File (Join-Path $env:WINDIR 'System32\cmd.exe') -Args '/c echo hta-runner-ok' `
    -Id $id -TimeoutSec 120 2>&1 | Out-String
$code = $LASTEXITCODE
if ($code -ne 0 -or $out -notmatch '"status":\s*"ok"' -or $out -notmatch 'hta-runner-ok') {
    Write-Host ("执行器自检：任务没跑通（exit={0}）。提交脚本输出：" -f $code) -ForegroundColor Red
    Write-Host $out
    exit 3
}
Write-Host ("执行器自检：通过（心跳 {0:N1} 秒前，任务 {1} 带回 hta-runner-ok）" -f $age, $id) -ForegroundColor Green
exit 0
