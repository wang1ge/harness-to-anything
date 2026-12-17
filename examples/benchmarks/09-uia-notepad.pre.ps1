# 基准 09 的前置：起一个干净的记事本窗口（清掉未保存内容）
# 约定：bench.ps1 在跑 <任务>.json 之前会执行同名 .pre.ps1，跑完后执行 .post.ps1。
$ErrorActionPreference = 'Stop'

Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
Start-Process notepad.exe | Out-Null

# 等窗口真的可交互（最多 5 秒）
$deadline = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline) {
    $p = Get-Process notepad -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($p -and $p.MainWindowHandle -ne 0) { break }
    Start-Sleep -Milliseconds 200
}
Start-Sleep -Milliseconds 400
'notepad ready'