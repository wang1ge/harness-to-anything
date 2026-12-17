# 基准 25 的前置：起一个干净的记事本窗口（清掉未保存内容）
$ErrorActionPreference = 'Stop'

Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
Start-Process notepad.exe | Out-Null

$deadline = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline) {
    $p = Get-Process notepad -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($p -and $p.MainWindowHandle -ne 0) { break }
    Start-Sleep -Milliseconds 200
}
Start-Sleep -Milliseconds 400
'notepad ready'