# 基准 56 的前置：起一个干净记事本。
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
'notepad ready'
