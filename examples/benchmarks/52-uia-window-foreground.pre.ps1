# 基准 52 的前置：以最小化方式起一个记事本，验证适配器会自动还原窗口再输入。
$ErrorActionPreference = 'Stop'

Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
Start-Process notepad.exe -WindowStyle Minimized | Out-Null

$deadline = (Get-Date).AddSeconds(5)
while ((Get-Date) -lt $deadline) {
    $p = Get-Process notepad -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($p -and $p.MainWindowHandle -ne 0) { break }
    Start-Sleep -Milliseconds 200
}
Start-Sleep -Milliseconds 500
'notepad minimized'