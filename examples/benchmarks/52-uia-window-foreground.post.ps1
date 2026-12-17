# 基准 52 的收尾：直接杀进程，避免 alt+f4 弹「是否保存」。
Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 300
'notepad closed'