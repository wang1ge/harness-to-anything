# 基准 64 的前置：起一个带固定调试端口的 headless Edge（独立 profile），并写本地页面。
$ErrorActionPreference = 'Stop'
$repo = Get-Location
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><meta charset="utf-8"><title>HTA 64</title><h1>HTA 64 attach</h1>'
[IO.File]::WriteAllText((Join-Path $dir 'attach-64.html'), $html, (New-Object Text.UTF8Encoding($false)))
$prof = Join-Path $dir 'browser-profile-64c'
if (Test-Path $prof) { Remove-Item $prof -Recurse -Force -ErrorAction SilentlyContinue }
$exe = 'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe'
Start-Process $exe -ArgumentList @('--headless=new', '--remote-debugging-port=9338', ('--user-data-dir=' + $prof), '--no-first-run', ('file:///' + ((Join-Path $dir 'attach-64.html') -replace '\\','/'))) | Out-Null
$deadline = (Get-Date).AddSeconds(10)
while ((Get-Date) -lt $deadline) {
    $c = New-Object Net.Sockets.TcpClient
    try { $c.Connect('127.0.0.1', 9338); $c.Close(); break } catch { $c.Close(); Start-Sleep -Milliseconds 200 }
}
if ((Get-Date) -ge $deadline) { throw 'edge debug port 9338 did not come up' }
'edge 9338 ready'
