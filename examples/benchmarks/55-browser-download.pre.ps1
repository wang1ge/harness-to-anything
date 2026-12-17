# 基准 55 的前置：造一个 2 MB 的二进制文件和带下载链接的页面。
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Get-Location) 'artifacts\tmp\dl-bench'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$bytes = New-Object byte[] 2097152
(New-Object Random 55).NextBytes($bytes)
[IO.File]::WriteAllBytes((Join-Path $dir 'a.bin'), $bytes)
$html = '<!doctype html><meta charset="utf-8"><title>HTA 55</title><a id="d" href="a.bin">download a.bin</a>'
[IO.File]::WriteAllText((Join-Path $dir 'index.html'), $html, (New-Object Text.UTF8Encoding($false)))
if (Test-Path $out) { Remove-Item $out -Recurse -Force -ErrorAction SilentlyContinue }
'download page ready'
