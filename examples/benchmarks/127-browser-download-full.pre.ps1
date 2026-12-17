# 基准 127 的前置：生成 256 KB 样例文件与下载页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$bytes = New-Object byte[] (256 * 1024)
for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [byte](65 + ($i % 26)) }
[IO.File]::WriteAllBytes((Join-Path $dir 'sample-127.bin'), $bytes)
$html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>下载页 127</title></head><body><h1>下载页</h1><a id="dl" href="sample-127.bin">下载样例</a></body></html>'
Set-Content -Path (Join-Path $dir 'browser-dl.html') -Value $html -Encoding UTF8
"sample bytes=$($bytes.Length)"
