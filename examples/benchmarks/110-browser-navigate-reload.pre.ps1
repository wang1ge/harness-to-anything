# 基准 110 的前置：每次加载把计数器置 0 的本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>计数器</title></head><body><h1>计数器页</h1><script>window.__n = 0;</script></body></html>'
Set-Content -Path (Join-Path $dir 'browser-counter.html') -Value $html -Encoding UTF8
'counter page ready'
