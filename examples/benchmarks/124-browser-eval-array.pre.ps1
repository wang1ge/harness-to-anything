# 基准 124 的前置：写一个带 5 个链接的本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$links = 1..5 | ForEach-Object { '<li><a href="/p' + $_ + '.html">第' + $_ + '页</a></li>' }
$html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>链接页 124</title></head><body><h1>链接页</h1><ul>' + ($links -join '') + '</ul></body></html>'
Set-Content -Path (Join-Path $dir 'browser-links.html') -Value $html -Encoding UTF8
'links page ready'
