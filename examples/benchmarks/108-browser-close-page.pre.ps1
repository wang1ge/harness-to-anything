# 基准 108 的前置：两个独立本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
Set-Content -Path (Join-Path $dir 'browser-p1.html') -Value '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>第一页</title></head><body><h1>第一页标记-108</h1></body></html>' -Encoding UTF8
Set-Content -Path (Join-Path $dir 'browser-p2.html') -Value '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>第二页</title></head><body><h1>第二页标记-108</h1></body></html>' -Encoding UTF8
'two pages ready'
