# 基准 131 的前置：写一个空白本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>空白页 131</title></head><body><h1>空白页</h1></body></html>'
Set-Content -Path (Join-Path $dir 'browser-blank.html') -Value $html -Encoding UTF8
'blank page ready'
