<#
基准 345 前置：写一个本地页，用来点一个不存在的选择器
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$html = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>345 页面</title></head>
<body><h1>345</h1><button id="ok">按钮</button></body></html>
'@

Set-Content -Path (Join-Path $dir 'browser-wide-345.html') -Value $html -Encoding UTF8
'page ready'
