<#
基准 344 前置：写一个只有标题的本地页（eval 用）
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$html = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>344 eval</title></head>
<body><h1>EVAL-344</h1><p>这一页只用来跑 eval。</p></body></html>
'@

Set-Content -Path (Join-Path $dir 'browser-wide-344.html') -Value $html -Encoding UTF8
'page ready'
