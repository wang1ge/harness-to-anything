<#
基准 346 前置：写两个本地页，验证两个标签的正文互不串
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$a = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>343 A</title></head>
<body><h1>页面A-343</h1><p>这是第一个标签。</p></body></html>
'@

$b = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>343 B</title></head>
<body><h1>页面B-346</h1><p>这是第二个标签。</p></body></html>
'@

Set-Content -Path (Join-Path $dir 'browser-wide-343a.html') -Value $a -Encoding UTF8
Set-Content -Path (Join-Path $dir 'browser-wide-343b.html') -Value $b -Encoding UTF8
'pages ready'
