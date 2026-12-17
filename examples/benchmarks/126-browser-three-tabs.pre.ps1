# 基准 126 的前置：写三个带不同标记的本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
foreach ($i in 1..3) {
  $html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>TAB-' + $i + '</title></head><body><h1>TAB-' + $i + '</h1><p>这是第 ' + $i + ' 个标签页。</p></body></html>'
  Set-Content -Path (Join-Path $dir ('browser-t' + $i + '.html')) -Value $html -Encoding UTF8
}
'tabs ready'
