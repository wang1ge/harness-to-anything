# 基准 106 的前置：写一个约 3 000 字的本地长文页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$body = ('<p>' + ('长文本填充，用于检验正文截断。' * 200) + '</p><p>末尾标记-106</p>')
$html = '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>长文页</title></head><body><h1>长文页</h1>' + $body + '</body></html>'
Set-Content -Path (Join-Path $dir 'browser-long.html') -Value $html -Encoding UTF8
'long page ready'
