# 基准 53 的前置：写一个标题固定的本地页面。
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Get-Location) 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><meta charset="utf-8"><title>HTA 53</title>'
$html += '<h1 id="h">HTA 53 tabs</h1>'
$html += '<p>status / pages / new_page / switch_page / close_page</p>'
[IO.File]::WriteAllText((Join-Path $dir 'browser-status.html'), $html, (New-Object Text.UTF8Encoding($false)))
'page written'
