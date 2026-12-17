# 基准 79 的前置：写一个 600 ms 后才出现 #ready 的本地页面（纯 ASCII，避免编码问题）。
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Get-Location) 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><meta charset="utf-8"><title>HTA 79 async</title>'
$html += '<p id="ready">waiting</p>'
$html += '<script>setTimeout(function () { document.getElementById("ready").textContent = "READY-79"; }, 600);</script>'
[IO.File]::WriteAllText((Join-Path $dir 'browser-async.html'), $html, (New-Object Text.UTF8Encoding($false)))
'async page written'
