<#
基准 341 前置：写一个本地页（标题 + 正文 + 按钮）
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$html = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>341 页面</title></head>
<body>
  <h1>341 标题</h1>
  <p>正文标记-341：这一行应该被 browser.text 读到。</p>
  <button id="ok" onclick="document.querySelector('#out').textContent='已点击-341'">按钮</button>
  <p id="out"></p>
</body></html>
'@

Set-Content -Path (Join-Path $dir 'browser-wide-341.html') -Value $html -Encoding UTF8
'page ready'
