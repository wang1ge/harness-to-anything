<#
基准 342 前置：写一个本地表单页（输入框 + 下拉 + 文本域 + 汇总按钮）
#>
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$html = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>342 表单</title></head>
<body>
  <input id="name" value="" />
  <select id="city"><option value="bj">北京</option><option value="sh">上海</option><option value="sz">深圳</option></select>
  <textarea id="note"></textarea>
  <button id="ok" onclick="document.querySelector('#out').textContent=[document.querySelector('#name').value,document.querySelector('#city').value,document.querySelector('#note').value].join('/')">汇总</button>
  <p id="out"></p>
</body></html>
'@

Set-Content -Path (Join-Path $dir 'browser-wide-342.html') -Value $html -Encoding UTF8
'page ready'
