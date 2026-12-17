# 基准 132 的前置：写一个带 select 与 change 监听的本地页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$lines = @(
  '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>下拉页 132</title></head><body>',
  '<h1>下拉页</h1>',
  '<select id="city"><option value="">请选择</option><option value="bj">北京</option><option value="sh">上海</option></select>',
  '<p id="msg"></p>',
  '<script>',
  "document.getElementById('city').addEventListener('change', function (e) {",
  "  var t = e.target;",
  "  var text = t.options[t.selectedIndex].textContent;",
  "  document.getElementById('msg').textContent = '选中：' + text + '（' + t.value + '）';",
  '});',
  '</script>',
  '</body></html>'
)
Set-Content -Path (Join-Path $dir 'browser-select.html') -Value ($lines -join "`r`n") -Encoding UTF8
'select page ready'
