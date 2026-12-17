# 基准 125 的前置：写一个带 required 校验的表单页
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$lines = @(
  '<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>表单 125</title></head><body>',
  '<h1>表单页</h1>',
  '<form id="f"><input id="name" required placeholder="姓名"><button id="go" type="submit">提交</button></form>',
  '<p id="msg"></p>',
  '<script>',
  "document.getElementById('name').addEventListener('invalid', function () {",
  "  document.getElementById('msg').textContent = '请填写姓名';",
  '});',
  "document.getElementById('f').addEventListener('submit', function (e) {",
  '  e.preventDefault();',
  "  var v = document.getElementById('name').value.trim();",
  "  document.getElementById('msg').textContent = v ? ('提交成功：' + v) : '请填写姓名';",
  '});',
  '</script>',
  '</body></html>'
)
Set-Content -Path (Join-Path $dir 'browser-form.html') -Value ($lines -join "`r`n") -Encoding UTF8
'form page ready'
