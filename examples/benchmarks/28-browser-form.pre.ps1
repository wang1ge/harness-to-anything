# 基准 28/29 的前置：写两个本地页面到 artifacts\tmp。
# 页面放在仓库里、由任务用相对路径打开，省得把本机绝对路径钉进 JSON
# （browser.navigate 认相对路径，会转成 file:// 打开）。
$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$tmp = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

$login = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 浏览器基准 28</title></head>
<body>
<h1>登录表单基准</h1>
<form id="f">
  <label for="name">名字</label>
  <input id="name" name="name" type="text">
  <label for="country">国家</label>
  <select id="country" name="country">
    <option value="cn">中国</option>
    <option value="us">美国</option>
  </select>
  <button id="go" type="button">提交</button>
</form>
<div id="out">还没提交</div>
<script>
document.getElementById('go').addEventListener('click', function () {
  var n = document.getElementById('name').value;
  var c = document.getElementById('country').value;
  document.getElementById('out').textContent = '填了 ' + n + ' / ' + c;
});
</script>
</body></html>
'@

$second = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 浏览器基准 29 第二页</title></head>
<body><h1>第二页</h1><p id="mark">HTA 浏览器基准 29：第二页的标记文本</p></body></html>
'@

Set-Content -Path (Join-Path $tmp 'browser-login.html') -Value $login -Encoding UTF8
Set-Content -Path (Join-Path $tmp 'browser-second.html') -Value $second -Encoding UTF8
'pages ready'
