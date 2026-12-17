# 基准 45 的前置：写一个只有按钮和容器的本地页。
# 页面里不放任何「HTA45」字样——那句话只能由 browser.eval 在运行时注入，
# 这样 browser.text 命中就证明 eval 真的在当前页面上下文里跑过。
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$tmp = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

$page = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 浏览器基准 45</title></head>
<body>
<h1>eval 注入基准</h1>
<button id="add" type="button">添加</button>
<div id="box"></div>
<script>
document.getElementById('add').addEventListener('click', function () {
  var p = document.createElement('p');
  p.textContent = '按钮点了';
  document.getElementById('box').appendChild(p);
});
</script>
</body></html>
'@

Set-Content -Path (Join-Path $tmp 'browser-dom.html') -Value $page -Encoding UTF8
'page ready'
