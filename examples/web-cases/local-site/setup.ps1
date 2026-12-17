# 本地确定性站点：给 examples/web-cases/local-site 的四条用例准备页面。
# 为什么不用公网站：web-case 要能天天复跑，公网会变（改版/风控/断网），本地页只依赖仓库自身。
# 用法：powershell -NoProfile -ExecutionPolicy Bypass -File examples\web-cases\local-site\setup.ps1
# 页面写到 artifacts\tmp\local-site\，任务里用相对路径打开（browser.navigate 会转 file://）。
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent (Split-Path -Parent $PSScriptRoot))
$dir = Join-Path $repo 'artifacts\tmp\local-site'
New-Item -ItemType Directory -Force -Path $dir | Out-Null

$login = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 本地站 · 登录</title></head>
<body>
<h1>本地站登录</h1>
<form id="f" onsubmit="return false">
  <label for="user">账号</label><input id="user" type="text">
  <label for="pass">密码</label><input id="pass" type="password">
  <button id="go" type="button">登录</button>
</form>
<div id="welcome">未登录</div>
<script>
document.getElementById('go').addEventListener('click', function () {
  var u = document.getElementById('user').value.trim();
  var p = document.getElementById('pass').value;
  if (!u || !p) { document.getElementById('welcome').textContent = '缺账号或密码'; return; }
  document.getElementById('welcome').textContent = '欢迎 ' + u + '，登录成功';
});
</script>
</body></html>
'@

$list = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 本地站 · 列表 第 1 页</title></head>
<body>
<h1>工单列表</h1>
<ul id="items">
  <li data-id="1">第一条：打印机驱动缺失</li>
  <li data-id="2">第二条：Excel 打开很慢</li>
  <li data-id="3">第三条：会议室投影没信号</li>
</ul>
<a id="next" href="list-2.html">下一页</a>
</body></html>
'@

$list2 = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 本地站 · 列表 第 2 页</title></head>
<body>
<h1>工单列表</h1>
<ul id="items">
  <li data-id="4">第二页条目：VPN 连不上</li>
  <li data-id="5">第二页条目：共享盘权限</li>
</ul>
<a id="prev" href="list.html">上一页</a>
</body></html>
'@

$upload = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 本地站 · 上传</title></head>
<body>
<h1>附件上传</h1>
<input id="f" type="file">
<div id="out">还没选文件</div>
<script>
document.getElementById('f').addEventListener('change', function () {
  var fs = this.files;
  if (!fs || fs.length === 0) { document.getElementById('out').textContent = '没选到'; return; }
  document.getElementById('out').textContent = '已选择 ' + fs[0].name + ' / ' + fs[0].size + ' 字节';
});
</script>
</body></html>
'@

Set-Content -Path (Join-Path $dir 'login.html') -Value $login -Encoding UTF8
Set-Content -Path (Join-Path $dir 'list.html') -Value $list -Encoding UTF8
Set-Content -Path (Join-Path $dir 'list-2.html') -Value $list2 -Encoding UTF8
Set-Content -Path (Join-Path $dir 'upload.html') -Value $upload -Encoding UTF8
Set-Content -Path (Join-Path $dir 'upload-sample.txt') -Value 'HTA 本地站上传样本' -Encoding UTF8
"local site ready: $dir"
