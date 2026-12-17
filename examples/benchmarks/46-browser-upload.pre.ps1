# 基准 46 的前置：写一个带文件输入的本地页，并准备一个待上传的小文件。
# 页面在选中文件后把文件名写进 #out —— 这样任务里 upload 之后能靠 browser.text 断言，
# 而不是只在适配器返回值里自说自话。
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$tmp = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $tmp | Out-Null

$page = @'
<!doctype html>
<html lang="zh"><head><meta charset="utf-8"><title>HTA 浏览器基准 46</title></head>
<body>
<h1>文件上传基准</h1>
<input id="f" type="file">
<div id="out">还没选文件</div>
<script>
document.getElementById('f').addEventListener('change', function () {
  var files = this.files;
  if (!files || files.length === 0) { document.getElementById('out').textContent = '没选到'; return; }
  document.getElementById('out').textContent = '已选择 ' + files[0].name + ' / ' + files[0].size + ' 字节';
});
</script>
</body></html>
'@
Set-Content -Path (Join-Path $tmp 'browser-upload.html') -Value $page -Encoding UTF8

$up = Join-Path $tmp 'upload-sample.txt'
Set-Content -Path $up -Value 'HTA 基准 46 的上传样本' -Encoding UTF8
'page + sample ready'
