# 基准 107 的前置：两个下拉 + 文本域 + 回显按钮
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = @"
<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>多选</title></head><body>
<select id="city"><option value="bj">北京</option><option value="sh">上海</option><option value="sz">深圳</option></select>
<select id="level"><option value="L1">一级</option><option value="L2">二级</option><option value="L3">三级</option></select>
<textarea id="note"></textarea>
<button id="ok">确定</button><div id="out">待选</div>
<script>
document.getElementById('ok').addEventListener('click', function () {
  document.getElementById('out').textContent =
    document.getElementById('city').value + '/' + document.getElementById('level').value + ' :: ' + document.getElementById('note').value;
});
</script></body></html>
"@
Set-Content -Path (Join-Path $dir 'browser-picks.html') -Value $html -Encoding UTF8
'picks page ready'
