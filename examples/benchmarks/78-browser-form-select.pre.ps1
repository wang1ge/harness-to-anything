# 基准 78 的前置：写一个带 input / select / checkbox 的本地表单页。
$ErrorActionPreference = 'Stop'
$dir = Join-Path (Get-Location) 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$html = '<!doctype html><meta charset="utf-8"><title>HTA 78 form</title>'
$html += '<label>姓名 <input id="name"></label>'
$html += '<label>城市 <select id="city"><option value="bj">北京</option><option value="sh">上海</option></select></label>'
$html += '<label><input type="checkbox" id="agree"> 同意</label>'
$html += '<button id="submit">提交</button>'
$html += '<pre id="out">未提交</pre>'
$html += '<script>'
$html += 'document.getElementById("submit").onclick = function () {'
$html += '  var ok = document.getElementById("agree").checked ? "同意" : "未同意";'
$html += '  document.getElementById("out").textContent ='
$html += '    document.getElementById("name").value + " / " + document.getElementById("city").value + " / " + ok;'
$html += '};'
$html += '</script>'
[IO.File]::WriteAllText((Join-Path $dir 'browser-form.html'), $html, (New-Object Text.UTF8Encoding($false)))
'form page written'
