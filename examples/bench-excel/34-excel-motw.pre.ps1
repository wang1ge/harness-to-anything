# 34 的现场：造一份「从网上下载」的工作簿。
# 复制一份空白簿，再往 NTFS 备用数据流 Zone.Identifier 里写 ZoneId=3（=Internet）。
# 打不上标记（非 NTFS / 受限会话）就照常复制——任务里的 unblocked 断言会失败，正好说明环境不支持。
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dst = Join-Path $repo 'artifacts\bench-excel\34-motw.xlsx'
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $dst) | Out-Null
Copy-Item (Join-Path $repo 'src\Hta.Excel\blank.xlsx') $dst -Force
try {
    Set-Content -Path ($dst + ':Zone.Identifier') -Value "[ZoneTransfer]`r`nZoneId=3" -Encoding ASCII -ErrorAction Stop
    Write-Host '   已给 34-motw.xlsx 打上网络标记（ZoneId=3）'
}
catch {
    Write-Host ('   打不上网络标记（非 NTFS？）：' + $_.Exception.Message) -ForegroundColor Yellow
}
