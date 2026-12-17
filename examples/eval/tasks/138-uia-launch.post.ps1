# 基准 138 收尾：确认「自己拉起的记事本」已经被 uia 适配器关掉
# 任务结束后适配器 DisposeAsync 只关 _launched 名单里的进程；这里做取证记录（钩子失败不算任务失败）。
$left = @(Get-Process notepad -ErrorAction SilentlyContinue)
if ($left.Count -eq 0) {
    'notepad: none（自己拉起的已关闭）'
} else {
    "notepad: left=$($left.Count) pid=$($left[0].Id)"
    foreach ($p in $left) { try { $p.Kill() } catch { } }
    Start-Sleep -Milliseconds 400
    $rest = @(Get-Process notepad -ErrorAction SilentlyContinue)
    "notepad: 兜底清理后剩 $($rest.Count)"
}