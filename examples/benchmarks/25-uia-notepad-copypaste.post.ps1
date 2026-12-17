# 基准收尾：兜底关掉记事本。
# 1) 先 CloseMainWindow，让新版记事本正常保存会话状态（强杀会留下会话恢复，下次又冒出来）；
# 2) 还活着就 Kill；3) 最后用 taskkill 兜底，并打印结果，失败时能在 _raw\<任务>.post.hook.log 里看到。
$procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
if ($procs.Count -eq 0) { 'notepad: none'; return }
foreach ($p in $procs) { try { $p.CloseMainWindow() | Out-Null } catch { } }
Start-Sleep -Milliseconds 800
$procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
foreach ($p in $procs) {
    try { $p.Kill() } catch { }
}
Start-Sleep -Milliseconds 500
$left = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
foreach ($p in $left) { & taskkill.exe /F /PID $p.Id *> $null }
$left = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
"notepad: cleaned=$($procs.Count) left=$($left.Count)"