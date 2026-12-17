# 基准收尾：兜底关掉记事本（先 CloseMainWindow，再 Kill，最后 taskkill）
$procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
if ($procs.Count -eq 0) { 'notepad: none'; return }
foreach ($p in $procs) { try { $p.CloseMainWindow() | Out-Null } catch { } }
Start-Sleep -Milliseconds 800
$procs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
foreach ($p in $procs) { try { $p.Kill() } catch { } }
Start-Sleep -Milliseconds 400
$left = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -match '^(notepad|Notepad)$' })
foreach ($p in $left) { & taskkill.exe /F /PID $p.Id *> $null }
"notepad: cleaned=$($procs.Count)"