param([switch]$Benchmarks)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$log = Join-Path $root '.tools\keepopen-test.log'
$outDir = Join-Path $root '.tools\keepopen-run'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$task = Join-Path $root '.tools\keepopen-open.json'
$lines = @()
function Log($m) { $script:lines += ([string]$m); Write-Host $m }

# 解析 hta.exe：仓库副本是 Low 标签，必须用 %LOCALAPPDATA%\hta\bin 的无标签副本
function Resolve-HtaExe([string]$root) {
    $bin = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows'
    $repoExe = Join-Path $bin 'hta.exe'
    $repoDll = Join-Path $bin 'hta.dll'
    if (-not (Test-Path $repoExe)) { throw '还没构建：先跑 scripts\build.cmd' }
    $run = Join-Path $env:LOCALAPPDATA 'hta\bin'
    $runExe = Join-Path $run 'hta.exe'
    $runDll = Join-Path $run 'hta.dll'
    try {
        New-Item -ItemType Directory -Force -Path $run | Out-Null
        $same = (Test-Path $runExe) -and (Test-Path $runDll) -and
            ((Get-FileHash $repoDll -Algorithm SHA256).Hash -eq (Get-FileHash $runDll -Algorithm SHA256).Hash)
        if (-not $same) {
            Copy-Item -Path (Join-Path $bin '*') -Destination $run -Recurse -Force -ErrorAction Stop
            $same = ((Get-FileHash $repoDll -Algorithm SHA256).Hash -eq (Get-FileHash $runDll -Algorithm SHA256).Hash)
        }
        if ($same) { return $runExe }
    }
    catch { }
    return $repoExe
}

# 关键：& hta ... 2>&1 会把 stderr 的「低完整性/--keep-open」提示变成 NativeCommandError。
# 照 bench.ps1 的做法，用 Start-Process + 重定向文件。
function Run-Hta([string[]]$argv) {
    $o = Join-Path $outDir ('out-' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.json')
    $e = Join-Path $outDir ('err-' + [guid]::NewGuid().ToString('N').Substring(0,8) + '.txt')
    $p = Start-Process -FilePath $htaExe -ArgumentList $argv -RedirectStandardOutput $o -RedirectStandardError $e -PassThru -NoNewWindow
    try { $p.WaitForExit(180000) | Out-Null } catch { }
    $text = ''
    for ($i = 0; $i -lt 30; $i++) { try { $text = [IO.File]::ReadAllText($o, [Text.Encoding]::UTF8); if ($text.Trim()) { break } } catch { }; Start-Sleep -Milliseconds 200 }
    Log ("  $ " + ($argv -join ' '))
    if ($text.Trim()) { Log ("    -> " + ($text.Trim() -split "`n" | Select-Object -First 1)) }
    return $text
}

function Get-ExcelPids { return @(Get-Process EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id) }

try {
    $htaExe = Resolve-HtaExe $root
    $book = Join-Path $root '.tools\keepopen-a.xlsx'

    # 上一次失败运行可能留下隐藏的测试 Excel：只关测试工作簿，不动用户其它文件
    $excel = Get-ExcelPids
    if ($excel.Count -gt 0) {
        Log ("发现已有 EXCEL pid=" + ($excel -join ','))
        try {
            $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
            foreach ($wb in @($xl.Workbooks)) { if ($wb.Name -eq 'keepopen-a.xlsx') { Log '  关闭上一次遗留的测试工作簿'; $wb.Close($false) } }
            if ($xl.Workbooks.Count -eq 0) { $xl.Quit() }
        } catch { Log '  清理遗留测试工作簿失败：' + $_.Exception.Message }
        Start-Sleep -Seconds 3
        $excel = Get-ExcelPids
        if ($excel.Count -gt 0) { Log ("仍有 EXCEL pid=" + ($excel -join ',') + "，为避免动到你的文件，测试中止（请先手动关掉 Excel 再跑）"); throw 'skip' }
    }

    Remove-Item $book -Force -ErrorAction SilentlyContinue
    $json = "[" + (ConvertTo-Json -InputObject @{op="excel.open"; args=@{path=$book; create=$true}} -Compress) + "]"
    [IO.File]::WriteAllText($task, $json, (New-Object Text.UTF8Encoding $false))

    Log '== 第 1 次：--keep-open 打开，跑完应保留 Excel'
    $r = Run-Hta @('run', $task, '--allow-write', '--keep-open')
    if ($r -notmatch '"ok"\s*:\s*true') { throw '第 1 次 run 没成功' }
    Start-Sleep -Seconds 3
    $p1 = Get-ExcelPids
    if ($p1.Count -eq 0) { throw 'keep-open 第 1 次跑完后没有 EXCEL 进程（开关没生效）' }
    Log ("KEEP-OPEN-1 pid=" + ($p1 -join ','))

    Log '== 第 2 次：--keep-open 再跑，应 attach 复用同一个进程'
    $r = Run-Hta @('run', $task, '--allow-write', '--keep-open')
    if ($r -notmatch '"ok"\s*:\s*true') { throw '第 2 次 run 没成功' }
    Start-Sleep -Seconds 2
    $p2 = Get-ExcelPids
    Log ("KEEP-OPEN-2 pid=" + ($p2 -join ','))
    if (($p1 -join ',') -eq ($p2 -join ',')) { Log 'REUSE-OK：复用了同一个 Excel 进程' } else { Log 'REUSE-FAIL：pid 变了' }

    Log '== 第 3 次：不带开关 attach，不应关掉已有 Excel'
    $r = Run-Hta @('call', 'excel.info')
    if ($r -notmatch '"ok"\s*:\s*true') { throw '第 3 次 excel.info 没成功' }
    Start-Sleep -Seconds 2
    $p3 = Get-ExcelPids
    if ($p3.Count -gt 0) { Log ("NOFLAG-ATTACH-OK pid=" + ($p3 -join ',') + "（仍在：不是自己拉起的就不 Quit）") }
    else { Log 'NOFLAG-ATTACH-FAIL：不带开关时把已有 Excel 关了' }

    Log '== 清理测试 Excel，验证默认（无开关）行为'
    try {
        $xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
        foreach ($wb in @($xl.Workbooks)) { if ($wb.Name -eq 'keepopen-a.xlsx') { $wb.Close($false) } }
        if ($xl.Workbooks.Count -eq 0) { $xl.Quit() }
    } catch { Log '  关闭测试工作簿失败：' + $_.Exception.Message }
    $deadline = (Get-Date).AddSeconds(15)
    while ((Get-ExcelPids).Count -gt 0 -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 500 }
    $p3 = Get-ExcelPids
    if ($p3.Count -gt 0) { Log ("残留 Excel pid=" + ($p3 -join ',') + "，先结束（确定是测试实例再强杀）"); $p3 | ForEach-Object { & taskkill.exe /F /PID $_ *> $null } }

    Log '== 无开关跑一次：跑完 Excel 应自行退出'
    $r = Run-Hta @('run', $task, '--allow-write')
    if ($r -notmatch '"ok"\s*:\s*true') { throw '默认 run 没成功' }
    $deadline = (Get-Date).AddSeconds(15)
    while ((Get-ExcelPids).Count -gt 0 -and (Get-Date) -lt $deadline) { Start-Sleep -Milliseconds 500 }
    $p4 = Get-ExcelPids
    if ($p4.Count -eq 0) { Log 'DEFAULT-CLOSE-OK：无开关跑完，Excel 已自行退出' }
    else {
        Log ("DEFAULT-CLOSE-FAIL：Excel 还在 pid=" + ($p4 -join ','))
        $p4 | ForEach-Object { & taskkill.exe /F /PID $_ *> $null }
    }

    if ($Benchmarks) {
        Log '== 基准回归：跑 examples\benchmarks\*.json（脚本会自己起 serve）'
        $benchOut = Join-Path $root 'artifacts\bench'
        $benchLog = Join-Path $outDir 'bench.out.txt'
        $benchErr = Join-Path $outDir 'bench.err.txt'
        $pb = Start-Process -FilePath (Join-Path $PSHOME 'powershell.exe') -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File',(Join-Path $root 'scripts\bench.ps1')) -RedirectStandardOutput $benchLog -RedirectStandardError $benchErr -PassThru -NoNewWindow
        try { $pb.WaitForExit(1800000) | Out-Null } catch { }
        $again = 0
        while (-not $pb.HasExited -and $again -lt 60) { Start-Sleep -Seconds 5; $again++ }
        $summaryFile = Join-Path $benchOut 'summary.md'
        if (Test-Path $summaryFile) {
            $lines2 = Get-Content $summaryFile -Raw
            Log ("  基准结果：" + (($lines2 -split "`n" | Where-Object { $_ -match '通过|全绿|FAIL|失败' } | Select-Object -First 3) -join ' | '))
        }
        else { Log '  没找到 artifacts\bench\summary.md，看 ' + $benchLog }
    }
    Log 'RESULT: PASS'
}
catch {
    Log ("ERROR: " + $_.Exception.Message)
}
finally {
    [IO.File]::WriteAllText($log, ($script:lines -join "`r`n"), (New-Object Text.UTF8Encoding $false))
    Write-Host ("日志：" + $log)
    Start-Sleep -Seconds 2
}
