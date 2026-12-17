# Photoshop 包（ps）的真机端到端冒烟：新建 → 存 PSD → 关 → 重开 → 读图层 → 导出 PNG → 关。
# 必须在 Medium 及以上完整性里跑（Low 连不上 Adobe 的 COM）。用法：
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\test-ps.ps1
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$logFile = Join-Path $root '.tools\ps-test.log'
$outDir = Join-Path $root '.tools\ps-run'
$work = Join-Path $root 'artifacts\ps-test'
New-Item -ItemType Directory -Force -Path $outDir, $work | Out-Null
$lines = @()
function Log($m) { $script:lines += ([string]$m); Write-Host $m }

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

function Run-Hta([string[]]$argv) {
    $o = Join-Path $outDir ('out-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.json')
    $e = Join-Path $outDir ('err-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.txt')
    $p = Start-Process -FilePath $htaExe -ArgumentList $argv -RedirectStandardOutput $o -RedirectStandardError $e -PassThru -NoNewWindow
    try { $p.WaitForExit(240000) | Out-Null } catch { }
    $text = ''
    for ($i = 0; $i -lt 30; $i++) {
        try { $text = [IO.File]::ReadAllText($o, [Text.Encoding]::UTF8); if ($text.Trim()) { break } } catch { }
        Start-Sleep -Milliseconds 200
    }
    Log ("  $ " + ($argv -join ' '))
    if ($text.Trim()) { Log ("    -> " + ($text.Trim() -split "`n" | Select-Object -First 1)) }
    else {
        $err = ([IO.File]::ReadAllText($e, [Text.Encoding]::UTF8) -split "`n" | Select-Object -First 3) -join ' | '
        Log ("    -> (无输出) stderr: " + $err)
    }
    return $text
}

try {
    $htaExe = Resolve-HtaExe $root
    $env:HTA_APPS = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows\apps'
    $env:HTA_HOME = Join-Path $env:LOCALAPPDATA 'hta'
    $psd = Join-Path $work 'a.psd'
    $png = Join-Path $work 'hello.png'
    Remove-Item $psd, $png -Force -ErrorAction SilentlyContinue
    $wanted = @(Get-Process Photoshop -ErrorAction SilentlyContinue).Count -gt 0
    Log ("PS 是否已在运行：" + $wanted)

    $jsx = '(function(){ var d = app.activeDocument; var t = d.artLayers.add(); t.kind = LayerKind.TEXT;' +
        ' t.textItem.contents = "HTA probe"; var f = new File("' + ($psd -replace '\\', '/') + '");' +
        ' d.saveAs(f, new PhotoshopSaveOptions(), true, Extension.LOWERCASE); return d.name; })()'

    $steps = @(
        @{ op = 'ps.new'; args = @{ width = 400; height = 300; resolution = 72; name = 'HTA-PS-Test' } },
        @{ op = 'ps.eval'; args = @{ script = $jsx } },
        @{ op = 'ps.close'; args = @{ save = $false } },
        @{ op = 'ps.open'; args = @{ path = $psd } },
        @{ op = 'ps.info'; args = @{} },
        @{ op = 'ps.layers'; args = @{ depth = 3 } },
        @{ op = 'ps.export'; args = @{ out = $png } },
        @{ op = 'ps.close'; args = @{ save = $false } },
        @{ op = 'ps.info'; args = @{} }
    )
    $json = '[' + (($steps | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress }) -join ',') + ']'
    $task = Join-Path $root '.tools\ps-task.json'
    [IO.File]::WriteAllText($task, $json, (New-Object Text.UTF8Encoding $false))

    Log '== 跑完整链路（ps.new → eval 存 PSD → close → open → info → layers → export → close → info）'
    $r = Run-Hta @('run', $task, '--allow-write', '--allow-destructive')
    if ($r -notmatch '"ok"\s*:\s*true') { throw 'run 没成功（看 .tools\ps-run 里的 stderr）' }
    if (-not (Test-Path $psd)) { throw "eval 没写出 PSD：$psd" }
    $psdLen = (Get-Item $psd).Length
    if ($psdLen -le 0) { throw 'PSD 是空文件' }
    Log ("PSD-OK " + $psdLen + " bytes")
    if (-not (Test-Path $png)) { throw "export 没写出 PNG：$png" }
    $pngLen = (Get-Item $png).Length
    if ($pngLen -le 0) { throw 'PNG 是空文件' }
    Log ("PNG-OK " + $pngLen + " bytes")
    if ($r -notmatch '"layers"') { throw 'layers 结果里没有 layers 字段' }
    if ($r -notmatch '"count"\s*:\s*[1-9]') { throw 'PSD 里应该有图层，但 layers count 为 0' }

    Log 'PASS'
    $script:result = 'PASS'
}
catch {
    Log ('ERROR: ' + $_.Exception.Message)
    $script:result = 'FAIL'
}
finally {
    try { [IO.File]::WriteAllLines($logFile, $lines, (New-Object Text.UTF8Encoding $false)) } catch { }
    Log ("RESULT: " + $script:result + "（细节见 $logFile）")
}