param(
    [Parameter(Mandatory = $true)][string]$Case,
    [switch]$KeepOpen
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$jsx = Join-Path $root ("examples\ps-cases\jsx\{0}.jsx" -f $Case)
if (-not (Test-Path $jsx)) { throw "找不到案例脚本：$jsx" }

$outDir = Join-Path $root 'artifacts\ps-cases'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
$psd = Join-Path $outDir ("{0}.psd" -f $Case)
$png = Join-Path $outDir ("{0}.png" -f $Case)
if (Test-Path $psd) { Remove-Item $psd -Force }
if (Test-Path $png) { Remove-Item $png -Force }

# __OUT__ 由脚本注入绝对路径；JS 字符串里反斜杠要转义
$jsEscaped = $psd.Replace('\', '\\')
$body = [IO.File]::ReadAllText($jsx, [Text.Encoding]::UTF8)
$body = $body.Replace('__OUT__', $jsEscaped)
$tmpDir = Join-Path $root 'artifacts\tmp'
New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null
$tmpJsx = Join-Path $tmpDir ("ps-{0}.jsx" -f $Case)
[IO.File]::WriteAllText($tmpJsx, $body, (New-Object Text.UTF8Encoding($false)))

$steps = @(
    @{ op = 'ps.eval'; args = @{ file = $tmpJsx; max = 4000 } },
    @{ op = 'ps.export'; args = @{ out = $png; format = 'png' } },
    @{ op = 'ps.close'; args = @{ save = $false } }
)
$task = Join-Path $tmpDir ("ps-{0}.task.json" -f $Case)
[IO.File]::WriteAllText($task, '[' + (($steps | ForEach-Object { ConvertTo-Json -InputObject $_ -Compress }) -join ',') + ']', (New-Object Text.UTF8Encoding($false)))

$hta = Join-Path $env:LOCALAPPDATA 'hta\bin\hta.exe'
if (-not (Test-Path $hta)) { $hta = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows\hta.exe' }
$env:HTA_HOME = Join-Path $env:LOCALAPPDATA 'hta'
if (-not $env:HTA_APPS) { $env:HTA_APPS = Join-Path $root 'src\Hta.Cli\bin\Debug\net10.0-windows\apps' }

$args = @('run', $task, '--json', '--allow-write', '--allow-destructive')
if ($KeepOpen) { $args += '--keep-open' }
$o = Join-Path $tmpDir ("ps-{0}.out.json" -f $Case)
$e = Join-Path $tmpDir ("ps-{0}.err.txt" -f $Case)
$p = Start-Process -FilePath $hta -ArgumentList $args -RedirectStandardOutput $o -RedirectStandardError $e -PassThru -NoNewWindow
$p.WaitForExit(600000) | Out-Null
$text = ''
for ($w = 0; $w -lt 20; $w++) {
    try { $text = [IO.File]::ReadAllText($o, [Text.Encoding]::UTF8) } catch { }
    if ($text.Trim()) { break }
    Start-Sleep -Milliseconds 250
}
if (-not $text.Trim()) {
    $err = ''
    try { $err = [IO.File]::ReadAllText($e, [Text.Encoding]::UTF8) } catch { }
    throw ("hta 没有输出。exit=" + $p.ExitCode + "`n" + $err)
}
$j = $text | ConvertFrom-Json
Write-Host ("ok=" + $j.ok + " ms=" + $j.cost.ms + " failed=" + $j.cost.failed)
foreach ($r in $j.results) { Write-Host ("  [" + $r.i + "] " + $r.op + " " + $r.status + " " + $r.ms + "ms " + $r.error) }
if (-not $j.ok) { throw "案例 $Case 失败，见 $o" }
"PSD: $psd (" + (Get-Item $psd).Length + " B)"
"PNG: $png (" + (Get-Item $png).Length + " B)"