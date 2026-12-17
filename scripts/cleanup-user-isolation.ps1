# Remove everything the user-isolation probe installed on this machine.
# Run elevated. ASCII only on purpose: Windows PowerShell 5.1 reads non-BOM files as GBK.
$ErrorActionPreference = 'Continue'
$log = Join-Path $PSScriptRoot '..\.tools\cleanup-iso.log'
function Say([string]$m) {
    $line = "[{0}] {1}" -f (Get-Date -Format 'HH:mm:ss'), $m
    Write-Host $line
    Add-Content -Path $log -Value $line -Encoding utf8
}

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole(
    [Security.Principal.WindowsBuiltInRole]::Administrator)
Say ("cleanup start. user={0} admin={1}" -f $env:USERNAME, $isAdmin)
if (-not $isAdmin) { Say 'ERROR: not elevated, nothing done.'; exit 1 }

# 1) scheduled tasks
Get-ScheduledTask -TaskName 'HTAWorker-*' -ErrorAction SilentlyContinue | ForEach-Object {
    Say ("stop task " + $_.TaskName)
    Stop-ScheduledTask -TaskName $_.TaskName -ErrorAction SilentlyContinue
    Say ("delete task " + $_.TaskName)
    Unregister-ScheduledTask -TaskName $_.TaskName -Confirm:$false -ErrorAction SilentlyContinue
}

# 2) local accounts
Get-LocalUser -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'hta_*' } | ForEach-Object {
    Say ("remove account " + $_.Name)
    Remove-LocalUser -Name $_.Name -ErrorAction SilentlyContinue
}

# 3) program data (records, queue, evidence, deployed copies)
if (Test-Path 'C:\ProgramData\hta') {
    Say 'remove C:\ProgramData\hta'
    Remove-Item 'C:\ProgramData\hta' -Recurse -Force -ErrorAction SilentlyContinue
}

# 4) leftover user profiles created by LoadUserProfile
Get-ChildItem 'C:\Users' -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'hta_*' } | ForEach-Object {
    Say ("remove profile " + $_.FullName)
    & takeown /f $_.FullName /r /d Y 2>&1 | Out-Null
    & icacls $_.FullName /grant "$($env:USERNAME):(OI)(CI)F" /t /c 2>&1 | Out-Null
    Remove-Item $_.FullName -Recurse -Force -ErrorAction SilentlyContinue
    if (Test-Path $_.FullName) { Say ("WARN still present: " + $_.FullName) }
}

$tasks = @(Get-ScheduledTask -TaskName 'HTAWorker-*' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty TaskName)
$users = @(Get-LocalUser -ErrorAction SilentlyContinue | Where-Object { $_.Name -like 'hta_*' } | Select-Object -ExpandProperty Name)
Say ("tasks left: " + $(if ($tasks.Count -eq 0) { 'none' } else { $tasks -join ', ' }))
Say ("accounts left: " + $(if ($users.Count -eq 0) { 'none' } else { $users -join ', ' }))
Say 'cleanup done.'