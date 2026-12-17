# HTA 独立用户隔离探针 —— 第 1 步（必须以管理员身份运行，只跑一次）
# 作用：建一个普通本地账户 hta_probe1、给它一个私有 home 目录，并把密码以「机器级 DPAPI」存下来。
# 探针完成后执行 scripts\probe-user-cleanup.ps1 清理。

$ErrorActionPreference = 'Stop'
$logFile = Join-Path $env:TEMP 'hta-probe-step1.log'
$root = 'C:\ProgramData\hta-probe'
$name = 'hta_probe1'

function Log([string]$m) {
    $line = "[{0:HH:mm:ss}] {1}" -f (Get-Date), $m
    Write-Host $line
    Add-Content -Path $logFile -Value $line -Encoding UTF8
}

Set-Content -Path $logFile -Value "=== step1 $(Get-Date -Format s) ===" -Encoding UTF8

try {
    Log "users before: $((Get-LocalUser | Select-Object -ExpandProperty Name) -join ',')"

    if (Get-LocalUser -Name $name -ErrorAction SilentlyContinue) {
        Log "removing existing $name"
        Remove-LocalUser -Name $name
    }

    $chars = (48..57) + (65..90) + (97..122)
    $plain = -join ($chars | Get-Random -Count 24 | ForEach-Object { [char]$_ })

    $secure = ConvertTo-SecureString $plain -AsPlainText -Force
    New-LocalUser -Name $name -Password $secure -PasswordNeverExpires -AccountNeverExpires `
        -Description 'HTA isolation probe account' | Out-Null
    Log "created user"

    Add-LocalGroupMember -Group 'Users' -Member $name
    Log "added to Users"

    New-Item -ItemType Directory -Force -Path $root | Out-Null
    $homeDir = Join-Path $root 'home'
    New-Item -ItemType Directory -Force -Path $homeDir | Out-Null
    Log "home created: $homeDir"

    $acl = New-Object System.Security.AccessControl.DirectorySecurity
    $acl.SetAccessRuleProtection($true, $false)
    foreach ($who in @($name, 'SYSTEM', 'Administrators')) {
        $acl.AddAccessRule([System.Security.AccessControl.FileSystemAccessRule]::new(
            $who, 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow'))
    }
    Set-Acl -Path $homeDir -AclObject $acl
    Log "home acl set"

    $acl2 = Get-Acl $root
    $acl2.AddAccessRule([System.Security.AccessControl.FileSystemAccessRule]::new(
        $name, 'Modify', 'ContainerInherit,ObjectInherit', 'None', 'Allow'))
    Set-Acl -Path $root -AclObject $acl2
    Log "root acl set"

    Add-Type -AssemblyName System.Security
    $prot = [System.Security.Cryptography.ProtectedData]::Protect(
        [Text.Encoding]::UTF8.GetBytes($plain), $null, 'LocalMachine')
    [IO.File]::WriteAllBytes((Join-Path $root 'cred.bin'), $prot)
    [IO.File]::WriteAllText((Join-Path $root 'user.txt'), $name, [Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllText((Join-Path $root 'pwd.txt'), $plain, [Text.UTF8Encoding]::new($false))
    Log 'plaintext password file written (probe only)'
    Log "credential stored"

    $outDir = Join-Path $root 'out'
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null
    Log "out dir ready: $outDir"
    New-Item -ItemType Directory -Force -Path $outDir | Out-Null

    $tmp = Join-Path $root 'rights.inf'
    @"
[Unicode]
Unicode=yes
[Version]
signature="`$CHICAGO`$"
Revision=1
[Privilege Rights]
SeBatchLogonRight = $name
"@ | Out-File -FilePath $tmp -Encoding Unicode
    & secedit /configure /db (Join-Path $root 'secedit.sdb') /cfg $tmp /areas USER_RIGHTS | Out-Null
    Log "batch logon right granted"

    "OK user=$name home=$homeDir" | Out-File (Join-Path $root 'step1.txt') -Encoding UTF8
    Log "DONE"
}
catch {
    Log ("FAILED: " + $_.Exception.GetType().Name + ": " + $_.Exception.Message)
    Log ("at: " + $_.InvocationInfo.PositionMessage)
}
finally {
    try { Stop-Transcript | Out-Null } catch { }
}