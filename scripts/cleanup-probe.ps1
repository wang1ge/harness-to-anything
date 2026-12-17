# 清理独立用户隔离探针留下的账户与数据（需要管理员权限运行一次）
# 用法：右键“以管理员身份运行”，或由自动化以 Start-Process -Verb RunAs 拉起。
$ErrorActionPreference = 'Continue'
$log = Join-Path $PSScriptRoot '..\.tools\probe-cleanup.log'
function Say([string]$m) { $line = "{0} {1}" -f (Get-Date -Format 'HH:mm:ss'), $m; Write-Host $line; Add-Content -LiteralPath $log -Value $line -Encoding UTF8 }

Say "开始清理（当前用户 $env:USERNAME，管理员=$([bool](([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)))）"

foreach ($u in @('hta_probe1', 'hta_probe2')) {
    $exists = $null -ne (Get-LocalUser -Name $u -ErrorAction SilentlyContinue)
    if (-not $exists) { Say "账户 $u 不存在，跳过"; continue }
    try {
        Remove-LocalUser -Name $u -ErrorAction Stop
        Say "账户 $u 已删除"
    } catch {
        Say "账户 $u 删除失败：$($_.Exception.Message)"
    }
}

$dir = 'C:\ProgramData\hta-probe'
if (Test-Path -LiteralPath $dir) {
    try {
        Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction Stop
        Say "目录 $dir 已删除"
    } catch {
        Say "目录 $dir 删除失败：$($_.Exception.Message)"
    }
} else {
    Say "目录 $dir 不存在，跳过"
}

# profile 目录（若残留）
foreach ($p in @("$env:SystemDrive\Users\hta_probe1", "$env:SystemDrive\Users\hta_probe2")) {
    if (Test-Path -LiteralPath $p) {
        try { Remove-Item -LiteralPath $p -Recurse -Force -ErrorAction Stop; Say "profile $p 已删除" }
        catch { Say "profile $p 删除失败：$($_.Exception.Message)" }
    }
}

$left = @(Get-LocalUser -Name 'hta_probe*' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Name)
Say ("剩余探针账户：" + ($(if ($left.Count) { $left -join ', ' } else { '无' })))
Say ("数据目录存在：" + (Test-Path -LiteralPath $dir))
Say "清理结束"