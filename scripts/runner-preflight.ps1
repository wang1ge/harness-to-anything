# 工位预检：跑基准/长任务之前，先确认这台机器真的能跑。
#
# 为什么要有它：2026-12-13 凌晨有一轮 34 条基准挂了 6 条，查了半天是「用户锁屏了」——
# 前台被 LockApp 接管，OpenClipboard 一律拒绝、UIA 也切不了前台。这类环境问题应该
# 在跑之前用一句话说清楚，而不是让 6 条任务各报一个看不懂的错。
#
# 用法：
#   powershell -NoProfile -ExecutionPolicy Bypass -File scripts\runner-preflight.ps1
#   powershell ... -File scripts\runner-preflight.ps1 -Deep     # 额外真连一次 Office COM（慢 ~3 秒）
#
# 退出码：0 = 可以跑；2 = 环境不满足（锁屏 / Low 完整性 / 执行器不在）；
#         3 = -Deep 时 COM 探测失败。
param(
    [switch]$Deep
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$fail = 0
$warn = 0

function Say([string]$text, [string]$color = 'Gray') {
    Write-Host $text -ForegroundColor $color
}

# ---------- 1. 完整性级别 ----------
# 执行器必须是 Medium：Low 下 hta 会拒绝跑（「当前进程是低完整性」），
# 剪贴板/前台激活也会被系统拦住。
$integrity = '未知'
$integrityOk = $false
try {
    $groups = whoami /groups 2>$null | Out-String
    if ($groups -match 'S-1-16-16384') { $integrity = 'System'; $integrityOk = $true }
    elseif ($groups -match 'S-1-16-12288') { $integrity = 'High'; $integrityOk = $true }
    elseif ($groups -match 'S-1-16-8192') { $integrity = 'Medium'; $integrityOk = $true }
    elseif ($groups -match 'S-1-16-4096') { $integrity = 'Low'; $integrityOk = $false }
} catch { $integrity = '未知' }

if ($integrityOk) {
    Say ("[ok]   完整性：{0}" -f $integrity) 'Green'
} else {
    Say ("[fail] 完整性：{0} —— 请在普通 PowerShell 里按 docs/runner.md 用" -f $integrity) 'Red'
    Say '       icacls ... /setintegritylevel Medium 起执行器，Low 下别指望能跑基准。' 'Red'
    $fail++
}

# ---------- 2. 执行器心跳 ----------
# 执行器单线程：它在跑任务时不更新心跳，所以心跳停更但进程在，也算活着。
$beat = Join-Path $root 'artifacts\queue\runner.heartbeat'
$runnerAlive = $false
if (-not (Test-Path $beat)) {
    Say '[fail] 执行器：没有心跳文件，按 docs/runner.md 起 HtaRunnerFx.exe' 'Red'
    $fail++
} else {
    $age = ((Get-Date) - (Get-Item $beat).LastWriteTime).TotalSeconds
    if ($age -le 10) {
        $runnerAlive = $true
        Say ("[ok]   执行器：心跳 {0:N1} 秒前" -f $age) 'Green'
    } else {
        $proc = Get-Process -Name HtaRunnerFx -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($proc) {
            $runnerAlive = $true
            Say ("[ok]   执行器：心跳停更 {0:N1} 秒，但 HtaRunnerFx(pid {1}) 在跑（正被当前任务占用）" -f $age, $proc.Id) 'Green'
        } else {
            Say ("[fail] 执行器：心跳已经 {0:N1} 秒没更新，也找不到 HtaRunnerFx" -f $age) 'Red'
            $fail++
        }
    }
}

# ---------- 3. 锁屏 / 登录桌面 ----------
# 锁屏后默认桌面切到 Winlogon：前台是 LockApp，剪贴板拒绝访问、SetForegroundWindow 失效。
Add-Type -Namespace HtaPreflight -Name Win -MemberDefinition @'
[DllImport("user32.dll")] public static extern System.IntPtr GetForegroundWindow();
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);
'@ -ErrorAction SilentlyContinue
$fgName = '(未知)'
$fgPid = 0
try {
    $h = [HtaPreflight.Win]::GetForegroundWindow()
    if ($h -ne [System.IntPtr]::Zero) {
        [void][HtaPreflight.Win]::GetWindowThreadProcessId($h, [ref]$fgPid)
        $fgName = (Get-Process -Id $fgPid -ErrorAction SilentlyContinue).ProcessName
        if (-not $fgName) { $fgName = '(pid ' + $fgPid + ')' }
    }
} catch { }

if ($fgName -match '^(LockApp|LogonUI|Winlogon)$') {
    Say ("[fail] 锁屏：前台是 {0} —— 解锁后再跑；锁屏时剪贴板一定报 Win32 错误 5、UIA 切不了前台" -f $fgName) 'Red'
    $fail++
} else {
    Say ("[ok]   前台：{0}（没锁屏；跑 UIA 任务时别让它抢焦点也别远程断开）" -f $fgName) 'Green'
}

# ---------- 4. Office / Photoshop 驻留情况（只提示，不算失败） ----------
$office = @()
foreach ($n in 'EXCEL', 'WINWORD', 'POWERPNT') {
    $p = Get-Process -Name $n -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($p) { $office += ("{0}(pid {1})" -f $n, $p.Id) }
}
if ($office.Count -gt 0) {
    Say ("[info] Office 在跑：{0}" -f ($office -join '、')) 'DarkGray'
} else {
    Say '[info] Office 都没起（首次任务会冷启动，基准会慢几秒）' 'DarkGray'
}
$ps7 = Get-Process -Name Photoshop -ErrorAction SilentlyContinue | Select-Object -First 1
if ($ps7) {
    Say ("[info] Photoshop 在跑：pid {0}" -f $ps7.Id) 'DarkGray'
} else {
    Say '[info] Photoshop 没起（ps.* 任务会冷启动，约 5–10 秒）' 'DarkGray'
}

# ---------- 5. 磁盘余量 ----------
# 受限会话里 Get-PSDrive 的 .Free 会回 0（不是真没空间），所以优先用 DriveInfo；
# 读不到就明说跳过，别报「0.0 GB 可用」——那会被当成盘满了。
$freeGB = $null
try { $freeGB = [IO.DriveInfo]::new($root.Substring(0, 1) + ':').AvailableFreeSpace / 1GB } catch { $freeGB = $null }
if ($null -eq $freeGB -or $freeGB -le 0) {
    Say '[info] 磁盘：读不到余量（受限会话或卷不可用），跳过这项检查' 'DarkGray'
} elseif ($freeGB -lt 1) {
    Say ("[warn] 磁盘：{0:N1} GB 可用，基准产物可能写不下" -f $freeGB) 'Yellow'
    $warn++
} else {
    Say ("[ok]   磁盘：{0:N1} GB 可用" -f $freeGB) 'Green'
}

# ---------- 6. -Deep：真连一次 Office COM ----------
if ($Deep -and $fail -eq 0) {
    foreach ($pair in @(@('Word.Application', 'Word'), @('Excel.Application', 'Excel'), @('PowerPoint.Application', 'PowerPoint'))) {
        try {
            $com = New-Object -ComObject $pair[0]
            $null = $com.Version
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($com)
            Say ("[ok]   COM {0}：可用" -f $pair[1]) 'Green'
        } catch {
            Say ("[fail] COM {0}：{1}" -f $pair[1], $_.Exception.Message) 'Red'
            $fail++
        }
    }
}

Say ''
if ($fail -gt 0) {
    Say ("工位预检：不通过（{0} 项失败）。按上面的提示处理后再跑。" -f $fail) 'Red'
    exit 2
}
Say ("工位预检：通过（{0} 项提示）。" -f $warn) 'Green'
exit 0
