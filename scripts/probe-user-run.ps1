# HTA 独立用户隔离探针 —— 第 2 步（普通权限即可）
# 用 hta_probe1 的凭据在**当前交互会话**里起进程，验证四件事：
#   1. 进程确实是 hta_probe1（换的是 SID，不是降完整性）
#   2. 它读不到 mk 的桌面/文档
#   3. 它能起来 Excel，且窗口出现在当前桌面上（UIA 能不能看见的前提）
#   4. 它写的文件 mk 能读到（后面管道/回报通道的替身）

$ErrorActionPreference = 'Stop'

$root = 'C:\ProgramData\hta-probe'                                  # 步骤 1 建的（只读，存凭据）
$work = 'C:\ProgramData\hta-probe\out'                                   # hta_probe1 可写、mk 可读
$name = [IO.File]::ReadAllText((Join-Path $root 'user.txt')).Trim()
$prot = [IO.File]::ReadAllBytes((Join-Path $root 'cred.bin'))

Add-Type -AssemblyName System.Security
$plain = [Text.Encoding]::UTF8.GetString(
    [System.Security.Cryptography.ProtectedData]::Unprotect($prot, $null, 'LocalMachine'))

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public static class HtaProbe
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct STARTUPINFO
    {
        public int cb;
        public string lpReserved;
        public string lpDesktop;
        public string lpTitle;
        public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
        public short wShowWindow, cbReserved2;
        public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct PROCESS_INFORMATION
    {
        public IntPtr hProcess, hThread;
        public int dwProcessId, dwThreadId;
    }

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool CreateProcessWithLogonW(
        string user, string domain, string password, int logonFlags,
        string applicationName, string commandLine, int creationFlags,
        IntPtr environment, string currentDirectory,
        ref STARTUPINFO startupInfo, out PROCESS_INFORMATION info);

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool CloseHandle(IntPtr h);

    public const int LOGON_WITH_PROFILE = 0x1;
    public const int CREATE_UNICODE_ENVIRONMENT = 0x00000400;

    public static int Run(string user, string password, string exe, string args, out string error)
    {
        error = null;
        var si = new STARTUPINFO();
        si.cb = Marshal.SizeOf(si);
        si.lpDesktop = "winsta0\\default";
        var cmd = "\"" + exe + "\" " + args;
        PROCESS_INFORMATION pi;
        bool ok = CreateProcessWithLogonW(user, null, password, LOGON_WITH_PROFILE,
            exe, cmd, CREATE_UNICODE_ENVIRONMENT, IntPtr.Zero, null, ref si, out pi);
        if (!ok)
        {
            error = new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error()).Message;
            return 0;
        }
        CloseHandle(pi.hThread);
        CloseHandle(pi.hProcess);
        return pi.dwProcessId;
    }

    delegate bool EnumProc(IntPtr hwnd, IntPtr lParam);

    [DllImport("user32.dll")]
    static extern bool EnumWindows(EnumProc cb, IntPtr lParam);

    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern int GetWindowTextW(IntPtr hwnd, StringBuilder text, int max);

    [DllImport("user32.dll")]
    static extern bool IsWindowVisible(IntPtr hwnd);

    public static List<string> Windows(int pid)
    {
        var found = new List<string>();
        EnumWindows((h, l) =>
        {
            uint p; GetWindowThreadProcessId(h, out p);
            if (p == (uint)pid && IsWindowVisible(h))
            {
                var sb = new StringBuilder(512);
                GetWindowTextW(h, sb, sb.Capacity);
                if (sb.Length > 0) found.Add(sb.ToString());
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }
}
'@

# --- 工作目录由 step1（管理员）建好并已授予 hta_probe1 写权限 ---
if (-not (Test-Path $work)) { throw "缺工作目录 $work：先以管理员跑 scripts\probe-user-elevated.ps1" }

$lines = New-Object System.Collections.Generic.List[string]

# --- 1) 以 hta_probe1 跑一批命令 ---
$bat = Join-Path $work 'probe.cmd'
@"
whoami > "$work\who.txt" 2>&1
echo USERPROFILE=%USERPROFILE% > "$work\profile.txt" 2>&1
dir "%USERPROFILE%\Desktop" > "$work\desk.txt" 2>&1
dir "%USERPROFILE%\Documents" > "$work\docs.txt" 2>&1
echo done > "$work\batch-done.txt"
"@ | Out-File -FilePath $bat -Encoding ASCII

Remove-Item (Join-Path $work 'batch-done.txt') -ErrorAction SilentlyContinue
$err = $null
$pid1 = [HtaProbe]::Run($name, $plain, "$env:SystemRoot\System32\cmd.exe", "/c `"$bat`"", [ref]$err)
$lines += "batch pid=$pid1 error=$err"

for ($i = 0; $i -lt 50 -and -not (Test-Path (Join-Path $work 'batch-done.txt')); $i++) { Start-Sleep -Milliseconds 200 }
$lines += "--- whoami（应为 $name）："
$lines += ((Get-Content (Join-Path $work 'who.txt') -ErrorAction SilentlyContinue) -join "`n")
$lines += "--- profile："
$lines += ((Get-Content (Join-Path $work 'profile.txt') -ErrorAction SilentlyContinue) -join "`n")
$lines += "--- 读 mk 的桌面（应拒绝）："
$lines += ((Get-Content (Join-Path $work 'desk.txt') -ErrorAction SilentlyContinue | Select-Object -First 3) -join "`n")

# --- 2) 以 hta_probe1 起 Excel ---
$excel = @(
    'C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE',
    'C:\Program Files (x86)\Microsoft Office\root\Office16\EXCEL.EXE'
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if ($excel) {
    $err2 = $null
    $pid2 = [HtaProbe]::Run($name, $plain, $excel, '', [ref]$err2)
    $lines += "excel pid=$pid2 error=$err2"
    $w = @()
    for ($i = 0; $i -lt 30; $i++) {
        Start-Sleep -Milliseconds 1000
        $w = [HtaProbe]::Windows($pid2)
        if ($w.Count -gt 0) { $lines += "excel 窗口（第 $($i + 1) s）：" + ($w -join ' | '); break }
        $p = Get-Process -Id $pid2 -ErrorAction SilentlyContinue
        if (-not $p) { $lines += "excel 进程已退出（第 $($i + 1) s）"; break }
    }
    if ($w.Count -eq 0) { $lines += "excel 30 s 内没有可见窗口" }
    $proc = Get-Process -Id $pid2 -ErrorAction SilentlyContinue
    if ($proc) {
        $lines += "excel responding=" + $proc.Responding + " sessionId=" + $proc.SessionId
        Stop-Process -Id $pid2 -Force -ErrorAction SilentlyContinue
    }
} else {
    $lines += "没找到 EXCEL.EXE"
}

$out = Join-Path $work 'step2.txt'
$lines | Out-File -FilePath $out -Encoding UTF8
$lines | ForEach-Object { Write-Host $_ }