#Requires -Version 5.1
<#
.SYNOPSIS
  监听 Excel 从"进程出现"到"能接活"的全过程，记录时间线，用来对比
  "PowerShell / 脚本打开" 与 "双击 / 开始菜单打开" 的差异。

.DESCRIPTION
  纯观察，不改 Excel 的任何行为（唯一的 COM 动作是查一次 ROT 并立刻释放引用）。
  记录内容：
    - 进程：创建时间、父进程、命令行、完整性级别、会话
    - 窗口：每个顶层窗口第一次出现的时刻、类名、标题、可见性、尺寸；标题变化
    - 模块：每个 DLL 第一次装载的时刻（定位"卡在哪个阶段"）
    - ROT：Excel.Application 何时登记到运行对象表（= 可以被 COM 附着）
    - 采样：CPU、工作集、线程数、句柄数
    - TCP：启动期间新建的连接（排除网络因素）

.PARAMETER Launch
  让脚本自己打开 Excel，用于做对比实验。可以给 .xlsx 路径（走文件关联）
  或 EXCEL.EXE 路径。不给就等你手动打开。

.PARAMETER TimeoutSec
  最长观察时间，默认 300 秒。

.PARAMETER SelfTest
  只检查环境（P/Invoke、完整性查询、写文件），不启动 Excel。

.EXAMPLE
  .\scripts\watch-excel-start.ps1
  然后你去双击 Excel / 双击一个 xlsx。

.EXAMPLE
  .\scripts\watch-excel-start.ps1 -Launch .\artifacts\demo.xlsx
  脚本自己打开，用来和手动打开对比。
#>
[CmdletBinding()]
param(
    [int]$TimeoutSec = 300,
    [int]$WaitSec = 60,
    [int]$PollMs = 100,
    [int]$ModuleMs = 500,
    [int]$TcpMs = 2000,
    [int]$SettleSec = 8,
    [string]$Launch = '',
    [string]$Tmp = '',
    [string]$OutDir = '',
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'

# 控制台按 UTF-8 输出，避免中文乱码（PS 5.1 默认是 936）
try { chcp 65001 | Out-Null } catch { }
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$repo = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutDir)) { $OutDir = Join-Path $repo 'artifacts' }
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class HtaProbe
{
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumWindowsProc cb, IntPtr p);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr h, out RECT r);

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int L, T, R, B; }

    public class Info
    {
        public long Handle;
        public uint Pid;
        public string Class;
        public string Title;
        public bool Visible;
        public int Width;
        public int Height;
    }

    public static List<Info> Windows(uint pid)
    {
        List<Info> list = new List<Info>();
        EnumWindows(delegate(IntPtr h, IntPtr l)
        {
            uint p;
            GetWindowThreadProcessId(h, out p);
            if (p != pid) return true;
            list.Add(MakeInfo(h, p));
            return true;
        }, IntPtr.Zero);
        return list;
    }

    static Info MakeInfo(IntPtr h, uint pid)
    {
        StringBuilder cls = new StringBuilder(256);
        GetClassName(h, cls, 256);
        StringBuilder txt = new StringBuilder(512);
        GetWindowText(h, txt, 512);
        RECT r;
        GetWindowRect(h, out r);

        Info i = new Info();
        i.Handle = h.ToInt64();
        i.Pid = pid;
        i.Class = cls.ToString();
        i.Title = txt.ToString();
        i.Visible = IsWindowVisible(h);
        i.Width = r.R - r.L;
        i.Height = r.B - r.T;
        return i;
    }

    [DllImport("user32.dll")]
    public static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc cb, IntPtr p);

    // 递归读子控件文字，用来“看清”对话框里到底写了什么
    public static List<Info> Children(long hwnd)
    {
        List<Info> list = new List<Info>();
        CollectChildren(new IntPtr(hwnd), 0, 4, list);
        return list;
    }

    static void CollectChildren(IntPtr h, int depth, int maxDepth, List<Info> list)
    {
        if (depth > maxDepth) return;
        EnumChildWindows(h, delegate(IntPtr c, IntPtr l)
        {
            list.Add(MakeInfo(c, 0));
            CollectChildren(c, depth + 1, maxDepth, list);
            return true;
        }, IntPtr.Zero);
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool OpenProcessToken(IntPtr h, uint access, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool GetTokenInformation(IntPtr token, int cls, IntPtr info, int len, out int ret);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    static extern bool ConvertSidToStringSid(IntPtr sid, out IntPtr str);
    [DllImport("kernel32.dll")]
    static extern IntPtr LocalFree(IntPtr h);
    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(IntPtr h);

    public static string Integrity(int pid)
    {
        IntPtr h = OpenProcess(0x1000, false, pid);   // PROCESS_QUERY_LIMITED_INFORMATION
        if (h == IntPtr.Zero) return "unknown(open=" + Marshal.GetLastWin32Error() + ")";

        IntPtr tok;
        if (!OpenProcessToken(h, 0x0008, out tok))
        {
            CloseHandle(h);
            return "unknown(token=" + Marshal.GetLastWin32Error() + ")";
        }

        int len = 0;
        GetTokenInformation(tok, 25, IntPtr.Zero, 0, out len);   // TokenIntegrityLevel
        IntPtr buf = Marshal.AllocHGlobal(len);
        string result = "unknown";
        try
        {
            if (GetTokenInformation(tok, 25, buf, len, out len))
            {
                IntPtr sid = Marshal.ReadIntPtr(buf);
                IntPtr str;
                if (ConvertSidToStringSid(sid, out str))
                {
                    string sidText = Marshal.PtrToStringUni(str);
                    LocalFree(str);
                    int idx = sidText.LastIndexOf('-');
                    int rid = int.Parse(sidText.Substring(idx + 1));
                    string name;
                    switch (rid)
                    {
                        case 0x1000: name = "Low"; break;
                        case 0x2000: name = "Medium"; break;
                        case 0x2100: name = "MediumPlus"; break;
                        case 0x3000: name = "High"; break;
                        case 0x4000: name = "System"; break;
                        case 0x5000: name = "Protected"; break;
                        default: name = "Integrity"; break;
                    }
                    result = name + "(0x" + rid.ToString("X") + ")";
                }
            }
        }
        finally
        {
            Marshal.FreeHGlobal(buf);
            CloseHandle(tok);
            CloseHandle(h);
        }
        return result;
    }

    // ---- 父进程 / 命令行：不依赖 WMI，低完整性下也能拿到 ----
    [DllImport("ntdll.dll")]
    static extern int NtQueryInformationProcess(IntPtr h, int cls, IntPtr buf, int len, out int ret);

    [StructLayout(LayoutKind.Sequential)]
    struct PBI { public IntPtr R1, Peb, R2a, R2b, Pid, Ppid; }

    public static int ParentPid(int pid)
    {
        IntPtr h = OpenProcess(0x1000, false, pid);
        if (h == IntPtr.Zero) return 0;
        IntPtr buf = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(PBI)));
        try
        {
            int ret;
            if (NtQueryInformationProcess(h, 0, buf, Marshal.SizeOf(typeof(PBI)), out ret) != 0) return 0;
            PBI p = (PBI)Marshal.PtrToStructure(buf, typeof(PBI));
            return p.Ppid.ToInt32();
        }
        finally
        {
            Marshal.FreeHGlobal(buf);
            CloseHandle(h);
        }
    }

    [StructLayout(LayoutKind.Sequential)]
    struct USTR { public ushort Length; public ushort Max; public IntPtr Buffer; }

    public static string CommandLine(int pid)
    {
        IntPtr h = OpenProcess(0x1000, false, pid);
        if (h == IntPtr.Zero) return "";
        try
        {
            int ret, need;
            NtQueryInformationProcess(h, 60, IntPtr.Zero, 0, out need);   // ProcessCommandLineInformation
            if (need <= 0) return "";
            IntPtr buf = Marshal.AllocHGlobal(need);
            try
            {
                if (NtQueryInformationProcess(h, 60, buf, need, out ret) != 0) return "";
                USTR u = (USTR)Marshal.PtrToStructure(buf, typeof(USTR));
                if (u.Buffer == IntPtr.Zero || u.Length == 0) return "";
                return Marshal.PtrToStringUni(u.Buffer, u.Length / 2);
            }
            finally { Marshal.FreeHGlobal(buf); }
        }
        finally { CloseHandle(h); }
    }
}
'@ -ErrorAction Stop

# ---------- 自检 ----------
if ($SelfTest) {
    $fail = 0
    try {
        $w = [HtaProbe]::Windows([uint32]$PID)
        Write-Host ("PASS 窗口枚举：本进程可见 {0} 个顶层窗口" -f $w.Count)
    } catch { Write-Host ("FAIL 窗口枚举：" + $_.Exception.Message); $fail++ }

    try {
        $lv = [HtaProbe]::Integrity($PID)
        Write-Host ("PASS 完整性级别：{0}" -f $lv)
    } catch { Write-Host ("FAIL 完整性级别：" + $_.Exception.Message); $fail++ }

    try {
        $pp = [HtaProbe]::ParentPid($PID)
        $cl = [HtaProbe]::CommandLine($PID)
        Write-Host ("PASS 父进程/命令行：ppid={0} cmdlen={1}" -f $pp, $cl.Length)
    } catch { Write-Host ("FAIL 父进程/命令行：" + $_.Exception.Message); $fail++ }

    try {
        $tmp = Join-Path $OutDir (".selftest-" + [guid]::NewGuid().ToString('N') + ".tmp")
        [IO.File]::AppendAllText($tmp, "ok`n", (New-Object Text.UTF8Encoding($false)))
        Remove-Item $tmp -Force
        Write-Host ("PASS 写文件：{0}" -f $OutDir)
    } catch { Write-Host ("FAIL 写文件：" + $_.Exception.Message); $fail++ }

    Write-Host ("自检" + $(if ($fail -eq 0) { "全部通过" } else { "有 $fail 项失败" }))
    exit $(if ($fail -eq 0) { 0 } else { 1 })
}

# ---------- 输出 ----------
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$jsonlPath = Join-Path $OutDir ("excel-start-" + $stamp + ".jsonl")
$logPath = Join-Path $OutDir ("excel-start-" + $stamp + ".log")
$jsonl = $jsonlPath
$events = New-Object System.Collections.Generic.List[object]
$console = New-Object System.Collections.Generic.List[string]

function Add-Evt {
    param([double]$T, [string]$Kind, [hashtable]$Data)
    $o = [ordered]@{ t = [math]::Round($T, 1); kind = $Kind }
    foreach ($k in $Data.Keys) { $o[$k] = $Data[$k] }
    $obj = [pscustomobject]$o
    $events.Add($obj)
    [IO.File]::AppendAllText($jsonl, ($obj | ConvertTo-Json -Compress -Depth 4) + "`n",
        (New-Object Text.UTF8Encoding($false)))
}

function Say {
    param([string]$Text)
    $console.Add($Text)
    Write-Host $Text
}

function Fmt([double]$ms) { return ("{0,8:N1}s" -f ($ms / 1000.0)) }

# ---------- 基线 ----------
$existing = @(Get-Process -Name excel -ErrorAction SilentlyContinue)
$baseline = @($existing | ForEach-Object { $_.Id })

Say ("仓库：{0}" -f $repo)
Say ("输出：{0}" -f $jsonlPath)
if ($baseline.Count -gt 0) {
    Say ("⚠ 检测到已有 Excel 进程：{0}。本次只能测『热打开』；测冷启动请先全部关闭再跑。" -f ($baseline -join ','))
}

if (-not [string]::IsNullOrWhiteSpace($Tmp)) {
    $tmpPath = $Tmp
    if (-not [IO.Path]::IsPathRooted($tmpPath)) { $tmpPath = Join-Path $repo $tmpPath }
    if (-not (Test-Path $tmpPath)) { throw "临时目录不存在：$tmpPath" }
    $env:TMP = $tmpPath
    $env:TEMP = $tmpPath
    Say ("临时目录已改为：{0}（模拟 hta.cmd 给子进程的环境）" -f $tmpPath)
}

if (-not [string]::IsNullOrWhiteSpace($Launch)) {
    $launchTarget = $Launch
    if (Test-Path $launchTarget) { $launchTarget = (Resolve-Path $launchTarget).Path }
    Say ("由脚本打开：{0}" -f $launchTarget)
    Start-Process -FilePath $launchTarget
}

# ---------- 等进程 ----------
Say ("等待新的 EXCEL.EXE（最多 {0} 秒）……现在去双击 Excel 或 xlsx。" -f $WaitSec)
$deadline = [DateTime]::Now.AddSeconds($WaitSec)
$target = $null
while ([DateTime]::Now -lt $deadline) {
    $cand = @(Get-Process -Name excel -ErrorAction SilentlyContinue |
              Where-Object { $baseline -notcontains $_.Id })
    if ($cand.Count -gt 0) {
        $target = $cand | Sort-Object StartTime | Select-Object -First 1
        break
    }
    Start-Sleep -Milliseconds 100
}

if (-not $target) {
    Say "没等到新的 EXCEL.EXE。如果你是在已打开的 Excel 里打开文件，本次测不到冷启动。"
    Say "请关掉全部 Excel 再跑一次。"
    exit 2
}

# ---------- 锚定时间 ----------
$created = $target.StartTime
$parentPid = 0
try { $parentPid = [HtaProbe]::ParentPid($target.Id) } catch { }
$parentName = '?'
if ($parentPid -gt 0) {
    try { $parentName = (Get-Process -Id $parentPid -ErrorAction Stop).ProcessName + ".exe" }
    catch { $parentName = "pid$parentPid" }
}
$cmdline = ''
try { $cmdline = [HtaProbe]::CommandLine($target.Id) } catch { }
$integrity = 'unknown'
try { $integrity = [HtaProbe]::Integrity($target.Id) } catch { }

$detectWall = Get-Date
$sessionId = $target.SessionId
$offset = [math]::Max(0, ($detectWall - $created).TotalMilliseconds)
$sw = [Diagnostics.Stopwatch]::StartNew()

function T { return ($offset + $sw.Elapsed.TotalMilliseconds) }

Add-Evt (T) 'process' @{
    pid = $target.Id; parent = $parentName; cmdline = $cmdline;
    integrity = $integrity; session = $sessionId; created = $created.ToString('o')
}
Say ("[{0}] 进程出现 pid={1} 父进程={2} 完整性={3}" -f (Fmt (T)), $target.Id, $parentName, $integrity)
Say ("         命令行：{0}" -f $cmdline)

# ---------- 主循环 ----------
$seenWin = @{}
$winState = @{}
$seenText = @{}
$seenModule = New-Object 'System.Collections.Generic.HashSet[string]'
$seenTcp = New-Object 'System.Collections.Generic.HashSet[string]'
$rotAt = $null
$titleReadyAt = $null
$exitAt = $null
$moduleAccessDenied = $false
$nextModule = 0.0
$nextTcp = 0.0
$nextSample = 0.0
$nextRot = 0.0
$lastModuleAt = $null

try {
    while ($true) {
        $now = T

        # 进程没了
        try { $target.Refresh() } catch { }
        try { $hasExited = $target.HasExited } catch { $hasExited = $true }
        if ($hasExited) {
            $exitAt = $now
            Add-Evt $now 'exit' @{ code = $(try { $target.ExitCode } catch { -1 }) }
            Say ("[{0}] 进程退出" -f (Fmt $now))
            break
        }

        # ---- 窗口 ----
        $wins = @([HtaProbe]::Windows([uint32]$target.Id))
        foreach ($w in $wins) {
            $key = [string]$w.Handle
            $isNew = -not $seenWin.ContainsKey($key)
            $prev = $winState[$key]

            if ($isNew) {
                $seenWin[$key] = $true
                $winState[$key] = [pscustomobject]@{ Title = $w.Title; Visible = $w.Visible }
                Add-Evt $now 'window' @{
                    handle = $w.Handle; class = $w.Class; title = $w.Title;
                    visible = $w.Visible; width = $w.Width; height = $w.Height
                }
                if ($w.Class -eq 'XLMAIN' -or $w.Visible) {
                    Say ("[{0}] 窗口出现 class={1} visible={2} {3}x{4} title=""{5}""" -f
                        (Fmt $now), $w.Class, $w.Visible, $w.Width, $w.Height, $w.Title)
                }
            }
            elseif ($prev -and ($prev.Title -ne $w.Title -or $prev.Visible -ne $w.Visible)) {
                $winState[$key] = [pscustomobject]@{ Title = $w.Title; Visible = $w.Visible }
                Add-Evt $now 'window-change' @{
                    handle = $w.Handle; class = $w.Class; title = $w.Title; visible = $w.Visible
                }
                Say ("[{0}] 窗口变化 class={1} visible={2} title=""{3}""" -f
                    (Fmt $now), $w.Class, $w.Visible, $w.Title)
            }

            if (-not $titleReadyAt -and $w.Class -eq 'XLMAIN' -and
                $w.Title -and $w.Title -notmatch '^(Microsoft )?Excel$') {
                $titleReadyAt = $now
                Add-Evt $now 'title' @{ title = $w.Title }
            }

            # 对话框/可见窗口：把子控件文字读出来，看清它到底卡在哪
            $changed = $isNew -or ($prev -and ($prev.Title -ne $w.Title -or $prev.Visible -ne $w.Visible))
            if ($changed -and ($w.Visible -or $w.Class -eq 'NUIDialog' -or $w.Class -eq '#32770')) {
                try {
                    $kids = @([HtaProbe]::Children($w.Handle))
                    $texts = @($kids | Where-Object { $_.Title -and $_.Title.Trim().Length -gt 0 } |
                               ForEach-Object { $_.Class + ': ' + $_.Title.Trim() })
                    if ($texts.Count -gt 0) {
                        $k = [string]$w.Handle + '|' + ($texts -join '|')
                        if (-not $seenText.ContainsKey($k)) {
                            $seenText[$k] = $true
                            Add-Evt $now 'window-text' @{
                                class = $w.Class; title = $w.Title; visible = $w.Visible; texts = $texts
                            }
                            Say ("[{0}] 窗口文字 class={1} title=""{2}""" -f (Fmt $now), $w.Class, $w.Title)
                            foreach ($t in $texts) { Say ("           " + $t) }
                        }
                    }
                } catch { }
            }
        }

        # ---- 模块 ----
        if ($now -ge $nextModule -and -not $moduleAccessDenied) {
            $nextModule = $now + $ModuleMs
            try {
                $target.Refresh()
                $mods = @($target.Modules | ForEach-Object { $_.ModuleName })
                foreach ($m in $mods) {
                    if ($seenModule.Add($m)) {
                        if ($lastModuleAt -ne $null) {
                            $gap = $now - $lastModuleAt
                            if ($gap -gt 1500) {
                                Say ("[{0}] ……模块装载空档 {1:N1}s" -f (Fmt $now), ($gap / 1000.0))
                            }
                        }
                        Add-Evt $now 'module' @{ name = $m }
                        if ($lastModuleAt -eq $null) {
                            Say ("[{0}] 首个模块 {1}" -f (Fmt $now), $m)
                        }
                        $lastModuleAt = $now
                    }
                }
            }
            catch {
                if (-not $moduleAccessDenied) {
                    $moduleAccessDenied = $true
                    Add-Evt $now 'module-denied' @{ error = $_.Exception.Message }
                    Say ("[{0}] 模块枚举被拒绝（进程可能已提权）：{1}" -f (Fmt $now), $_.Exception.Message)
                }
            }
        }

        # ---- 采样 ----
        if ($now -ge $nextSample) {
            $nextSample = $now + 1000
            try {
                $target.Refresh()
                Add-Evt $now 'sample' @{
                    cpu = [math]::Round($target.TotalProcessorTime.TotalMilliseconds, 0)
                    ws = [math]::Round($target.WorkingSet64 / 1MB, 1)
                    threads = $target.Threads.Count
                    handles = $target.HandleCount
                    responding = $target.Responding
                }
            } catch { }
        }

        # ---- TCP ----
        if ($now -ge $nextTcp) {
            $nextTcp = $now + $TcpMs
            try {
                $conns = @(Get-NetTCPConnection -OwningProcess $target.Id -ErrorAction SilentlyContinue)
                foreach ($c in $conns) {
                    $k = ("{0}:{1}->{2}:{3}/{4}" -f $c.LocalAddress, $c.LocalPort,
                          $c.RemoteAddress, $c.RemotePort, $c.State)
                    if ($seenTcp.Add($k)) {
                        Add-Evt $now 'tcp' @{
                            local = "$($c.LocalAddress):$($c.LocalPort)"
                            remote = "$($c.RemoteAddress):$($c.RemotePort)"
                            state = [string]$c.State
                        }
                    }
                }
            } catch { }
        }

        # ---- ROT ----
        if (-not $rotAt -and $now -ge $nextRot) {
            $nextRot = $now + 500
            $app = $null
            try {
                $app = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
                if ($app -ne $null) {
                    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
                    $app = $null
                    $rotAt = $now
                    Add-Evt $now 'rot' @{ ok = $true }
                    Say ("[{0}] ROT 已登记（COM 可以附着了）" -f (Fmt $now))
                }
            }
            catch { $app = $null }
        }

        # ---- 停止条件 ----
        # 有标题就按标题算；只开空白 Excel（标题一直是 "Excel"）时，ROT 后再等 5 秒也算就绪
        $readyAt = if ($titleReadyAt -ne $null) { $titleReadyAt }
                   elseif ($rotAt -ne $null) { $rotAt + 5000 }
                   else { $null }
        if ($readyAt -ne $null -and ($now - $readyAt) -ge ($SettleSec * 1000)) { break }
        if ($now -ge ($TimeoutSec * 1000)) { break }
    }
}
finally {
    try { [IO.File]::WriteAllLines($logPath, $console.ToArray(), (New-Object Text.UTF8Encoding($true))) } catch { }
}

# ---------- 汇总 ----------
$mods = @($events | Where-Object { $_.kind -eq 'module' })
$wins = @($events | Where-Object { $_.kind -eq 'window' -or $_.kind -eq 'window-change' })
$firstXL = $wins | Where-Object { $_.class -eq 'XLMAIN' } | Select-Object -First 1
$firstVisible = $wins | Where-Object { $_.visible -eq $true } | Select-Object -First 1
$rot = $events | Where-Object { $_.kind -eq 'rot' } | Select-Object -First 1
$title = $events | Where-Object { $_.kind -eq 'title' } | Select-Object -First 1

$gapStart = 0.0; $gapEnd = 0.0; $gapLen = 0.0
for ($i = 1; $i -lt $mods.Count; $i++) {
    $len = $mods[$i].t - $mods[$i - 1].t
    if ($len -gt $gapLen) { $gapLen = $len; $gapStart = $mods[$i - 1].t; $gapEnd = $mods[$i].t }
}

$samples = @($events | Where-Object { $_.kind -eq 'sample' })
$cpuBefore = ($samples | Where-Object { $_.t -le $gapStart } | Select-Object -Last 1)
$cpuAfter = ($samples | Where-Object { $_.t -ge $gapEnd } | Select-Object -First 1)
$cpuGap = if ($cpuBefore -and $cpuAfter) { $cpuAfter.cpu - $cpuBefore.cpu } else { $null }

$last = $events[$events.Count - 1]

Say ""
Say "================ 汇总 ================"
Say ("启动方式   : 父进程={0}" -f $parentName)
Say ("命令行     : {0}" -f $cmdline)
Say ("完整性级别 : {0}    会话: {1}" -f $integrity, $sessionId)
if ($firstVisible) {
    Say ("首个窗口   : {0}    class={1} title=""{2}""" -f (Fmt $firstVisible.t), $firstVisible.class, $firstVisible.title)
} else {
    Say "首个窗口   : 未出现"
}
Say ("XLMAIN     : {0}" -f $(if ($firstXL) { Fmt $firstXL.t } else { "未出现" }))
Say ("ROT 可附着 : {0}" -f $(if ($rot) { Fmt $rot.t } else { "未登记" }))
Say ("工作簿标题 : {0}" -f $(if ($title) { (Fmt $title.t) + '  "' + $title.title + '"' } else { "未出现" }))
Say ("模块总数   : {0}" -f $mods.Count)
if ($gapLen -gt 0) {
    Say ("最长模块空档: {0} → {1}  ({2:N1}s)  期间 CPU +{3} ms" -f
        (Fmt $gapStart), (Fmt $gapEnd), ($gapLen / 1000.0), $(if ($cpuGap -ne $null) { $cpuGap } else { "?" }))
}
Say ("观察结束   : {0}（{1}）" -f (Fmt $last.t), $last.kind)
Say ("JSONL      : {0}" -f $jsonlPath)
Say ("文本日志   : {0}" -f $logPath)
Say "====================================="

exit 0