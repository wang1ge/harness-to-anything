# 一次性把"哪种启动方式能快起来"测出来，不用再猜。
#
#   scripts\probe-launch-modes.cmd
#
# 依次测三种启动方式，每种都是：先杀干净 Excel → 启动 → 记下
# "XLMAIN 可见 / EXCEL7 出现 / 工作簿标题出现 / 是否弹对话框" 的时间点。
#
# 为什么要测：用户会话里双击文档 1.7 秒，而 hta 启动要 60 秒并弹
# "内存或磁盘空间不足"。三种候选的差别只在启动方式，测一遍就知道该走哪条。

param(
    [string]$File = 'artifacts\demo.xlsx',
    [int]$TimeoutSec = 90,
    [int]$PollMs = 200
)

$ErrorActionPreference = 'Stop'
try { chcp 65001 | Out-Null } catch { }
try { [Console]::OutputEncoding = [Text.Encoding]::UTF8 } catch { }

$repo = Split-Path -Parent $PSScriptRoot
if (-not [IO.Path]::IsPathRooted($File)) { $File = Join-Path $repo $File }
if (-not (Test-Path $File)) { throw "找不到文档：$File" }

$exe = $null
foreach ($root in @('HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EXCEL.EXE',
                    'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\EXCEL.EXE')) {
    try {
        $v = (Get-ItemProperty -Path $root -ErrorAction Stop).'(default)'
        if ($v -and (Test-Path $v)) { $exe = $v; break }
    } catch { }
}
if (-not $exe) { throw '找不到 EXCEL.EXE（App Paths 里没有）' }

Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class HtaLaunchProbe
{
    delegate bool EnumProc(IntPtr hwnd, IntPtr param);

    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr parent, EnumProc cb, IntPtr p);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);

    static string ClassOf(IntPtr h)
    {
        var b = new StringBuilder(64);
        GetClassName(h, b, b.Capacity);
        return b.ToString();
    }

    static string TextOf(IntPtr h)
    {
        var b = new StringBuilder(256);
        GetWindowText(h, b, b.Capacity);
        return b.ToString();
    }

    /// 返回这个进程的顶层窗口摘要（class|title|visible），按 class 排序
    public static List<string> Windows(int pid)
    {
        var list = new List<string>();
        EnumWindows((h, p) =>
        {
            uint owner; GetWindowThreadProcessId(h, out owner);
            if ((int)owner != pid) return true;
            list.Add(ClassOf(h) + "|" + TextOf(h) + "|" + IsWindowVisible(h));
            return true;
        }, IntPtr.Zero);
        return list;
    }

    /// 找 EXCEL7（工作簿窗口，XLDESK 的子窗口）；没有就返回 null
    public static string FindBookWindow(int pid)
    {
        string found = null;
        EnumWindows((h, p) =>
        {
            uint owner; GetWindowThreadProcessId(h, out owner);
            if ((int)owner != pid) return true;
            EnumChildWindows(h, (c, q) =>
            {
                if (ClassOf(c) == "EXCEL7")
                {
                    found = TextOf(c);
                    return false;
                }
                return true;
            }, IntPtr.Zero);
            return found == null;
        }, IntPtr.Zero);
        return found;
    }
}
'@

function Say([string]$text) { Write-Host $text }

function Get-ExcelPids {
    @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
}

function Stop-AllExcel {
    Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    $deadline = [DateTime]::Now.AddSeconds(10)
    while ([DateTime]::Now -lt $deadline -and (Get-ExcelPids).Count -gt 0) { Start-Sleep -Milliseconds 200 }
}

function Measure-Launch([string]$label, [scriptblock]$launch) {
    Stop-AllExcel
    Start-Sleep -Milliseconds 500
    $before = Get-ExcelPids

    $sw = [Diagnostics.Stopwatch]::StartNew()
    try { & $launch | Out-Null } catch { Say ("{0}: 启动就失败了：{1}" -f $label, $_.Exception.Message); return }

    $excelPid = $null
    $xlmain = $null; $excel7 = $null; $title = $null; $dialog = $null
    while ($sw.Elapsed.TotalSeconds -lt $TimeoutSec) {
        if (-not $excelPid) {
            $new = Get-ExcelPids | Where-Object { $before -notcontains $_ } | Select-Object -First 1
            if ($new) { $excelPid = $new }
        }
        if ($excelPid) {
            $wins = @([HtaLaunchProbe]::Windows($excelPid))
            if (-not $xlmain) {
                $hit = $wins | Where-Object { $_ -like 'XLMAIN*|True' } | Select-Object -First 1
                if ($hit) { $xlmain = $sw.Elapsed.TotalSeconds }
            }
            if (-not $dialog) {
                if ($wins | Where-Object { $_ -like 'NUIDialog*' -or $_ -like '#32770*' }) { $dialog = $sw.Elapsed.TotalSeconds }
            }
            if (-not $excel7) {
                $book = [HtaLaunchProbe]::FindBookWindow($excelPid)
                if ($null -ne $book) {
                    $excel7 = $sw.Elapsed.TotalSeconds
                    $title = $book
                }
            }
            if ($xlmain -and $excel7) { break }
        }
        Start-Sleep -Milliseconds $PollMs
    }

    $fmt = { param($v) if ($null -eq $v) { '—' } else { '{0:N1}s' -f $v } }
    Say ("{0}：XLMAIN {1} / EXCEL7 {2} / 对话框 {3}" -f $label, (& $fmt $xlmain), (& $fmt $excel7), (& $fmt $dialog))
    if ($title) { Say ("    工作簿窗口标题：{0}" -f $title) }
    Stop-AllExcel
}

Say ("仓库：{0}" -f $repo)
Say ("EXCEL.EXE：{0}" -f $exe)
Say ("文档：{0}" -f $File)
Say ("TMP={0}｜TEMP={1}" -f $env:TMP, $env:TEMP)
$label = try {
    $line = (whoami /groups | Select-String 'Mandatory Label').Line
    if ($line -match '(Low|Medium|High|System)\b.*(S-1-16-\d+)') { $Matches[1] + ' (' + $Matches[2] + ')' } else { '?' }
} catch { '?' }
Say ("完整性：{0}" -f $label)
Say ''

Measure-Launch 'A 文档关联（双击等价）' { Start-Process -FilePath $File }
Measure-Launch 'B 裸 EXCEL.EXE' { Start-Process -FilePath $exe }
Measure-Launch 'C EXCEL.EXE + 文档参数' { Start-Process -FilePath $exe -ArgumentList ('"{0}"' -f $File) }

Say ''
Say 'A 快 = 双击那条路能用 → 问题在"谁去启动"；B 快 = 用裸启动；C 快 = 参数启动也行。'