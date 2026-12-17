using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace Hta.Core;

/// <summary>
/// 探针：把隔离账户的进程放进**用户的交互会话**，验证 GUI 应用能不能在独立账户下开窗口。
/// 分两步：
///   ① 守护进程（session 0，SYSTEM）复制自身令牌、把 TokenSessionId 改到交互会话，起一个 SYSTEM 助手；
///   ② 助手在交互会话里给隔离账户补上 WinSta0 / Default 桌面的访问权，再以隔离账户起目标程序。
/// 两步的原因：窗口站是「每个会话一份」的对象，在 session 0 里 OpenWindowStation 打开的是服务窗口站。
/// </summary>
public static class SessionProbe
{
    private const int SE_WINDOW_OBJECT = 7; // SE_OBJECT_TYPE：文件=1，窗口站/桌面=7（0 是 SE_UNKNOWN_OBJECT_TYPE，传 0 得到 Win32 87）
    private const uint DACL_SECURITY_INFORMATION = 0x00000004;
    private const uint READ_CONTROL = 0x00020000;
    private const uint WRITE_DAC = 0x00040000;
    private const uint WINSTA_ALL_ACCESS = 0x00000037F;
    private const uint DESKTOP_ALL_ACCESS = 0x000001FF;

    private const int TRUSTEE_IS_USER = 1;
    private const int TRUSTEE_IS_NAME = 1;
    private const int GRANT_ACCESS = 1;
    private const int TokenSessionId = 12;

    private const uint TOKEN_DUPLICATE = 0x0002;
    private const uint TOKEN_QUERY = 0x0008;
    private const uint TOKEN_ASSIGN_PRIMARY = 0x0001;
    private const uint TOKEN_ADJUST_SESSIONID = 0x0100;
    private const uint MAXIMUM_ALLOWED = 0x02000000;

    // ---------- ① 守护进程侧：把 SYSTEM 令牌送进交互会话，起助手 ----------

    /// <summary>由 session 0 的 SYSTEM 守护进程调用。</summary>
    public static (bool Ok, string Message) LaunchInSession(string appId, string exe, string arguments, int waitMs = 20000)
    {
        var session = WTSGetActiveConsoleSessionId();
        if (session == 0xFFFFFFFF) return (false, "没有活动控制台会话");

        var self = Environment.ProcessPath ?? throw new OpException("拿不到自身路径");
        var token = DuplicateSelfToken((int)session);
        try
        {
            var helperArgs = $"--grant-and-launch {appId} \"{exe}\" {arguments}";
            var pid = CreateAsToken(token, self, helperArgs, null, "winsta0\\default", out var hHelper);
            CloseHandle(hHelper);
            var code = WaitPid(pid, waitMs);
            return (true, $"助手 pid={pid}（会话 {session}）exit={(code == int.MinValue ? "仍未退出" : code.ToString())}");
        }
        finally
        {
            CloseHandle(token);
        }
    }

    // ---------- ② 助手侧：在交互会话里补桌面权限，再起目标程序 ----------

    public static int GrantAndLaunch(string appId, string exe, string arguments)
    {
        var record = UserIsolation.Load(appId) ?? throw new OpException($"找不到隔离账户记录：{UserIsolation.RecordPath(appId)}");
        ProcessIdToSessionId((uint)Environment.ProcessId, out var session);
        exe = ResolveExe(exe);

        var lines = new List<string>
        {
            $"助手会话={session} 当前用户={Environment.UserName} 隔离账户={record.Account} 目标={exe}",
        };
        Console.WriteLine(lines[0]);

        // 普通管理员令牌默认只「持有」这两个特权、并未启用；CreateProcessAsUser 会以 1314 拒绝。
        // SYSTEM 守护进程里通常已启用，这里统一打开，两条路径行为一致。
        lines.Add("特权：" + EnableSelfPrivileges("SeAssignPrimaryTokenPrivilege", "SeIncreaseQuotaPrivilege", "SeTcbPrivilege"));
        Console.WriteLine(lines[^1]);

        lines.Add("桌面授权：" + GrantStationAndDesktop(record.Account));
        Console.WriteLine(lines[^1]);

        try
        {
            var token = LogonToken(record, (int)session);
            var profile = new PROFILEINFO
            {
                dwSize = Marshal.SizeOf<PROFILEINFO>(),
                dwFlags = 1, // PI_NOUI：不弹「用户首次登录」的界面
                lpUserName = record.Account,
            };
            var profileLoaded = LoadUserProfileW(token, ref profile);
            lines.Add(profileLoaded
                ? $"用户配置=已加载（{record.Account}）"
                : $"用户配置=加载失败 Win32 {Marshal.GetLastWin32Error()}");
            Console.WriteLine(lines[^1]);
            try
            {
                var pid = CreateAsToken(token, exe, arguments, null, "winsta0\\default", out var hProc);
                lines.Add($"已启动 pid={pid}");
                Console.WriteLine(lines[^1]);

                // 等一会儿看它是不是活着、有没有窗口：瞬间退出说明桌面或令牌仍然不对。
                // 用进程句柄拿真实退出码，GetProcessById 在跨会话/已退出时会丢信息。
                try
                {
                    var waited = WaitForSingleObject(hProc, 2500);
                    if (waited == 0 && GetExitCodeProcess(hProc, out var code))
                    {
                        var titles0 = WindowTitles(pid);
                        lines.Add($"已退出 exit=0x{code:X8}（{code}）；可见窗口={titles0.Count}");
                        Console.WriteLine(lines[^1]);
                    }
                    else
                    {
                        var titles = WindowTitles(pid);
                        lines.Add($"2.5 秒后仍存活；窗口={string.Join(" | ", titles)}");
                        Console.WriteLine(lines[^1]);
                    }
                }
                finally
                {
                    CloseHandle(hProc);
                }
            }
            finally
            {
                if (profileLoaded && profile.hProfile != IntPtr.Zero) UnloadUserProfile(token, profile.hProfile);
                CloseHandle(token);
            }
        }
        catch (Exception ex)
        {
            lines.Add("失败：" + ex.Message);
            throw;
        }
        finally
        {
            WriteProbeLog(appId, lines);
        }
        return 0;
    }

    /// <summary>把隔离账户加进 WinSta0 与 Default 桌面的 DACL（当前会话）。</summary>
    public static string GrantStationAndDesktop(string account)
    {
        var results = new List<string>();

        var station = OpenWindowStationW("winsta0", false, READ_CONTROL | WRITE_DAC);
        if (station == IntPtr.Zero)
            results.Add($"打开窗口站失败 Win32 {Marshal.GetLastWin32Error()}");
        else
        {
            try { results.Add("窗口站 " + AddAce(station, account, WINSTA_ALL_ACCESS)); }
            finally { CloseWindowStation(station); }
        }

        var desktop = OpenDesktopW("Default", 0, false, READ_CONTROL | WRITE_DAC);
        if (desktop == IntPtr.Zero)
            results.Add($"打开桌面失败 Win32 {Marshal.GetLastWin32Error()}");
        else
        {
            try { results.Add("桌面 " + AddAce(desktop, account, DESKTOP_ALL_ACCESS)); }
            finally { CloseDesktop(desktop); }
        }

        return string.Join("；", results);
    }

    private static string AddAce(IntPtr handle, string account, uint access)
    {
        var rc = GetSecurityInfo(handle, SE_WINDOW_OBJECT, DACL_SECURITY_INFORMATION,
            out _, out _, out var oldDacl, out _, out var sd);
        if (rc != 0) return $"读 DACL 失败 Win32 {rc}";

        var name = Marshal.StringToHGlobalUni(account);
        try
        {
            var entry = new EXPLICIT_ACCESS
            {
                grfAccessPermissions = access,
                grfAccessMode = GRANT_ACCESS,
                grfInheritance = 0,
                Trustee = new TRUSTEE
                {
                    TrusteeForm = TRUSTEE_IS_NAME,
                    TrusteeType = TRUSTEE_IS_USER,
                    ptstrName = name,
                },
            };

            rc = SetEntriesInAclW(1, ref entry, oldDacl, out var newDacl);
            if (rc != 0) return $"构造 DACL 失败 Win32 {rc}";
            try
            {
                rc = SetSecurityInfo(handle, SE_WINDOW_OBJECT, DACL_SECURITY_INFORMATION,
                    IntPtr.Zero, IntPtr.Zero, newDacl, IntPtr.Zero);
                return rc == 0 ? "已授权" : $"写 DACL 失败 Win32 {rc}";
            }
            finally
            {
                LocalFree(newDacl);
            }
        }
        finally
        {
            Marshal.FreeHGlobal(name);
            if (sd != IntPtr.Zero) LocalFree(sd);
        }
    }

    // ---------- 令牌与进程 ----------

    private static IntPtr DuplicateSelfToken(int session)
    {
        var access = TOKEN_DUPLICATE | TOKEN_QUERY | TOKEN_ASSIGN_PRIMARY | TOKEN_ADJUST_SESSIONID;
        if (!OpenProcessToken(GetCurrentProcess(), access, out var self))
            throw new OpException("打开自身令牌失败：Win32 " + Marshal.GetLastWin32Error());
        try
        {
            EnablePrivilege(self, "SeTcbPrivilege");
            if (!DuplicateTokenEx(self, MAXIMUM_ALLOWED, IntPtr.Zero, 2, 1, out var dup))
                throw new OpException("复制令牌失败：Win32 " + Marshal.GetLastWin32Error());
            if (!SetTokenInformation(dup, TokenSessionId, ref session, sizeof(int)))
            {
                var err = Marshal.GetLastWin32Error();
                CloseHandle(dup);
                throw new OpException($"设置令牌会话失败：Win32 {err}（需要 SeTcbPrivilege）");
            }
            return dup;
        }
        finally
        {
            CloseHandle(self);
        }
    }

    private static string EnableSelfPrivileges(params string[] names)
    {
        if (!OpenProcessToken(GetCurrentProcess(), 0x0020 | 0x0008, out var self)) return "打开自身令牌失败"; // ADJUST_PRIVILEGES | QUERY
        try
        {
            return string.Join("、", names.Select(n => n.Replace("Se", "", StringComparison.Ordinal).Replace("Privilege", "") + (EnablePrivilege(self, n) ? "=开" : "=未持有")));
        }
        finally
        {
            CloseHandle(self);
        }
    }

    /// <summary>裸文件名按 PATH 解析：CreateProcessAsUser 不查 PATH，会以 Win32 2 失败。</summary>
    private static string ResolveExe(string exe)
    {
        if (exe.Contains('\\') || exe.Contains('/')) return exe;
        var dirs = (Environment.GetEnvironmentVariable("PATH") ?? "")
            .Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries);
        foreach (var dir in dirs)
        {
            foreach (var candidate in new[] { exe, exe + ".exe" })
            {
                var full = Path.Combine(dir.Trim(), candidate);
                if (File.Exists(full)) return full;
            }
        }
        return exe;
    }

    private static bool EnablePrivilege(IntPtr token, string name)
    {
        if (!LookupPrivilegeValueW(null, name, out var luid)) return false;
        var tp = new TOKEN_PRIVILEGES { PrivilegeCount = 1, Luid = luid, Attributes = 0x00000002 }; // SE_PRIVILEGE_ENABLED
        if (!AdjustTokenPrivileges(token, false, ref tp, 0, IntPtr.Zero, IntPtr.Zero)) return false;
        return Marshal.GetLastWin32Error() != 1300; // ERROR_NOT_ALL_ASSIGNED：令牌里压根没有这个特权
    }

    private static IntPtr LogonToken(IsolatedUser user, int session)
    {
        if (!LogonUserW(user.Account, ".", user.Password, 2, 0, out var logon))
            throw new OpException($"隔离用户 {user.Account} 登录失败：Win32 {Marshal.GetLastWin32Error()}");
        try
        {
            if (!DuplicateTokenEx(logon, MAXIMUM_ALLOWED, IntPtr.Zero, 2, 1, out var primary))
                throw new OpException("复制隔离用户令牌失败：Win32 " + Marshal.GetLastWin32Error());

            // 助手已经在目标会话里时不用改；admin 令牌没有 SeTcbPrivilege，强行改只会失败。
            ProcessIdToSessionId((uint)Environment.ProcessId, out var current);
            if (current != (uint)session &&
                !SetTokenInformation(primary, TokenSessionId, ref session, sizeof(int)))
            {
                var err = Marshal.GetLastWin32Error();
                CloseHandle(primary);
                throw new OpException($"设置隔离用户令牌会话失败：Win32 {err}");
            }
            return primary;
        }
        finally
        {
            CloseHandle(logon);
        }
    }

    private static int CreateAsToken(IntPtr token, string exe, string args, string? cwd, string? desktop, out IntPtr hProcess)
    {
        var si = new STARTUPINFO { cb = Marshal.SizeOf<STARTUPINFO>(), lpDesktop = desktop };
        CreateEnvironmentBlock(out var env, token, false);
        try
        {
            var cmd = string.IsNullOrWhiteSpace(args) ? $"\"{exe}\"" : $"\"{exe}\" {args}";
            // 只要 CREATE_UNICODE_ENVIRONMENT。曾经加过 CREATE_NO_WINDOW，
            // 结果 GUI 进程（记事本、字符映射表）全部 0xC0000142，控制台进程却正常……很可能是它的锅。
            const uint flags = 0x00000400;
            if (!CreateProcessAsUserW(token, exe, cmd, IntPtr.Zero, IntPtr.Zero, false, flags, env, cwd, ref si, out var pi))
                throw new OpException($"创建进程失败：Win32 {Marshal.GetLastWin32Error()}");
            CloseHandle(pi.hThread);
            hProcess = pi.hProcess; // 交给调用方等退出码，别在这里关
            return pi.dwProcessId;
        }
        finally
        {
            if (env != IntPtr.Zero) DestroyEnvironmentBlock(env);
        }
    }

    private static int WaitPid(int pid, int waitMs)
    {
        try
        {
            using var p = Process.GetProcessById(pid);
            return p.WaitForExit(waitMs) ? p.ExitCode : int.MinValue;
        }
        catch
        {
            return int.MinValue; // 已退出（或无权打开）就当未知，真实结论看助手写的文件
        }
    }

    private static bool IsAlive(int pid, out int exitCode)
    {
        exitCode = 0;
        try
        {
            using var p = Process.GetProcessById(pid);
            if (!p.HasExited) return true;
            exitCode = p.ExitCode;
            return false;
        }
        catch
        {
            exitCode = -1;
            return false;
        }
    }

    /// <summary>枚举某个进程的可见窗口标题（探针用：证明窗口真的出现在桌面上）。</summary>
    public static List<string> WindowTitles(int pid)
    {
        var titles = new List<string>();
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if (owner != (uint)pid) return true;
            if (!IsWindowVisible(hwnd)) return true;
            var sb = new StringBuilder(256);
            GetWindowTextW(hwnd, sb, sb.Capacity);
            if (sb.Length > 0) titles.Add(sb.ToString());
            return true;
        }, IntPtr.Zero);
        return titles;
    }

    /// <summary>助手在别的会话里写结论；守护进程在 session 0 拿不到子进程退出码，靠这份文件回报。</summary>
    public static string ProbeLogPath(string appId)
        => Path.Combine(Path.GetDirectoryName(UserIsolation.Root) ?? UserIsolation.Root, "evidence",
            UserIsolation.SanitizeId(appId) + "-session-probe.txt");

    private static void WriteProbeLog(string appId, List<string> lines)
    {
        try
        {
            UserIsolation.Log(appId, "session-probe " + string.Join(" / ", lines));
            var path = ProbeLogPath(appId);
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, string.Join(Environment.NewLine, lines), new UTF8Encoding(false));
        }
        catch { }
    }

    // ---------- Win32 ----------

    [StructLayout(LayoutKind.Sequential)]
    private struct TRUSTEE
    {
        public IntPtr pMultipleTrustee;
        public int MultipleTrusteeOperation;
        public int TrusteeForm;
        public int TrusteeType;
        public IntPtr ptstrName;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct EXPLICIT_ACCESS
    {
        public uint grfAccessPermissions;
        public int grfAccessMode;
        public uint grfInheritance;
        public TRUSTEE Trustee;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct LUID
    {
        public uint LowPart;
        public int HighPart;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct TOKEN_PRIVILEGES
    {
        public int PrivilegeCount;
        public LUID Luid;
        public uint Attributes;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct PROFILEINFO
    {
        public int dwSize;
        public int dwFlags;
        public string? lpUserName;
        public string? lpProfilePath;
        public string? lpDefaultPath;
        public string? lpServerName;
        public string? lpPolicyPath;
        public IntPtr hProfile;
    }

    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct STARTUPINFO
    {
        public int cb;
        public string? lpReserved;
        public string? lpDesktop;
        public string? lpTitle;
        public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
        public short wShowWindow, cbReserved2;
        public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct PROCESS_INFORMATION
    {
        public IntPtr hProcess, hThread;
        public int dwProcessId, dwThreadId;
    }

    private delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr param);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool ProcessIdToSessionId(uint processId, out uint sessionId);

    [DllImport("kernel32.dll")]
    private static extern uint WTSGetActiveConsoleSessionId();

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GetCurrentProcess();

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);

    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr memory);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool LogonUserW(string user, string domain, string password, int type, int provider, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool DuplicateTokenEx(IntPtr existing, uint access, IntPtr attrs, int impersonation, int type, out IntPtr primary);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool SetTokenInformation(IntPtr token, int informationClass, ref int information, int length);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool LookupPrivilegeValueW(string? system, string name, out LUID luid);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool AdjustTokenPrivileges(IntPtr token, bool disableAll, ref TOKEN_PRIVILEGES newState,
        int bufferLength, IntPtr previous, IntPtr returnLength);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CreateProcessAsUserW(IntPtr token, string? app, string cmd, IntPtr procAttrs, IntPtr threadAttrs,
        bool inherit, uint flags, IntPtr env, string? cwd, ref STARTUPINFO si, out PROCESS_INFORMATION pi);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern int GetSecurityInfo(IntPtr handle, int objectType, uint securityInfo,
        out IntPtr owner, out IntPtr group, out IntPtr dacl, out IntPtr sacl, out IntPtr sd);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern int SetSecurityInfo(IntPtr handle, int objectType, uint securityInfo,
        IntPtr owner, IntPtr group, IntPtr dacl, IntPtr sacl);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern int SetEntriesInAclW(int count, ref EXPLICIT_ACCESS entries, IntPtr oldAcl, out IntPtr newAcl);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetExitCodeProcess(IntPtr process, out uint exitCode);

    [DllImport("userenv.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool LoadUserProfileW(IntPtr token, ref PROFILEINFO profileInfo);

    [DllImport("userenv.dll", SetLastError = true)]
    private static extern bool UnloadUserProfile(IntPtr token, IntPtr profile);

    [DllImport("userenv.dll", SetLastError = true)]
    private static extern bool CreateEnvironmentBlock(out IntPtr env, IntPtr token, bool inherit);

    [DllImport("userenv.dll", SetLastError = true)]
    private static extern bool DestroyEnvironmentBlock(IntPtr env);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr OpenWindowStationW(string name, bool inherit, uint access);

    [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr OpenDesktopW(string name, uint flags, bool inherit, uint access);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseWindowStation(IntPtr handle);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseDesktop(IntPtr handle);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr param);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowTextW(IntPtr hwnd, StringBuilder text, int max);

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hwnd);
}