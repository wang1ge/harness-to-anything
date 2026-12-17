using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace Hta.Core;

/// <summary>
/// 以「低完整性 + 去特权」的受限令牌启动子进程（strict 档）。
///
/// 为什么要自己写而不用 <see cref="Process.Start(ProcessStartInfo)"/>：托管 API 不能换令牌。
/// 这里用的是调用者自身令牌的**受限副本**——按 Windows 文档，受限副本不需要
/// SeAssignPrimaryToken 特权，普通用户也能用；同时也把它放进一个 Job Object，
/// 宿主进程一死，Job 句柄关闭，子进程跟着被系统收掉，不留孤儿。
///
/// 边界说明：低完整性主要挡住「写更高完整性对象」和「向更高完整性进程发消息/注入」；
/// 它**不**等于网络隔离，也不阻止读普通文件（读由 ACL 决定）。所以 strict 目前
/// 只承诺「去特权 + 写保护 + 崩溃回收」，不承诺网络沙箱。
/// </summary>
public sealed class StrictChild : IDisposable
{
    public required Process Process { get; init; }
    public required StreamWriter Stdin { get; init; }
    public required StreamReader Stdout { get; init; }
    public required StreamReader Stderr { get; init; }

    /// <summary>Job 句柄：关掉它 = 系统杀掉整个 Job（KILL_ON_JOB_CLOSE）。</summary>
    internal IntPtr Job { get; set; }

    /// <summary>起始过程中发生的降级（例如调用方已是 Low，无法再收紧令牌）；正常为空。</summary>
    public string Note { get; init; } = "";

    public void Dispose()
    {
        try { Stdin.Dispose(); } catch { }
        try { Stdout.Dispose(); } catch { }
        try { Stderr.Dispose(); } catch { }
        try { Process.Dispose(); } catch { }
        if (Job != IntPtr.Zero)
        {
            try { StrictProcess.CloseHandle(Job); } catch { }
            Job = IntPtr.Zero;
        }
    }
}

public static class StrictProcess
{
    private const uint TokenDuplicateAccess = 0x0002 | 0x0008 | 0x0001 | 0x0080; // DUPLICATE|QUERY|ASSIGN_PRIMARY|ADJUST_DEFAULT
    private const int SecurityImpersonation = 2;
    private const int TokenPrimary = 1;

    private const uint DisableMaxPrivilege = 0x00000001;
    private const int TokenIntegrityLevel = 25;
    private const int SeGroupIntegrity = 0x00000020;

    private const uint CreateNoWindow = 0x08000000;
    private const uint CreateUnicodeEnvironment = 0x00000400;

    private const uint HandleFlagInherit = 0x00000001;

    private const int JobObjectExtendedLimitInformation = 9;
    private const uint JobObjectLimitActiveProcess = 0x00000008;
    private const uint JobObjectLimitProcessMemory = 0x00000100;
    private const uint JobObjectLimitKillOnJobClose = 0x00002000;

    /// <summary>启动一个 Low IL 的子进程，stdin/stdout/stderr 三根管道都已接好。</summary>
    public static StrictChild Start(string exe, IReadOnlyList<string> args, int memoryMb = 512, int maxProcesses = 4)
    {
        if (!OperatingSystem.IsWindows()) throw new OpException("strict 隔离只支持 Windows");

        IntPtr selfToken = IntPtr.Zero, restricted = IntPtr.Zero, lowSid = IntPtr.Zero;
        IntPtr job = IntPtr.Zero, stdinRead = IntPtr.Zero, stdinWrite = IntPtr.Zero;
        IntPtr stdoutRead = IntPtr.Zero, stdoutWrite = IntPtr.Zero, stderrRead = IntPtr.Zero, stderrWrite = IntPtr.Zero;
        IntPtr childProcess = IntPtr.Zero, childThread = IntPtr.Zero;
        var note = "";

        try
        {
            if (!OpenProcessToken(GetCurrentProcess(), TokenDuplicateAccess, out selfToken))
                throw Fail("OpenProcessToken");

            // 去掉所有特权（SeDebug/SeImpersonate/SeTcb…），只保留「能跑起来」的基本能力。
            // 注意：调用者本身已经是 Low（例如被外部沙箱降级的 hta）时，Windows 会直接返回
            // ERROR_INVALID_PARAMETER(87)——低完整性令牌不能再派生受限令牌。这时退回复制
            // 调用者令牌：它以 Low 运行，特权本来就已经被系统剥掉了，强度等价，但必须记录降级原因。
            if (!CreateRestrictedToken(selfToken, DisableMaxPrivilege, 0, IntPtr.Zero, 0, IntPtr.Zero, 0, IntPtr.Zero, out restricted))
            {
                var tightenError = Marshal.GetLastWin32Error();
                if (!DuplicateTokenEx(selfToken, 0, IntPtr.Zero, SecurityImpersonation, TokenPrimary, out restricted))
                    throw Fail("DuplicateTokenEx");
                note = $"调用方令牌无法再收紧（CreateRestrictedToken Win32 {tightenError}），已复用调用方令牌副本";
            }

            if (!ConvertStringSidToSid("S-1-16-4096", out lowSid))
                throw Fail("ConvertStringSidToSid");

            var label = new SID_AND_ATTRIBUTES { Sid = lowSid, Attributes = SeGroupIntegrity };
            if (!SetTokenInformation(restricted, TokenIntegrityLevel, ref label, (uint)Marshal.SizeOf<SID_AND_ATTRIBUTES>()))
            {
                var setError = Marshal.GetLastWin32Error();
                if (IntegrityRid(restricted) != 0x1000)
                    throw Fail("SetTokenInformation(TokenIntegrityLevel)");
                note = (note.Length == 0 ? "" : note + "；") + $"令牌已经处于 Low，跳过降级设置（Win32 {setError}）";
            }

            var inherit = new SECURITY_ATTRIBUTES
            {
                nLength = Marshal.SizeOf<SECURITY_ATTRIBUTES>(),
                bInheritHandle = true,
            };
            if (!CreatePipe(out stdinRead, out stdinWrite, ref inherit, 0)) throw Fail("CreatePipe(stdin)");
            if (!CreatePipe(out stdoutRead, out stdoutWrite, ref inherit, 0)) throw Fail("CreatePipe(stdout)");
            if (!CreatePipe(out stderrRead, out stderrWrite, ref inherit, 0)) throw Fail("CreatePipe(stderr)");

            // 只有子进程那一端允许继承，父进程这一端必须关掉继承，否则句柄会漏给孙进程
            SetHandleInformation(stdinWrite, HandleFlagInherit, 0);
            SetHandleInformation(stdoutRead, HandleFlagInherit, 0);
            SetHandleInformation(stderrRead, HandleFlagInherit, 0);

            var startup = new STARTUPINFO
            {
                cb = Marshal.SizeOf<STARTUPINFO>(),
                dwFlags = 0x00000100, // STARTF_USESTDHANDLES
                hStdInput = stdinRead,
                hStdOutput = stdoutWrite,
                hStdError = stderrWrite,
            };

            var commandLine = Quote(exe) + (args.Count == 0 ? "" : " " + string.Join(" ", args.Select(Quote)));
            var cwd = Path.GetDirectoryName(exe) ?? Environment.CurrentDirectory;

            if (!CreateProcessAsUser(restricted, exe, commandLine, IntPtr.Zero, IntPtr.Zero, true,
                    CreateNoWindow | CreateUnicodeEnvironment, IntPtr.Zero, cwd, ref startup, out var info))
                throw Fail("CreateProcessAsUser");

            childProcess = info.hProcess;
            childThread = info.hThread;

            // 子进程已经拿到管道副本，父进程关掉自己不需要的那一端
            CloseHandle(stdinRead); stdinRead = IntPtr.Zero;
            CloseHandle(stdoutWrite); stdoutWrite = IntPtr.Zero;
            CloseHandle(stderrWrite); stderrWrite = IntPtr.Zero;

            job = CreateJob(memoryMb, maxProcesses);
            if (job != IntPtr.Zero && !AssignProcessToJobObject(job, childProcess))
            {
                CloseHandle(job);
                job = IntPtr.Zero;
                throw Fail("AssignProcessToJobObject");
            }

            var process = Process.GetProcessById(info.dwProcessId);

            var stdin = new StreamWriter(new FileStream(new Microsoft.Win32.SafeHandles.SafeFileHandle(stdinWrite, ownsHandle: true),
                FileAccess.Write, 4096, isAsync: false), new UTF8Encoding(false)) { AutoFlush = true };
            stdinWrite = IntPtr.Zero;
            var stdout = new StreamReader(new FileStream(new Microsoft.Win32.SafeHandles.SafeFileHandle(stdoutRead, ownsHandle: true),
                FileAccess.Read, 4096, isAsync: false), new UTF8Encoding(false));
            stdoutRead = IntPtr.Zero;
            var stderr = new StreamReader(new FileStream(new Microsoft.Win32.SafeHandles.SafeFileHandle(stderrRead, ownsHandle: true),
                FileAccess.Read, 4096, isAsync: false), new UTF8Encoding(false));
            stderrRead = IntPtr.Zero;

            return new StrictChild
            {
                Process = process,
                Stdin = stdin,
                Stdout = stdout,
                Stderr = stderr,
                Job = job,
                Note = note,
            };
        }
        finally
        {
            if (childProcess != IntPtr.Zero) CloseHandle(childProcess);
            if (childThread != IntPtr.Zero) CloseHandle(childThread);
            if (selfToken != IntPtr.Zero) CloseHandle(selfToken);
            if (restricted != IntPtr.Zero) CloseHandle(restricted);
            if (lowSid != IntPtr.Zero) LocalFree(lowSid);
            if (stdinRead != IntPtr.Zero) CloseHandle(stdinRead);
            if (stdinWrite != IntPtr.Zero) CloseHandle(stdinWrite);
            if (stdoutRead != IntPtr.Zero) CloseHandle(stdoutRead);
            if (stdoutWrite != IntPtr.Zero) CloseHandle(stdoutWrite);
            if (stderrRead != IntPtr.Zero) CloseHandle(stderrRead);
            if (stderrWrite != IntPtr.Zero) CloseHandle(stderrWrite);
        }
    }

    private static IntPtr CreateJob(int memoryMb, int maxProcesses)
    {
        var job = CreateJobObject(IntPtr.Zero, null);
        if (job == IntPtr.Zero) return IntPtr.Zero;

        var info = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION();
        info.BasicLimitInformation.LimitFlags = JobObjectLimitKillOnJobClose;
        if (memoryMb > 0)
        {
            info.BasicLimitInformation.LimitFlags |= JobObjectLimitProcessMemory;
            info.ProcessMemoryLimit = (UIntPtr)((ulong)memoryMb * 1024 * 1024);
        }
        if (maxProcesses > 0)
        {
            info.BasicLimitInformation.LimitFlags |= JobObjectLimitActiveProcess;
            info.BasicLimitInformation.ActiveProcessLimit = (uint)maxProcesses;
        }

        if (!SetInformationJobObject(job, JobObjectExtendedLimitInformation, ref info,
                (uint)Marshal.SizeOf<JOBOBJECT_EXTENDED_LIMIT_INFORMATION>()))
        {
            CloseHandle(job);
            return IntPtr.Zero;
        }
        return job;
    }

    private static OpException Fail(string call)
    {
        var code = Marshal.GetLastWin32Error();
        return new OpException($"strict 隔离启动失败（{call}，Win32 {code}：{new Win32Exception(code).Message}）。" +
                              "某些受限环境不允许给子进程换令牌，可以先把包清单改成 sandbox=normal 再试");
    }

    private static string Quote(string value) =>
        value.Contains(' ') || value.Contains('"')
            ? "\"" + value.Replace("\"", "\\\"") + "\""
            : value;

    // ---------- Win32 ----------

    [StructLayout(LayoutKind.Sequential)]
    private struct SID_AND_ATTRIBUTES
    {
        public IntPtr Sid;
        public uint Attributes;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct SECURITY_ATTRIBUTES
    {
        public int nLength;
        public IntPtr lpSecurityDescriptor;
        [MarshalAs(UnmanagedType.Bool)] public bool bInheritHandle;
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
        public IntPtr hProcess;
        public IntPtr hThread;
        public int dwProcessId;
        public int dwThreadId;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JOBOBJECT_BASIC_LIMIT_INFORMATION
    {
        public long PerProcessUserTimeLimit;
        public long PerJobUserTimeLimit;
        public uint LimitFlags;
        public UIntPtr MinimumWorkingSetSize;
        public UIntPtr MaximumWorkingSetSize;
        public uint ActiveProcessLimit;
        public UIntPtr Affinity;
        public uint PriorityClass;
        public uint SchedulingClass;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct IO_COUNTERS
    {
        public ulong ReadOperationCount, WriteOperationCount, OtherOperationCount;
        public ulong ReadTransferCount, WriteTransferCount, OtherTransferCount;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
    {
        public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
        public IO_COUNTERS IoInfo;
        public UIntPtr ProcessMemoryLimit;
        public UIntPtr JobMemoryLimit;
        public UIntPtr PeakProcessMemoryUsed;
        public UIntPtr PeakJobMemoryUsed;
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GetCurrentProcess();

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool GetTokenInformationPtr(IntPtr token, int informationClass, IntPtr info, uint length, out uint returned);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool DuplicateTokenEx(IntPtr existing, uint access, IntPtr attributes,
        int impersonationLevel, int tokenType, out IntPtr token);

    /// <summary>取令牌完整性级别的 RID（0x1000 = Low，0x2000 = Medium）；失败返回 -1。</summary>
    private static int IntegrityRid(IntPtr token)
    {
        var buffer = Marshal.AllocHGlobal(128);
        try
        {
            if (!GetTokenInformationPtr(token, TokenIntegrityLevel, buffer, 128, out _)) return -1;
            var sid = Marshal.ReadIntPtr(buffer);
            if (sid == IntPtr.Zero) return -1;
            int count = Marshal.ReadByte(sid, 1);
            if (count < 1) return -1;
            return Marshal.ReadInt32(sid, 8 + 4 * (count - 1));
        }
        finally
        {
            Marshal.FreeHGlobal(buffer);
        }
    }

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool CreateRestrictedToken(IntPtr existingToken, uint flags,
        uint disableSidCount, IntPtr sidsToDisable,
        uint deletePrivilegeCount, IntPtr privilegesToDelete,
        uint restrictedSidCount, IntPtr sidsToRestrict, out IntPtr newToken);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool ConvertStringSidToSid(string stringSid, out IntPtr sid);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool SetTokenInformation(IntPtr token, int informationClass, ref SID_AND_ATTRIBUTES info, uint length);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CreateProcessAsUser(IntPtr token, string? applicationName, string commandLine,
        IntPtr processAttributes, IntPtr threadAttributes, bool inheritHandles, uint creationFlags,
        IntPtr environment, string? currentDirectory, ref STARTUPINFO startupInfo, out PROCESS_INFORMATION processInfo);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CreatePipe(out IntPtr readPipe, out IntPtr writePipe, ref SECURITY_ATTRIBUTES attributes, uint size);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetHandleInformation(IntPtr handle, uint mask, uint flags);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr CreateJobObject(IntPtr jobAttributes, string? name);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetInformationJobObject(IntPtr job, int informationClass, ref JOBOBJECT_EXTENDED_LIMIT_INFORMATION info, uint length);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);

    [DllImport("kernel32.dll", SetLastError = true)]
    internal static extern bool CloseHandle(IntPtr handle);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr LocalFree(IntPtr memory);
}