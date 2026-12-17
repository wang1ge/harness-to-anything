using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Hta.Core;

/// <summary>隔离用户的账户记录：由提权安装步骤写入，SYSTEM 守护进程读取。</summary>
public sealed class IsolatedUser
{
    public string AppId { get; set; } = "";
    public string Account { get; set; } = "";
    public string Password { get; set; } = "";
    public string CreatedUtc { get; set; } = "";
    public string? AppsDir { get; set; }
    public string? HtaExe { get; set; }

    /// <summary>
    /// 为了让隔离账户能用 `grants.fs` 里的目录，安装时我们主动加过 ACE 的那些路径。
    /// 卸载时要按这张表逐一 `icacls /remove:g`，否则账户删了、授权还挂在用户的文档目录上。
    /// </summary>
    public List<string>? GrantedFs { get; set; }
}

/// <summary>
/// 每包一个隔离本地用户的落地细节：账户记录、SYSTEM 守护进程（把工作进程拉进隔离用户）。
/// 记录文件放在 ProgramData 下并只允许 SYSTEM/Administrators 读取——密码是明文，
/// 依赖的是「普通用户读不到」而不是加密（DPAPI 需要额外的包，暂不引入）。
/// </summary>
public static class UserIsolation
{
    private static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
    };

    public static string Root =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData), "hta", "users");

    public static string RecordPath(string appId) => Path.Combine(Root, SanitizeId(appId) + ".json");

    /// <summary>隔离用户能读的证据目录：放在 users 的兄弟目录，并对 Users 授写权限。</summary>
    public static string EvidenceDir => Path.Combine(Path.GetDirectoryName(Root) ?? Root, "evidence");

    public static string EvidencePath(string appId) => Path.Combine(EvidenceDir, SanitizeId(appId) + "-whoami.txt");

    public static string LogPath(string appId) => Path.Combine(EvidenceDir, "daemon.log");

    /// <summary>
    /// 账户名：hta_&lt;id&gt;，只保留字母数字，超长截断，尾部加短哈希避免不同包撞名。
    /// 本地账户名最长 20 个字符。
    /// </summary>
    public static string AccountFor(string appId)
    {
        var slug = new string((appId ?? "").ToLowerInvariant().Where(char.IsLetterOrDigit).ToArray());
        if (slug.Length == 0) slug = "app";
        if (slug.Length > 12) slug = slug[..12];
        var hash = Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(appId ?? "")))[..4]
            .ToLowerInvariant();
        var name = $"hta_{slug}_{hash}";
        return name.Length <= 20 ? name : name[..20];
    }

    public static string SanitizeId(string appId)
    {
        var slug = new string((appId ?? "").ToLowerInvariant().Where(c => char.IsLetterOrDigit(c) || c is '-' or '_').ToArray());
        return slug.Length == 0 ? "app" : slug;
    }

    public static IsolatedUser? Load(string appId)
    {
        var path = RecordPath(appId);
        if (!File.Exists(path)) return null;
        try
        {
            return JsonSerializer.Deserialize<IsolatedUser>(File.ReadAllText(path), Json);
        }
        catch
        {
            return null;
        }
    }

    public static void Save(IsolatedUser user)
    {
        Directory.CreateDirectory(Root);
        File.WriteAllText(RecordPath(user.AppId), JsonSerializer.Serialize(user, Json), new UTF8Encoding(false));
    }

    public static bool Exists(string appId) => File.Exists(RecordPath(appId));

    /// <summary>
    /// 合并授权记录：去重、去尾部分隔符、大小写不敏感。抽成纯函数是为了能单测——
    /// 真去改 ACL 要管理员，用例不该依赖提权环境。
    /// </summary>
    public static List<string> MergeGrants(IEnumerable<string>? existing, IEnumerable<string> roots)
    {
        var list = new List<string>();
        void Add(string? raw)
        {
            var value = (raw ?? "").Trim();
            if (value.Length == 0) return;
            value = Path.TrimEndingDirectorySeparator(value);
            if (!list.Contains(value, StringComparer.OrdinalIgnoreCase)) list.Add(value);
        }

        if (existing is not null)
            foreach (var item in existing) Add(item);
        foreach (var item in roots) Add(item);
        return list;
    }

    /// <summary>给隔离账户加 ACE：继承到子目录/文件，可修改（M）——读、写、删都在里面。</summary>
    public static string GrantArgs(string path, string account) =>
        $"\"{Path.TrimEndingDirectorySeparator(path)}\" /grant \"{account}:(OI)(CI)M\"";

    /// <summary>只收回我们加的那条 ACE，不动目录上别人给的授权。</summary>
    public static string RevokeArgs(string path, string account) =>
        $"\"{Path.TrimEndingDirectorySeparator(path)}\" /remove:g \"{account}\"";

    /// <summary>
    /// 把包的 <c>grants.fs</c> 目录授权给隔离账户。通常调用者就是这些目录的所有者，
    /// 所以不需要提权；目录还不存在就跳过（包第一次运行时可能自己建）。
    /// 授权成功的路径记进账户记录，卸载时按它逐一收回。
    /// </summary>
    public static int GrantFs(string appId, IEnumerable<string> roots, Action<string>? log = null)
    {
        log ??= Console.Out.WriteLine;
        var user = Load(appId);
        if (user is null)
        {
            log($"（{appId} 没有隔离账户记录，跳过 grants.fs 授权）");
            return 0;
        }

        var wanted = roots.Select(ResourceGrants.ExpandRoot).ToList();
        if (wanted.Count == 0) return 0;

        var granted = new List<string>();
        foreach (var dir in wanted)
        {
            if (!Directory.Exists(dir))
            {
                log($"跳过还不存在的目录：{dir}（等它存在后重跑 hta pack install --user-isolation）");
                continue;
            }

            var result = Run("icacls.exe", GrantArgs(dir, user.Account));
            if (result.Code == 0)
            {
                granted.Add(dir);
                log($"已授权隔离账户 {user.Account}：{dir}（(OI)(CI)M）");
            }
            else
            {
                log($"授权失败：{dir} → {result.Output}");
            }
        }

        user.GrantedFs = MergeGrants(user.GrantedFs, granted);
        Save(user);
        return granted.Count;
    }

    /// <summary>
    /// 卸载一个包的隔离设施：停/删计划任务 → 收回目录授权 → 删记录与证据 → 删本地账户 → 清配置目录。
    /// 可重复执行（任务/账户/目录不在都当已经清理）。需要管理员，由 CLI 用 runas 拉起。
    /// </summary>
    public static int Purge(string appId, Action<string>? log = null)
    {
        log ??= Console.Out.WriteLine;
        var user = Load(appId);
        var account = user?.Account ?? AccountFor(appId);
        var failures = 0;

        Run("schtasks.exe", $"/End /TN \"{TaskName(appId)}\"");
        var deleted = Run("schtasks.exe", $"/Delete /TN \"{TaskName(appId)}\" /F");
        log(deleted.Code == 0
            ? $"已删除计划任务 {TaskName(appId)}"
            : $"计划任务不存在或已删除：{TaskName(appId)}");

        // 先收授权再删账户：icacls 认账户名，账户没了就凑不齐 SID。
        if (user?.GrantedFs is { Count: > 0 })
        {
            foreach (var dir in user.GrantedFs)
            {
                if (!Directory.Exists(dir))
                {
                    log($"目录已不存在，跳过收回：{dir}");
                    continue;
                }

                var revoke = Run("icacls.exe", RevokeArgs(dir, account));
                if (revoke.Code == 0) log($"已收回 {account} 对 {dir} 的授权");
                else
                {
                    failures++;
                    log($"收回授权失败：{dir} → {revoke.Output}");
                }
            }
        }

        var record = RecordPath(appId);
        try
        {
            if (File.Exists(record))
            {
                File.Delete(record);
                log($"已删除账户记录 {record}");
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            failures++;
            log($"删账户记录失败：{record} → {ex.Message}");
        }

        foreach (var file in EvidenceFiles(appId))
        {
            try
            {
                if (!File.Exists(file)) continue;
                File.Delete(file);
                log($"已删除证据 {file}");
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                failures++;
                log($"删证据失败：{file} → {ex.Message}");
            }
        }

        // 先问「在不在」再删：Remove-LocalUser 对不存在的账户会以非 0 退出，
        // 卸载要能重复跑，不能把「本来就没有」算成失败。
        var probe = Run("powershell.exe",
            $"-NoProfile -NonInteractive -Command \"if (Get-LocalUser -Name '{account}' -ErrorAction SilentlyContinue) {{ 'yes' }} else {{ 'no' }}\"");
        if (probe.Output.Trim().EndsWith("yes", StringComparison.OrdinalIgnoreCase))
        {
            var removed = Run("powershell.exe",
                $"-NoProfile -NonInteractive -Command \"Remove-LocalUser -Name '{account}' -ErrorAction SilentlyContinue\"");
            if (removed.Code != 0)
            {
                failures++;
                log($"删除账户失败：{account} → {removed.Output}");
            }
            else
            {
                log($"已删除本地账户 {account}");
            }
        }
        else
        {
            log($"本地账户本来就不存在：{account}");
        }

        // 隔离账户跑过进程就会生成 C:\Users\hta_xxx，普通删除常因所有权被拒。
        var usersRoot = Path.GetDirectoryName(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile));
        if (!string.IsNullOrEmpty(usersRoot))
        {
            var profile = Path.Combine(usersRoot, account);
            if (Directory.Exists(profile))
            {
                Run("takeown.exe", $"/f \"{profile}\" /r /d Y", 60000);
                Run("icacls.exe", $"\"{profile}\" /grant \"{Environment.UserName}:(OI)(CI)F\" /t /c", 60000);
                var rd = Run("cmd.exe", $"/c rd /s /q \"{profile}\"", 60000);
                if (rd.Code == 0 && !Directory.Exists(profile)) log($"已删除配置目录 {profile}");
                else
                {
                    failures++;
                    log($"配置目录没删干净：{profile}（下次重启后可再跑一次）");
                }
            }
        }

        return failures == 0 ? 0 : 1;
    }

    private static IEnumerable<string> EvidenceFiles(string appId)
    {
        yield return EvidencePath(appId);
        yield return Path.Combine(EvidenceDir, SanitizeId(appId) + "-session-probe.txt");
    }

    /// <summary>守护进程的日志：安装/自检失败时由 CLI 打印尾部，省得去翻事件日志。</summary>
    public static void Log(string appId, string message)
    {
        try
        {
            Directory.CreateDirectory(EvidenceDir);
            File.AppendAllText(LogPath(appId), $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {message}{Environment.NewLine}",
                new UTF8Encoding(false));
        }
        catch
        {
            // 日志写不进去不该影响主流程
        }
    }

    public static string ReadLogTail(int maxLines = 30)
    {
        try
        {
            var path = LogPath("");
            if (!File.Exists(path)) return "";
            var lines = File.ReadAllLines(path);
            return string.Join(Environment.NewLine, lines.Skip(Math.Max(0, lines.Length - maxLines)));
        }
        catch
        {
            return "";
        }
    }

    // ---------- 提权安装（一次）：建账户 + 硬化目录 + SYSTEM 计划任务 ----------

    public static string TaskName(string appId) => "HTAWorker-" + SanitizeId(appId);

    private static string RandomPassword(int length)
    {
        // 不含 & ^ % 等 cmd 元字符：曾经用过 net.exe，这些字符会被当作参数分隔/转义。
        const string alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789";
        var bytes = System.Security.Cryptography.RandomNumberGenerator.GetBytes(length);
        var chars = new char[length];
        for (var i = 0; i < length; i++) chars[i] = alphabet[bytes[i] % alphabet.Length];
        return new string(chars);
    }

    private static (int Code, string Output) Run(string exe, string args, int timeoutMs = 20000)
    {
        var psi = new ProcessStartInfo(exe, args)
        {
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            RedirectStandardInput = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
        };
        using var p = Process.Start(psi)!;
        // 有些命令会停下来问「是否继续? (Y/N)」；关掉输入让它立刻失败，而不是挂住。
        try { p.StandardInput.Close(); } catch { }
        var output = p.StandardOutput.ReadToEndAsync();
        var error = p.StandardError.ReadToEndAsync();
        if (!p.WaitForExit(timeoutMs))
        {
            try { p.Kill(entireProcessTree: true); } catch { }
            return (int.MinValue, $"超时（{timeoutMs / 1000} 秒没有退出）：{exe} {args}");
        }
        var text = output.GetAwaiter().GetResult() + error.GetAwaiter().GetResult();
        return (p.ExitCode, text.Trim());
    }

    /// <summary>
    /// 需要管理员权限一次：建隔离账户、写账户记录（只给 SYSTEM/Administrators）、强化目录 ACL、
    /// 注册「开机以 SYSTEM 运行守护进程」的计划任务，并立即跑一次自检。
    /// </summary>
    public static int Provision(string appId, string appsDir, string? htaExe = null)
    {
        var account = AccountFor(appId);
        var existing = Load(appId);

        if (existing is null)
        {
            var password = RandomPassword(24);
            // 不用 net.exe：它在管理员上下文里会给「偏长的名字/注释」弹交互提问
            // （"是否继续? (Y/N)"），重定向 stdin 时直接失败，错误文本还是 GBK。
            Run("powershell.exe",
                $"-NoProfile -NonInteractive -Command \"Remove-LocalUser -Name '{account}' -ErrorAction SilentlyContinue\"");
            var add = Run("powershell.exe",
                $"-NoProfile -NonInteractive -Command \"New-LocalUser -Name '{account}' -Password (ConvertTo-SecureString '{password}' -AsPlainText -Force) -PasswordNeverExpires -AccountNeverExpires\"");
            if (add.Code != 0) throw new OpException($"建隔离账户 {account} 失败：{add.Output}");
            var group = Run("powershell.exe",
                $"-NoProfile -NonInteractive -Command \"Add-LocalGroupMember -Group 'Users' -Member '{account}'\"");
            if (group.Code != 0) throw new OpException($"把 {account} 加入 Users 失败：{group.Output}");

            existing = new IsolatedUser
            {
                AppId = appId,
                Account = account,
                Password = password,
                CreatedUtc = DateTime.UtcNow.ToString("O"),
                AppsDir = appsDir,
                HtaExe = htaExe,
            };
            Save(existing);
            Console.WriteLine($"已创建隔离账户 {account}");
        }
        else
        {
            Console.WriteLine($"隔离账户已存在：{existing.Account}");
            // 程序换了目录（每次安装复制到新的 runXXXX），记录里的路径必须跟着更新，
            // 否则守护进程会去拉上一次安装留下的旧 exe（它可能还不认识 --app-once）。
            if (!string.IsNullOrWhiteSpace(htaExe)) existing.HtaExe = htaExe;
            Save(existing);
        }

        // 应用包复制到 ProgramData：隔离账户读不到用户目录（用户目录），
        // 包留在仓库里它连清单都加载不了。
        if (!string.IsNullOrWhiteSpace(appsDir) && Directory.Exists(appsDir))
        {
            var shared = Path.Combine(Path.GetDirectoryName(Root) ?? Root, "apps");
            Run("robocopy.exe", $"\"{appsDir}\" \"{shared}\" /E /NFL /NDL /NJH /NJS /NP");
            Run("icacls.exe", $"\"{shared}\" /grant \"*S-1-5-32-545:(OI)(CI)RX\"");
            existing.AppsDir = shared;
            Save(existing);
            Console.WriteLine($"应用包已复制到 {shared}");
        }

        // 记录里是明文密码，只让 SYSTEM 与 Administrators 读
        Directory.CreateDirectory(Root);
        Run("icacls.exe", $"\"{Root}\" /inheritance:r /grant \"SYSTEM:(OI)(CI)F\" /grant \"Administrators:(OI)(CI)F\"");
        Directory.CreateDirectory(EvidenceDir);
        Run("icacls.exe", $"\"{EvidenceDir}\" /grant \"*S-1-5-32-545:(OI)(CI)M\"");
        Run("icacls.exe", $"\"{RecordPath(appId)}\" /inheritance:r /grant \"SYSTEM:F\" /grant \"Administrators:F\"");

        var exe = htaExe ?? Environment.ProcessPath ?? "hta.exe";
        var tr = $"\"{exe}\" --worker-daemon {SanitizeId(appId)}";
        var appsForTask = existing.AppsDir ?? appsDir;
        if (!string.IsNullOrWhiteSpace(appsForTask)) tr += $" --apps \"{appsForTask}\"";
        var task = Run("schtasks.exe",
            $"/Create /TN \"{TaskName(appId)}\" /SC ONSTART /RU SYSTEM /RL HIGHEST /TR \"{tr}\" /F");
        if (task.Code != 0) throw new OpException($"注册计划任务失败：{task.Output}");
        Console.WriteLine($"已注册计划任务 {TaskName(appId)}（开机以 SYSTEM 启动）");

        // 守护进程是常驻的：旧实例还在跑的话，/Run 不会起第二个，自检也就永远不会重跑。
        Run("schtasks.exe", $"/End /TN \"{TaskName(appId)}\"");
        var run = Run("schtasks.exe", $"/Run /TN \"{TaskName(appId)}\"");
        Console.WriteLine(run.Code == 0 ? "已触发一次自检" : $"触发自检失败：{run.Output}");

        var evidence = EvidencePath(appId);
        if (File.Exists(evidence)) File.Delete(evidence);
        var deadline = DateTime.UtcNow.AddSeconds(30);
        // 重定向会先建出空文件再写入，所以不能只看“文件存在”。
        var text = "";
        while (DateTime.UtcNow < deadline)
        {
            Thread.Sleep(250);
            try
            {
                if (!File.Exists(evidence)) continue;
                text = File.ReadAllText(evidence).Trim();
                if (text.Length > 0) break;
            }
            catch (IOException) { }
        }

        if (text.Length == 0)
            throw new OpException($"隔离用户自检没有产出证据内容：{evidence}（文件为空或不存在，看任务历史与事件日志）");

        Console.WriteLine("自检结果：");
        Console.WriteLine(text);
        return 0;
    }

    // ---------- SYSTEM 守护进程 ----------

    private const int LOGON32_LOGON_INTERACTIVE = 2;
    private const int LOGON32_PROVIDER_DEFAULT = 0;
    private const uint CREATE_UNICODE_ENVIRONMENT = 0x00000400;
    private const uint CREATE_NO_WINDOW = 0x08000000;
    private const uint MAXIMUM_ALLOWED = 0x02000000;
    private const uint WAIT_OBJECT_0 = 0;

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool LogonUserW(string user, string domain, string password, int type, int provider, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool DuplicateTokenEx(IntPtr existing, uint access, IntPtr attrs, int impersonation, int type, out IntPtr primary);

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool CreateProcessAsUserW(IntPtr token, string? app, string cmd, IntPtr procAttrs, IntPtr threadAttrs,
        bool inherit, uint flags, IntPtr env, string? cwd, ref STARTUPINFO si, out PROCESS_INFORMATION pi);

    [DllImport("userenv.dll", SetLastError = true)]
    private static extern bool CreateEnvironmentBlock(out IntPtr env, IntPtr token, bool inherit);

    [DllImport("userenv.dll", SetLastError = true)]
    private static extern bool DestroyEnvironmentBlock(IntPtr env);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetExitCodeProcess(IntPtr process, out uint exitCode);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr h);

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

    /// <summary>
    /// 以隔离用户启动一个进程并等它退出（守护进程用）。
    /// 调用方需要 SeAssignPrimaryTokenPrivilege / SeIncreaseQuotaPrivilege——由 SYSTEM 计划任务提供。
    /// <paramref name="interactiveDesktop"/> 只在需要 GUI 时才开：session 0 里指定 winsta0\default
    /// 会让子进程在 DLL 初始化阶段失败（0xC0000142）。
    /// </summary>
    public static int RunAsUser(IsolatedUser user, string exe, string arguments, string? workingDir, int waitMs,
        bool useEnvironmentBlock = true, bool interactiveDesktop = false)
    {
        if (!LogonUserW(user.Account, ".", user.Password, LOGON32_LOGON_INTERACTIVE, LOGON32_PROVIDER_DEFAULT, out var logon))
            throw new OpException($"隔离用户 {user.Account} 登录失败：Win32 {Marshal.GetLastWin32Error()}");

        try
        {
            if (!DuplicateTokenEx(logon, MAXIMUM_ALLOWED, IntPtr.Zero, 2 /* SecurityImpersonation */, 1 /* TokenPrimary */, out var primary))
                throw new OpException($"复制隔离用户令牌失败：Win32 {Marshal.GetLastWin32Error()}");

            try
            {
                var si = new STARTUPINFO { cb = Marshal.SizeOf<STARTUPINFO>() };
                if (interactiveDesktop) si.lpDesktop = "winsta0\\default";
                IntPtr env = IntPtr.Zero;
                if (useEnvironmentBlock) CreateEnvironmentBlock(out env, primary, false);
                try
                {
                    var cmd = $"\"{exe}\" {arguments}";
                    if (!CreateProcessAsUserW(primary, exe, cmd, IntPtr.Zero, IntPtr.Zero, false,
                            CREATE_UNICODE_ENVIRONMENT | CREATE_NO_WINDOW, env, workingDir, ref si, out var pi))
                        throw new OpException($"以隔离用户启动进程失败：Win32 {Marshal.GetLastWin32Error()}");
                    try
                    {
                        // 不能用 Process.GetProcessById(...).ExitCode：那个对象不是本进程 Start 的，
                        // 访问 ExitCode 会抛 InvalidOperationException。
                        var wait = WaitForSingleObject(pi.hProcess, (uint)Math.Max(0, waitMs));
                        if (wait != WAIT_OBJECT_0) return int.MinValue;
                        if (!GetExitCodeProcess(pi.hProcess, out var code))
                            throw new OpException($"读取子进程退出码失败：Win32 {Marshal.GetLastWin32Error()}");
                        return unchecked((int)code);
                    }
                    finally
                    {
                        CloseHandle(pi.hProcess);
                        CloseHandle(pi.hThread);
                    }
                }
                finally
                {
                    if (env != IntPtr.Zero) DestroyEnvironmentBlock(env);
                }
            }
            finally
            {
                CloseHandle(primary);
            }
        }
        finally
        {
            CloseHandle(logon);
        }
    }

    /// <summary>守护进程入口：读记录 → 以隔离用户跑一次自检命令 → 写证据文件。</summary>
    public static int DaemonSelfCheck(string appId)
    {
        try
        {
            Log(appId, "daemon 启动");
            var record = Load(appId);
            if (record is null)
            {
                Log(appId, $"找不到隔离账户记录：{RecordPath(appId)}");
                Console.Error.WriteLine($"找不到隔离账户记录：{RecordPath(appId)}");
                return 1;
            }

            var self = WindowsIdentity.GetCurrent();
            Console.WriteLine($"daemon 用户={self.Name} app={appId} 隔离账户={record.Account}");
            Log(appId, $"daemon 用户={self.Name} 隔离账户={record.Account} apps={record.AppsDir}");

            var evidence = EvidencePath(appId);
            if (File.Exists(evidence)) File.Delete(evidence);
            var exe = Path.Combine(Environment.SystemDirectory, "cmd.exe");
            var args = $"/c whoami /user > \"{evidence}\" 2>&1";
            var code = RunAsUser(record, exe, args, null, 30000);
            Log(appId, $"自检退出码={code} 证据={evidence}");
            Console.WriteLine($"子进程 exit={code} 证据文件存在={File.Exists(evidence)}");

            var text = File.Exists(evidence) ? File.ReadAllText(evidence).Trim() : "";
            if (text.Length > 0) Console.WriteLine(text);
            return code == 0 && text.Length > 0 ? 0 : 1;
        }
        catch (Exception ex)
        {
            Log(appId, "自检异常：" + ex);
            Console.Error.WriteLine("自检异常：" + ex.Message);
            return 1;
        }
    }
}