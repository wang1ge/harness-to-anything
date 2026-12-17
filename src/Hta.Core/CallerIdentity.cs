using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Win32.SafeHandles;

namespace Hta.Core;

/// <summary>
/// 一条管道连接的调用方是谁、它的程序有没有可验证的 Authenticode 签名。
///
/// 为什么需要：命名管道用的是<b>共享 token</b>——同一个用户下任何进程，只要读到
/// <c>%LOCALAPPDATA%\hta\token</c>（或 clients.json 里发给它的 token）就能驱动桌面应用。
/// token 回答不了「是谁在读」，操作系统的进程身份可以：管道这一端能拿到对端 pid，
/// 再顺着 pid 拿到映像路径和它的签名。
///
/// 默认不拦（<c>callerCheck=off</c>）：本机自己写的脚本、dotnet 直接跑的 dll 往往没签名，
/// 一上来就 require 会把正常用法打死。三档：
/// <list type="bullet">
/// <item><c>off</c> 不查（默认，行为和以前一样）</item>
/// <item><c>warn</c> 查并写 serve.log，但仍然放行</item>
/// <item><c>require</c> 没有可验证签名的调用方直接拒（错误里带 pid 和映像路径，便于排查）</item>
/// </list>
/// </summary>
public sealed class CallerIdentity
{
    public int Pid { get; init; }

    /// <summary>对端的可执行文件路径；拿不到（已退出、受保护进程）时为 null。</summary>
    public string? ImagePath { get; init; }

    /// <summary>
    /// WinVerifyTrust 返回成功：文件里带着可验证的 Authenticode 签名。
    /// 注意只认<b>嵌在文件里</b>的签名（PE 安全目录）；靠系统 catalog 签名的系统文件
    /// （<c>powershell.exe</c>、<c>notepad.exe</c> 这类）这里会判成没签名——它们本来也没有
    /// 「这个程序自己的签名」，作为调用方白名单的判据更不该算过。
    /// </summary>
    public bool Signed { get; init; }

    /// <summary>签名证书的 Subject（仅用于展示；不能当作白名单，见 <see cref="Thumbprint"/>）。</summary>
    public string? Subject { get; init; }

    public string? Thumbprint { get; init; }

    /// <summary>拿身份或验签失败的原因（拿不到路径 / 没签名 / 证书不受信 …）。</summary>
    public string? Error { get; init; }

    public string Describe()
    {
        var path = ImagePath is { Length: > 0 } ? ImagePath : "（拿不到映像路径）";
        var sign = Signed
            ? $"签名可验证：{Subject ?? "（证书主题未知）"}"
            : $"无有效签名：{Error ?? "未知原因"}";
        return $"pid={Pid} {path}（{sign}）";
    }

    /// <summary>从一条已经连上的命名管道取对端身份。</summary>
    public static CallerIdentity ForPipe(SafePipeHandle pipe)
    {
        if (!GetNamedPipeClientProcessId(pipe, out var pid))
            return new CallerIdentity { Pid = 0, Error = $"取不到管道对端 pid：{Win32( Marshal.GetLastWin32Error() )}" };

        return ForProcess((int)pid);
    }

    /// <summary>按 pid 取身份并验签。拿不到路径也返回对象（<see cref="Error"/> 里写原因）。</summary>
    public static CallerIdentity ForProcess(int pid)
    {
        var path = TryImagePath(pid);
        if (path is null)
            return new CallerIdentity { Pid = pid, Error = "拿不到进程映像路径（进程已退出，或受保护进程）" };

        var verified = Verify(path);
        return new CallerIdentity
        {
            Pid = pid,
            ImagePath = verified.ImagePath,
            Signed = verified.Signed,
            Subject = verified.Subject,
            Thumbprint = verified.Thumbprint,
            Error = verified.Error,
        };
    }

    /// <summary>给一个文件路径验签，返回带身份信息的结果（pid 留着给调用方填）。</summary>
    public static CallerIdentity Verify(string path)
    {
        string? subject = null, thumbprint = null;
        try
        {
            // 只用于展示：CreateFromSignedFile 不验证证书链，验签结论一律以 WinVerifyTrust 为准。
            using var cert = X509Certificate.CreateFromSignedFile(path);
            subject = cert.Subject;
            thumbprint = cert.GetCertHashString();
        }
        catch
        {
            // 没签名时这里就会抛；留给 WinVerifyTrust 给出准确错误码
        }

        var result = WinVerify(path);
        return new CallerIdentity
        {
            ImagePath = path,
            Signed = result == 0,
            Subject = subject,
            Thumbprint = thumbprint,
            Error = result == 0 ? null : $"WinVerifyTrust 0x{result:X8}：{TrustError(result)}",
        };
    }

    private static string? TryImagePath(int pid)
    {
        if (pid <= 0) return null;
        var h = OpenProcess(ProcessQueryLimitedInformation, false, pid);
        if (h == IntPtr.Zero) return null;
        try
        {
            var buffer = new char[1024];
            var size = buffer.Length;
            return QueryFullProcessImageName(h, 0, buffer, ref size)
                ? new string(buffer, 0, size)
                : null;
        }
        finally
        {
            CloseHandle(h);
        }
    }

    private static string TrustError(int code) => code switch
    {
        unchecked((int)0x800B0100) => "TRUST_E_NOSIGNATURE（文件没有 Authenticode 签名）",
        unchecked((int)0x800B0109) => "CERT_E_UNTRUSTEDROOT（证书链的根不受本机信任）",
        unchecked((int)0x800B0101) => "CERT_E_EXPIRED（签名证书已过期）",
        unchecked((int)0x800B0111) => "TRUST_E_EXPLICIT_DISTRUST（被显式吊销/不信任）",
        unchecked((int)0x80096010) => "TRUST_E_BAD_DIGEST（文件签名后又被改过）",
        unchecked((int)0x800B0003) => "TRUST_E_SUBJECT_FORM_UNKNOWN（信任提供者不认识这个文件类型；纯文本/脚本就是这条）",
        _ => "见 https://learn.microsoft.com/windows/win32/api/wintrust/（codes 是 HRESULT）",
    };

    private static string Win32(int code) => new Win32Exception(code).Message;

    // ---------- Win32 ----------

    private const int ProcessQueryLimitedInformation = 0x1000;

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetNamedPipeClientProcessId(SafePipeHandle pipe, out uint pid);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr OpenProcess(int access, bool inherit, int pid);

    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern bool QueryFullProcessImageName(IntPtr process, int flags, char[] name, ref int size);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);

    // WinVerifyTrust：不带 WTD_REVOKE_* 就是"不联网吊销检查"，内网/离线机器上也能用。
    // 也不用 WTD_CACHE_ONLY_URL_RETRIEVAL——那会让首次验签在无网时直接失败。
    private const uint WtdUiNone = 2;
    private const uint WtdRevokeNone = 0;
    private const uint WtdChoiceFile = 1;
    private const uint WtdStateActionVerify = 1;
    private const uint WtdStateActionClose = 2;

    private static readonly Guid ActionGenericVerifyV2 = new("00AAC56B-CD44-11d0-8CC2-00C04FC295EE");

    [StructLayout(LayoutKind.Sequential)]
    private struct WinTrustFileInfo
    {
        public uint StructSize;
        public IntPtr FilePath;
        public IntPtr FileHandle;
        public IntPtr KnownSubject;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct WinTrustData
    {
        public uint StructSize;
        public IntPtr PolicyCallbackData;
        public IntPtr SipClientData;
        public uint UiChoice;
        public uint RevocationChecks;
        public uint UnionChoice;
        public IntPtr File;
        public uint StateAction;
        public IntPtr StateData;
        public IntPtr UrlReference;
        public uint ProvFlags;
        public uint UIContext;
        public IntPtr SignatureSettings;
    }

    [DllImport("wintrust.dll", PreserveSig = true, SetLastError = false)]
    private static extern int WinVerifyTrust(IntPtr hwnd, [MarshalAs(UnmanagedType.LPStruct)] Guid action, IntPtr data);

    private static int WinVerify(string path)
    {
        var file = new WinTrustFileInfo
        {
            StructSize = (uint)Marshal.SizeOf<WinTrustFileInfo>(),
            FilePath = Marshal.StringToHGlobalUni(path),
        };

        var data = new WinTrustData
        {
            StructSize = (uint)Marshal.SizeOf<WinTrustData>(),
            UiChoice = WtdUiNone,
            RevocationChecks = WtdRevokeNone,
            UnionChoice = WtdChoiceFile,
            File = Marshal.AllocHGlobal(Marshal.SizeOf<WinTrustFileInfo>()),
            StateAction = WtdStateActionVerify,
        };

        // WINTRUST_DATA 从头到尾只用这一份：StateData 由信任提供者写回来，
        // 收尾的 WTD_STATEACTION_CLOSE 必须拿同一份才关得掉它自己的状态。
        var pData = Marshal.AllocHGlobal(Marshal.SizeOf<WinTrustData>());
        try
        {
            Marshal.StructureToPtr(file, data.File, false);
            Marshal.StructureToPtr(data, pData, false);
            var result = WinVerifyTrust(IntPtr.Zero, ActionGenericVerifyV2, pData);
            return result;
        }
        finally
        {
            try
            {
                data = Marshal.PtrToStructure<WinTrustData>(pData);
                data.StateAction = WtdStateActionClose;
                Marshal.StructureToPtr(data, pData, false);
                WinVerifyTrust(IntPtr.Zero, ActionGenericVerifyV2, pData);
            }
            catch
            {
                // 收尾失败不影响结论
            }

            Marshal.FreeHGlobal(pData);
            Marshal.FreeHGlobal(data.File);
            Marshal.FreeHGlobal(file.FilePath);
        }
    }
}

/// <summary>callerCheck 三档的判定。抽成纯函数，单测不用真去连一条管道。</summary>
public static class CallerCheck
{
    public static readonly string[] Modes = { "off", "warn", "require" };

    /// <summary>规范化用户输入；不认识就抛（拼错了不能静默变成 off，那是安全开关）。</summary>
    public static string Normalize(string? raw)
    {
        var mode = (raw ?? "").Trim().ToLowerInvariant();
        if (mode.Length == 0) return "off";
        if (mode is "0" or "false" or "no") return "off";
        if (mode is "1" or "true" or "yes") return "warn";
        if (Modes.Contains(mode)) return mode;
        throw new OpException($"不认识的 callerCheck 档位「{raw}」；可用：{string.Join(" / ", Modes)}");
    }

    /// <summary>返回 null 表示放行；返回文字表示拒绝（会作为错误回给调用方）。</summary>
    public static string? Reject(string mode, CallerIdentity caller) =>
        mode == "require" && !caller.Signed
            ? $"调用方没有可验证的 Authenticode 签名，被 policy 拒了：{caller.Describe()}。" +
              "确需放行就把它签名、或把 callerCheck 改成 warn（只记日志）"
            : null;
}
