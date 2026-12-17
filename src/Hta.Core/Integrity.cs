using System.Runtime.InteropServices;
using System.Security.Principal;

namespace Hta.Core;

/// <summary>
/// 当前进程的完整性级别。
/// 沙箱里跑出来的 hta 是 Low：它既写不进普通目录，也驱动不了 Excel
/// （Excel 会被降权、进受保护的视图、几十秒不出窗口）。
/// 这种环境不可能靠重试变好，所以要在最早的地方说清楚，而不是让用户等 90 秒。
/// </summary>
public static class Integrity
{
    private const uint TokenQuery = 0x0008;
    private const int TokenIntegrityLevel = 25;

    public static string Current() => NameOf(Rid());

    /// <summary>带 RID 的一行，拼进错误消息里，省得再猜「到底是不是低完整性」。</summary>
    public static string Detail() => $"{NameOf(Rid())}（0x{Rid():X}）";

    public static bool IsLow() => Rid() < 0x2000;

    /// <summary>一句人话，直接拼进错误消息里。</summary>
    public static string Hint() => IsLow()
        ? "（当前 hta 进程是低完整性/沙箱环境：写不了普通目录，也驱动不了 Excel。请在普通 PowerShell 里运行 hta，不要用受限终端）"
        : string.Empty;

    private static int Rid()
    {
        IntPtr token = IntPtr.Zero;
        IntPtr buffer = IntPtr.Zero;
        try
        {
            if (!OpenProcessToken(GetCurrentProcess(), TokenQuery, out token)) return 0x2000;

            GetTokenInformation(token, TokenIntegrityLevel, IntPtr.Zero, 0, out var size);
            if (size <= 0) return 0x2000;

            buffer = Marshal.AllocHGlobal((int)size);
            if (!GetTokenInformation(token, TokenIntegrityLevel, buffer, size, out _)) return 0x2000;

            // TOKEN_MANDATORY_LABEL { SID_AND_ATTRIBUTES { PSID Sid; DWORD Attributes; } }
            var sid = Marshal.ReadIntPtr(buffer);
            if (sid == IntPtr.Zero) return 0x2000;
            var count = GetSidSubAuthorityCount(sid);
            if (count == IntPtr.Zero) return 0x2000;
            var n = (int)Marshal.ReadByte(count) - 1;
            if (n < 0) return 0x2000;
            return Marshal.ReadInt32(GetSidSubAuthority(sid, (uint)n));
        }
        catch
        {
            return 0x2000;
        }
        finally
        {
            if (buffer != IntPtr.Zero) Marshal.FreeHGlobal(buffer);
            if (token != IntPtr.Zero) CloseHandle(token);
        }
    }

    private static string NameOf(int rid) => rid switch
    {
        0x0000 => "Untrusted",
        0x1000 => "Low（沙箱/受限）",
        0x2000 => "Medium（普通用户）",
        0x3000 => "High（管理员）",
        0x4000 => "System",
        _ => $"未知(0x{rid:X})",
    };

    [DllImport("kernel32.dll")]
    private static extern IntPtr GetCurrentProcess();

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern bool GetTokenInformation(IntPtr token, int infoClass, IntPtr buffer, uint length, out uint needed);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern IntPtr GetSidSubAuthority(IntPtr sid, uint index);

    [DllImport("advapi32.dll", SetLastError = true)]
    private static extern IntPtr GetSidSubAuthorityCount(IntPtr sid);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr handle);
}