using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Principal;
using System.Text;

namespace Hta.Core;

/// <summary>
/// 私钥落盘的保护。签名私钥给了谁，谁就能签发「你信任的包」，
/// 所以默认用 Windows DPAPI（当前用户作用域）加密，而不是明文 PKCS#8。
///
/// 取舍：
/// - DPAPI 只保护「别的账户/别的机器」：同一用户下的进程仍能解（恶意进程本来就能
///   注入本进程）。它挡住的是备份、同步盘、误发文件、共用机器这四类常见泄露。
/// - 旧格式（明文 base64）继续能读，方便已有密钥迁移；新写入一律加密。
/// - 想跨机搬私钥，必须用 <c>--plain</c> 明确降低保护（会打印警告）。
/// </summary>
public static class KeyVault
{
    /// <summary>加密后的私钥文件以这行前缀开头；没有前缀的按旧明文处理。</summary>
    public const string Prefix = "hta-dpapi-v1:";

    public static bool IsProtected(string content) => content.TrimStart().StartsWith(Prefix, StringComparison.Ordinal);

    /// <summary>把 PKCS#8 base64 加密成可落盘的文本（带前缀）。</summary>
    public static string Protect(string pkcs8Base64)
    {
        if (string.IsNullOrWhiteSpace(pkcs8Base64)) throw new OpException("私钥内容是空的");
        var plain = Encoding.UTF8.GetBytes(pkcs8Base64.Trim());
        var blob = Dpapi.Protect(plain);
        return Prefix + Convert.ToBase64String(blob);
    }

    /// <summary>读回落盘的文本；旧明文原样返回。</summary>
    public static string Unprotect(string content)
    {
        var text = content.Trim();
        if (!text.StartsWith(Prefix, StringComparison.Ordinal)) return text;
        byte[] blob;
        try { blob = Convert.FromBase64String(text.Substring(Prefix.Length)); }
        catch (FormatException ex) { throw new OpException($"私钥文件损坏（{Prefix} 之后不是合法 base64）：{ex.Message}"); }

        byte[] plain;
        try { plain = Dpapi.Unprotect(blob); }
        catch (CryptographicException ex)
        {
            throw new OpException($"私钥解密失败：{ex.Message}。DPAPI 密钥绑定当前用户，"
                + "换用户或换机器都解不开——把 .pk8 拷回来不算迁移，要么在那边重新 keygen，要么用 --plain 导出明文再导入");
        }
        return Encoding.UTF8.GetString(plain).Trim();
    }

    /// <summary>写私钥文件；<paramref name="protect"/> 为假时写旧明文格式。</summary>
    public static void Save(string path, string pkcs8Base64, bool protect = true, Action<string>? warn = null)
    {
        var dir = Path.GetDirectoryName(Path.GetFullPath(path))!;
        Directory.CreateDirectory(dir);
        var content = protect ? Protect(pkcs8Base64) : pkcs8Base64.Trim();
        File.WriteAllText(path, content, new UTF8Encoding(false));
        RestrictToCurrentUser(dir, warn);
    }

    public static string Load(string path)
    {
        if (!File.Exists(path)) throw new OpException($"找不到私钥 {path}。先跑 hta pack keygen");
        return Unprotect(File.ReadAllText(path, Encoding.UTF8));
    }

    /// <summary>
    /// 把目录收紧成「只有当前用户能读」：去掉继承、只留一个 F。
    /// 失败只当警告——受限环境（沙箱、只读盘）里 icacls 会拒绝，加密本身还在。
    /// </summary>
    public static bool RestrictToCurrentUser(string dir, Action<string>? warn = null)
    {
        try
        {
            var account = WindowsIdentity.GetCurrent().Name;
            var args = $"\"{Path.TrimEndingDirectorySeparator(Path.GetFullPath(dir))}\" /inheritance:r /grant:r \"{account}:(OI)(CI)F\"";
            var psi = new System.Diagnostics.ProcessStartInfo("icacls.exe", args)
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
            };
            using var p = System.Diagnostics.Process.Start(psi)!;
            p.StandardOutput.ReadToEnd();
            p.StandardError.ReadToEnd();
            p.WaitForExit();
            if (p.ExitCode == 0) return true;
            // 不解码 icacls 的 stderr：它按 OEM 代码页输出，在受限环境里解出来是乱码。
            // 给出可直接复制的补救命令更有用。
            warn?.Invoke($"目录权限没收紧（icacls 退出码 {p.ExitCode}）；私钥仍是 DPAPI 加密的，"
                + $"但同机其他账户可能读得到目录。想连目录也收住，用普通权限的 PowerShell 跑一次："
                + $"icacls \"{Path.GetFullPath(dir)}\" /inheritance:r /grant:r \"{account}:(OI)(CI)F\"");
            return false;
        }
        catch (Exception ex)
        {
            warn?.Invoke($"目录权限没收紧：{ex.Message}");
            return false;
        }
    }

    /// <summary>Windows DPAPI 的最小封装（当前用户作用域，不弹 UI）。</summary>
    private static class Dpapi
    {
        private const int CryptprotectUiForbidden = 0x1;

        [StructLayout(LayoutKind.Sequential)]
        private struct DataBlob
        {
            public int cbData;
            public IntPtr pbData;
        }

        [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CryptProtectData(ref DataBlob dataIn, string? description, IntPtr entropy,
            IntPtr reserved, IntPtr prompt, int flags, out DataBlob dataOut);

        [DllImport("crypt32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool CryptUnprotectData(ref DataBlob dataIn, IntPtr description, IntPtr entropy,
            IntPtr reserved, IntPtr prompt, int flags, out DataBlob dataOut);

        [DllImport("kernel32.dll")]
        private static extern IntPtr LocalFree(IntPtr hMem);

        internal static byte[] Protect(byte[] plain)
        {
            var input = new DataBlob { cbData = plain.Length, pbData = Marshal.AllocHGlobal(plain.Length) };
            try
            {
                Marshal.Copy(plain, 0, input.pbData, plain.Length);
                if (!CryptProtectData(ref input, "hta pack signing key", IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
                        CryptprotectUiForbidden, out var output))
                    throw new CryptographicException($"CryptProtectData 失败（{Marshal.GetLastWin32Error()}）");
                try { return Take(output); }
                finally { LocalFree(output.pbData); }
            }
            finally { Marshal.FreeHGlobal(input.pbData); }
        }

        internal static byte[] Unprotect(byte[] blob)
        {
            var input = new DataBlob { cbData = blob.Length, pbData = Marshal.AllocHGlobal(blob.Length) };
            try
            {
                Marshal.Copy(blob, 0, input.pbData, blob.Length);
                if (!CryptUnprotectData(ref input, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero,
                        CryptprotectUiForbidden, out var output))
                    throw new CryptographicException($"CryptUnprotectData 失败（{Marshal.GetLastWin32Error()}）");
                try { return Take(output); }
                finally { LocalFree(output.pbData); }
            }
            finally { Marshal.FreeHGlobal(input.pbData); }
        }

        private static byte[] Take(DataBlob blob)
        {
            var bytes = new byte[blob.cbData];
            Marshal.Copy(blob.pbData, bytes, 0, blob.cbData);
            return bytes;
        }
    }
}
