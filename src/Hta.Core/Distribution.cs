using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>安装清单里的一行：相对路径、大小、sha256。</summary>
public sealed record InstalledFile(string Path, long Size, string Sha256);

/// <summary>
/// 安装清单（<c>%LOCALAPPDATA%\hta\install.json</c>）。
/// 它不是为了「防篡改」（同用户能改）——是为了让 <c>hta install --verify</c>
/// 能回答「现在磁盘上这套 hta 还是当初装的那套吗」，以及记录装的是哪个版本、从哪来。
/// </summary>
public sealed class InstallManifest
{
    public int Schema { get; set; } = 1;
    public string Version { get; set; } = "";
    public string InstalledAt { get; set; } = "";
    public string Source { get; set; } = "";
    public string BinDir { get; set; } = "";
    public List<InstalledFile> Files { get; set; } = new();

    public const string FileName = "install.json";

    public static InstallManifest Build(string dir, string version, string source, string binDir)
    {
        var manifest = new InstallManifest
        {
            Version = version,
            InstalledAt = DateTimeOffset.Now.ToString("O"),
            Source = Path.GetFullPath(source),
            BinDir = Path.GetFullPath(binDir),
        };
        foreach (var file in Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories)
                     .OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
        {
            var rel = Path.GetRelativePath(dir, file).Replace('\\', '/');
            var info = new FileInfo(file);
            manifest.Files.Add(new InstalledFile(rel, info.Length, Distribution.Sha256(file)));
        }
        return manifest;
    }

    public void Save(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        var json = JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(path, json, new UTF8Encoding(false));
    }

    public static InstallManifest Load(string path)
    {
        if (!File.Exists(path)) throw new OpException($"没有安装清单：{path}。这套 hta 不是用 hta install 装的，或用完删掉了");
        try
        {
            var manifest = JsonSerializer.Deserialize<InstallManifest>(File.ReadAllText(path, Encoding.UTF8));
            if (manifest is null) throw new OpException($"安装清单是空的：{path}");
            return manifest;
        }
        catch (JsonException ex)
        {
            throw new OpException($"安装清单不是合法 JSON：{path}：{ex.Message}");
        }
    }
}

/// <summary>核对结果：少了、改了、多出来的各有哪些。</summary>
public sealed record VerifyResult(List<string> Missing, List<string> Modified, List<string> Extra)
{
    public bool Ok => Missing.Count == 0 && Modified.Count == 0;
}

/// <summary>安装/核对/卸载与用户 PATH 的增删。</summary>
public static class Distribution
{
    /// <summary>%LOCALAPPDATA%\hta —— 与 <see cref="HtaPaths.Root"/> 默认值相同，但这里不读 HTA_HOME：安装位置是固定的。
    /// 例外：<c>HTA_INSTALL_DIR</c> 可以整体挪走（便携安装、测试用；改它不会动到用户 PATH 之外的任何东西）。</summary>
    public static string RootDir
    {
        get
        {
            var overridden = Environment.GetEnvironmentVariable("HTA_INSTALL_DIR");
            return string.IsNullOrWhiteSpace(overridden)
                ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "hta")
                : Path.GetFullPath(HtaPaths.Expand(overridden));
        }
    }

    public static string BinDir => Path.Combine(RootDir, "app");
    public static string ManifestPath => Path.Combine(RootDir, InstallManifest.FileName);

    public static string Sha256(string file)
    {
        using var stream = File.OpenRead(file);
        return Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
    }

    // ---------- PATH（纯函数，便于单测） ----------

    public static bool PathContains(string? current, string dir)
    {
        if (string.IsNullOrWhiteSpace(current)) return false;
        var target = Path.TrimEndingDirectorySeparator(Path.GetFullPath(dir));
        return SplitPath(current).Any(entry =>
            string.Equals(Path.TrimEndingDirectorySeparator(entry), target, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>把 dir 追加到 PATH 末尾；已有（大小写/尾分隔符不同也算）就原样返回。</summary>
    public static string MergePath(string? current, string dir)
    {
        if (PathContains(current, dir)) return current ?? "";
        var trimmed = (current ?? "").TrimEnd(';');
        return trimmed.Length == 0 ? dir : trimmed + ";" + dir;
    }

    /// <summary>从 PATH 里去掉 dir（可能多处），保留其余顺序。</summary>
    public static string RemovePath(string? current, string dir)
    {
        if (string.IsNullOrWhiteSpace(current)) return "";
        var target = Path.TrimEndingDirectorySeparator(Path.GetFullPath(dir));
        var kept = SplitPath(current)
            .Where(entry => !string.Equals(Path.TrimEndingDirectorySeparator(entry), target, StringComparison.OrdinalIgnoreCase));
        return string.Join(";", kept);
    }

    private static IEnumerable<string> SplitPath(string current) =>
        current.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

    /// <summary>
    /// 写完用户 PATH 后通知一下系统：Explorer/开始菜单新拉起的进程会拿到新环境。
    /// 广播只是尽力而为——已经在跑的终端（包括 Windows Terminal 里新开的标签页）仍用旧环境，
    /// 必须整个退出终端再开。调用失败不抛：PATH 已经写进注册表了，重启也会生效。
    /// </summary>
    public static void BroadcastEnvironmentChange()
    {
        try
        {
            SendMessageTimeout(new IntPtr(0xFFFF /* HWND_BROADCAST */), 0x001A /* WM_SETTINGCHANGE */,
                IntPtr.Zero, "Environment", 0x0002 /* SMTO_ABORTIFHUNG */, 1000, out _);
        }
        catch
        {
            // 广播失败不影响安装结果
        }
    }

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint msg, IntPtr wParam, string lParam,
        uint flags, uint timeout, out IntPtr result);

    // ---------- 安装 ----------

    /// <summary>
    /// 把 <paramref name="source"/> 目录整份复制到 <see cref="BinDir"/>。
    /// 同大小同哈希的文件跳过（升级时少写很多字节，也少踩「exe 被占用」）。
    /// </summary>
    public static InstallManifest Install(string source, string version, bool updatePath, Action<string>? log = null)
    {
        var src = Path.GetFullPath(HtaPaths.Expand(source));
        if (!Directory.Exists(src)) throw new OpException($"找不到要安装的目录：{src}");
        if (!File.Exists(Path.Combine(src, "hta.dll")) && !File.Exists(Path.Combine(src, "hta.exe")))
            throw new OpException($"{src} 里没有 hta.dll / hta.exe——先跑 scripts\\publish.ps1 生成发布目录");

        try { Directory.CreateDirectory(BinDir); }
        catch (UnauthorizedAccessException ex)
        {
            throw new OpException($"没有权限创建安装目录 {BinDir}（{ex.Message}）——换一个有写权限的终端重跑");
        }
        var copied = 0;
        var skipped = 0;
        var locked = new List<string>();
        var denied = new List<string>();
        foreach (var file in Directory.EnumerateFiles(src, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(src, file);
            var target = Path.Combine(BinDir, rel);
            try
            {
                var targetInfo = new FileInfo(target);
                if (targetInfo.Exists && targetInfo.Length == new FileInfo(file).Length
                    && string.Equals(Sha256(file), Sha256(target), StringComparison.OrdinalIgnoreCase))
                {
                    skipped++;
                    continue;
                }
                Directory.CreateDirectory(Path.GetDirectoryName(target)!);
                File.Copy(file, target, overwrite: true);
                copied++;
            }
            catch (UnauthorizedAccessException ex)
            {
                denied.Add($"{rel}：{ex.Message}");
            }
            catch (IOException ex)
            {
                locked.Add($"{rel}：{ex.Message}");
            }
        }

        if (locked.Count > 0)
            throw new OpException($"有 {locked.Count} 个文件正被占用、没复制成功（先关掉正在跑的 hta 和 Office 窗口再装）："
                + string.Join("；", locked.Take(5)) + (locked.Count > 5 ? " …" : ""));
        if (denied.Count > 0)
            throw new OpException($"没有权限写 {BinDir}（{denied.Count} 个文件）——安装目录属于当前用户，"
                + "通常是被安全软件/受限账户挡了，换一个有写权限的终端重跑："
                + string.Join("；", denied.Take(5)) + (denied.Count > 5 ? " …" : ""));

        var manifest = InstallManifest.Build(BinDir, version, src, BinDir);
        manifest.Save(ManifestPath);
        log?.Invoke($"已安装 {manifest.Files.Count} 个文件到 {BinDir}（复制 {copied}，未变 {skipped}）");

        if (updatePath)
        {
            var current = Environment.GetEnvironmentVariable("Path", EnvironmentVariableTarget.User);
            var merged = MergePath(current, BinDir);
            if (merged != (current ?? ""))
            {
                Environment.SetEnvironmentVariable("Path", merged, EnvironmentVariableTarget.User);
                BroadcastEnvironmentChange();
                log?.Invoke($"已把 {BinDir} 加到用户 PATH（已经开着的终端看不到，要退出终端重开）");
            }
            else log?.Invoke($"{BinDir} 已经在用户 PATH 里");
        }
        else log?.Invoke("跳过 PATH（--no-path）；要用 hta 就自己把该目录加进 PATH 或写全路径");
        return manifest;
    }

    public static VerifyResult Verify(InstallManifest manifest)
    {
        var missing = new List<string>();
        var modified = new List<string>();
        foreach (var entry in manifest.Files)
        {
            var path = Path.Combine(manifest.BinDir, entry.Path.Replace('/', Path.DirectorySeparatorChar));
            var info = new FileInfo(path);
            if (!info.Exists) { missing.Add(entry.Path); continue; }
            if (info.Length != entry.Size
                || !string.Equals(Sha256(path), entry.Sha256, StringComparison.OrdinalIgnoreCase))
                modified.Add(entry.Path);
        }

        var known = manifest.Files.Select(f => f.Path).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var extra = Directory.Exists(manifest.BinDir)
            ? Directory.EnumerateFiles(manifest.BinDir, "*", SearchOption.AllDirectories)
                .Select(f => Path.GetRelativePath(manifest.BinDir, f).Replace('\\', '/'))
                .Where(rel => !known.Contains(rel))
                .OrderBy(rel => rel, StringComparer.OrdinalIgnoreCase)
                .ToList()
            : new List<string>();
        return new VerifyResult(missing, modified, extra);
    }

    /// <summary>删 bin 与清单；<paramref name="purge"/> 为真时连状态（apps/keys/audit/token）一起删。</summary>
    public static (bool PathChanged, string Removed) Uninstall(bool purge, Action<string>? warn = null)
    {
        var current = Environment.GetEnvironmentVariable("Path", EnvironmentVariableTarget.User);
        var cleaned = RemovePath(current, BinDir);
        var changed = cleaned != (current ?? "");
        if (changed)
        {
            Environment.SetEnvironmentVariable("Path", cleaned, EnvironmentVariableTarget.User);
            BroadcastEnvironmentChange();
        }

        if (Directory.Exists(BinDir)) Directory.Delete(BinDir, recursive: true);
        if (File.Exists(ManifestPath)) File.Delete(ManifestPath);

        if (!purge) return (changed, BinDir);

        if (Directory.Exists(RootDir))
        {
            try { Directory.Delete(RootDir, recursive: true); }
            catch (Exception ex) { warn?.Invoke($"状态目录没删干净：{RootDir}（{ex.Message}）；关掉占用的程序后再删一次"); }
        }
        return (changed, RootDir);
    }
}
