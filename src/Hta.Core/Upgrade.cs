using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>升级源里的一份发布说明（<c>release.json</c>）。</summary>
public sealed class ReleaseInfo
{
    public int Schema { get; set; } = 1;

    /// <summary>固定写 <c>hta</c>，防止把别的项目的发布目录接进来。</summary>
    public string Product { get; set; } = "hta";

    /// <summary>版本号（<c>1.2.3</c>，可带 <c>-beta.1</c> 后缀；比较时只比数字段）。</summary>
    public string Version { get; set; } = "";

    /// <summary>升级包文件名（zip），相对发布目录或同 URL 目录。</summary>
    public string File { get; set; } = "";

    public string Sha256 { get; set; } = "";
    public long Size { get; set; }
    public string ReleasedAt { get; set; } = "";
    public string Notes { get; set; } = "";

    /// <summary>低于这个版本的安装不允许直接跳上来（结构变化太大的时候用）。空表示不限制。</summary>
    public string? MinVersion { get; set; }

    public const string FileName = "release.json";

    /// <summary>签名包住的是 release.json 的<b>原始字节</b>，不是重新序列化的结果——改了说明就验不过。</summary>
    public static byte[] SigningPayload(string releaseJsonText) => Encoding.UTF8.GetBytes(releaseJsonText);

    public static ReleaseInfo Parse(string text, string source)
    {
        ReleaseInfo? info;
        try { info = JsonSerializer.Deserialize<ReleaseInfo>(text, Wire.Json); }
        catch (JsonException ex) { throw new OpException($"发布说明不是合法 JSON（{source}）：{ex.Message}"); }
        if (info is null) throw new OpException($"发布说明是空的：{source}");
        if (!string.Equals(info.Product, "hta", StringComparison.OrdinalIgnoreCase))
            throw new OpException($"这份发布说明是给「{info.Product}」的，不是 hta 的：{source}");
        if (string.IsNullOrWhiteSpace(info.Version)) throw new OpException($"发布说明没写版本号：{source}");
        if (string.IsNullOrWhiteSpace(info.File)) throw new OpException($"发布说明没写升级包文件名：{source}");
        if (string.IsNullOrWhiteSpace(info.Sha256) || info.Sha256.Length != 64)
            throw new OpException($"发布说明里的 sha256 不对（要 64 位十六进制）：{source}");
        return info;
    }

    /// <summary>版本比较：只比前四段数字，缺的段按 0 补；返回 -1/0/1。认不出的按字符串比。</summary>
    public static int Compare(string? left, string? right)
    {
        var a = NumericParts(left);
        var b = NumericParts(right);
        if (a is not null && b is not null)
        {
            for (var i = 0; i < Math.Max(a.Length, b.Length); i++)
            {
                var x = i < a.Length ? a[i] : 0;
                var y = i < b.Length ? b[i] : 0;
                if (x != y) return x < y ? -1 : 1;
            }
            // 数字段相同：正式版（无后缀）比预发布版新
            var preA = PreRelease(left);
            var preB = PreRelease(right);
            if (preA is null && preB is not null) return 1;
            if (preA is not null && preB is null) return -1;
            return string.CompareOrdinal(preA ?? "", preB ?? "");
        }
        return string.CompareOrdinal(left ?? "", right ?? "");
    }

    private static int[]? NumericParts(string? version)
    {
        if (string.IsNullOrWhiteSpace(version)) return null;
        var core = version.Trim().Split('-', 2)[0].Split('+', 2)[0];
        var parts = core.Split('.');
        var numbers = new int[parts.Length];
        for (var i = 0; i < parts.Length; i++)
        {
            if (!int.TryParse(parts[i], out var n) || n < 0) return null;
            numbers[i] = n;
        }
        return numbers;
    }

    private static string? PreRelease(string? version)
    {
        var text = (version ?? "").Trim();
        var dash = text.IndexOf('-');
        return dash < 0 ? null : text[(dash + 1)..].Split('+')[0];
    }
}

/// <summary>一次升级能查出/能做出来的结果，CLI 只负责打印。</summary>
public sealed record UpgradeCheck(string CurrentVersion, ReleaseInfo Release, bool Newer);

/// <summary>
/// 在线升级（H 组尾项）：从一个「发布目录」取新版本，验签、校验摘要、解包、替换安装目录。
/// </summary>
/// <remarks>
/// 发布目录可以是一个本地目录，也可以是 http(s) 目录，里面只要两样东西：
/// <c>release.json</c>（版本、包名、sha256、大小）和那个 zip（解包后就是 <c>hta install --source</c> 认的形状）。
/// <c>release.json.sig</c> 是 base64 的 ECDSA P-256 签名，签的是 release.json 的原始字节；
/// 校验用与应用包同一份「受信任公钥」列表（<c>hta pack trust</c> 加进来的那批），
/// 出厂就不带任何公钥——本地试装用 <c>--allow-unsigned</c> 显式放行。
/// </remarks>
public sealed class Upgrade
{
    public const string SignatureFileName = "release.json.sig";
    public const string DefaultFeedEnvironment = "HTA_UPDATE_FEED";

    /// <summary>升级用临时目录（同一个会话里复用，结束时删）。</summary>
    public static string TempRoot => Path.Combine(Path.GetTempPath(), "hta-upgrade");

    /// <summary>发布目录的地址：参数优先，其次环境变量 <c>HTA_UPDATE_FEED</c>。</summary>
    public static string ResolveFeed(string? from)
    {
        var feed = (from ?? Environment.GetEnvironmentVariable(DefaultFeedEnvironment) ?? "").Trim();
        if (feed.Length == 0)
            throw new OpException($"没给升级源：用 --from <目录|http地址>，或设环境变量 {DefaultFeedEnvironment}");
        return feed;
    }

    /// <summary>
    /// 读发布说明并验签。返回说明与「发布目录基址」（本地是绝对路径，远端是带 / 的 URL 前缀）。
    /// </summary>
    public static (ReleaseInfo Info, string BaseDir) LoadRelease(string feed, bool allowUnsigned = false)
    {
        var text = feed.Trim();
        string json;
        string baseDir;
        if (IsHttp(text))
        {
            var uri = new Uri(text.EndsWith('/') ? text + ReleaseInfo.FileName : text.TrimEnd('/') + "/" + ReleaseInfo.FileName);
            baseDir = text.TrimEnd('/') + "/";
            json = Http.Get(uri);
            var sig = TryGetText(baseDir + SignatureFileName);
            VerifyOrWarn(json, sig, allowUnsigned, feed);
        }
        else
        {
            var path = Path.GetFullPath(HtaPaths.Expand(text));
            baseDir = Directory.Exists(path) ? path : Path.GetDirectoryName(path)!;
            var file = Directory.Exists(path) ? Path.Combine(path, ReleaseInfo.FileName) : path;
            if (!File.Exists(file)) throw new OpException($"发布目录里没有 {ReleaseInfo.FileName}：{file}");
            json = File.ReadAllText(file, Encoding.UTF8);
            var sigFile = Path.Combine(baseDir, SignatureFileName);
            var sig = File.Exists(sigFile) ? File.ReadAllText(sigFile, Encoding.UTF8) : null;
            VerifyOrWarn(json, sig, allowUnsigned, file);
        }
        return (ReleaseInfo.Parse(json, feed), baseDir);
    }

    private static bool IsHttp(string text) =>
        text.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
        text.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

    private static string? TryGetText(string url)
    {
        try { return Http.Get(new Uri(url)); }
        catch { return null; }
    }

    /// <summary>验签；没有签名时只看 allowUnsigned。抛 <see cref="OpException"/> 带可操作的提示。</summary>
    public static void VerifyOrWarn(string json, string? signatureBase64, bool allowUnsigned, string source,
        List<System.Security.Cryptography.ECDsa>? keys = null)
    {
        if (string.IsNullOrWhiteSpace(signatureBase64))
        {
            if (allowUnsigned) return;
            throw new OpException($"{ReleaseInfo.FileName} 没有签名（缺 {SignatureFileName}）：{source}。" +
                                  "生产环境的升级源必须签名；本地试装可以加 --allow-unsigned");
        }

        List<System.Security.Cryptography.ECDsa> trusted = keys ?? PackSignature.LoadTrusted(out _);
        if (trusted.Count == 0)
        {
            if (allowUnsigned) return;
            throw new OpException("没有可用的受信任公钥，升级源没法验签。先 hta pack trust <公钥>，" +
                                  "或本地试装加 --allow-unsigned");
        }

        var payload = ReleaseInfo.SigningPayload(json);
        byte[] sig;
        try { sig = Convert.FromBase64String(signatureBase64.Trim()); }
        catch (FormatException) { throw new OpException($"{SignatureFileName} 不是合法 base64：{source}"); }

        foreach (var key in trusted)
        {
            try
            {
                if (key.VerifyData(payload, sig, HashAlgorithmName.SHA256)) return;
            }
            catch (CryptographicException) { }
        }
        throw new OpException($"升级源签名无效（对不上任何一把受信任公钥）：{source}。" +
                              "要么发布方换了密钥，要么 release.json 被改过");
    }

    /// <summary>只查：当前装的是哪版、源上是哪版、算不算新。不下载、不写盘。</summary>
    public static UpgradeCheck Check(string feed, bool allowUnsigned = false, string? installedVersion = null)
    {
        var (info, _) = LoadRelease(feed, allowUnsigned);
        var current = installedVersion ?? InstalledVersion();
        return new UpgradeCheck(current, info, ReleaseInfo.Compare(current, info.Version) < 0);
    }

    /// <summary>当前安装清单里的版本；没装过返回 <c>0.0.0</c>。</summary>
    public static string InstalledVersion(string? manifestPath = null)
    {
        try
        {
            var path = manifestPath ?? Distribution.ManifestPath;
            if (!File.Exists(path))
                return "0.0.0";

            var manifest = InstallManifest.Load(path);
            // 清单还在、文件被人手工删了：当成没装。否则 upgrade 会一直说「已是最新」，
            // 用户想重装都装不上，只能自己去删 install.json。
            var bin = string.IsNullOrWhiteSpace(manifest.BinDir) ? Distribution.BinDir : manifest.BinDir;
            return File.Exists(Path.Combine(bin, "hta.exe")) ? manifest.Version : "0.0.0";
        }
        catch (OpException) { return "0.0.0"; }
    }

    /// <summary>升级包里解出来的文件在哪：包可能是「一个顶层目录」，也可能是文件铺在根上。</summary>
    public static string FlattenRoot(string extracted)
    {
        var entries = Directory.GetFileSystemEntries(extracted);
        if (entries.Length == 1 && Directory.Exists(entries[0])) return entries[0];
        return extracted;
    }

    /// <summary>
    /// 执行升级：下载 → 验摘要 → 解包 → 旧目录改名备份 → 装新的 → 失败回滚。
    /// <paramref name="targetBinDir"/> 默认是安装位置；单测可以指到临时目录。
    /// </summary>
    /// <returns>升级结果（从哪个版本到哪个版本、装了多少文件）。</returns>
    public static (string From, string To, InstallManifest Manifest) Apply(
        string feed, bool allowUnsigned = false, bool force = false, string? targetBinDir = null,
        Action<string>? log = null)
    {
        var (info, baseDir) = LoadRelease(feed, allowUnsigned);
        var bin = targetBinDir ?? Distribution.BinDir;
        // 用 BinDir 的父目录当「安装根」，清单和备份都放这里，测试指目录时也不会碰到真实安装。
        var root = Path.GetDirectoryName(Path.TrimEndingDirectorySeparator(bin)) ?? bin;
        var manifestPath = Path.Combine(root, InstallManifest.FileName);
        var from = File.Exists(manifestPath) ? InstallManifest.Load(manifestPath).Version : "0.0.0";

        var cmp = ReleaseInfo.Compare(from, info.Version);
        if (cmp >= 0 && !force)
            throw new OpException($"已经是最新版本（{from} ≥ {info.Version}）；要重装当前版本加 --force");
        if (info.MinVersion is { Length: > 0 } min && ReleaseInfo.Compare(from, min) < 0)
            throw new OpException($"{info.Version} 要求先升到 {min} 以上（当前 {from}）。先装一个中间版本再升");

        var work = Path.Combine(TempRoot, Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(work);
        var zip = Path.Combine(work, info.File);
        var staging = Path.Combine(work, "payload");
        var backup = Path.Combine(root, "app.bak");
        try
        {
            log?.Invoke($"下载 {info.File}…");
            Download(info, baseDir, zip);
            log?.Invoke($"校验摘要（{info.Size} 字节）…");
            var actualSize = new FileInfo(zip).Length;
            if (info.Size > 0 && actualSize != info.Size)
                throw new OpException($"升级包大小不符：说明写 {info.Size} 字节，实际 {actualSize}");
            var actualHash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(zip))).ToLowerInvariant();
            if (!string.Equals(actualHash, info.Sha256, StringComparison.OrdinalIgnoreCase))
                throw new OpException($"升级包摘要不符：说明写 {info.Sha256[..12]}…，实际 {actualHash[..12]}…");

            log?.Invoke("解开升级包…");
            ZipFile.ExtractToDirectory(zip, staging);
            var payload = FlattenRoot(staging);
            if (!File.Exists(Path.Combine(payload, "hta.dll")) && !File.Exists(Path.Combine(payload, "hta.exe")))
                throw new OpException("升级包里没有 hta.exe / hta.dll，不像是 hta 的发布包");

            log?.Invoke($"备份旧版本到 {backup}…");
            if (Directory.Exists(backup)) Directory.Delete(backup, recursive: true);
            var moved = false;
            if (Directory.Exists(bin))
            {
                try { Directory.Move(bin, backup); moved = true; }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    // 有文件被占用时目录改不动：退化成「复制一份备份」，装失败还能还原
                    CopyTree(bin, backup);
                }
            }

            InstallManifest manifest;
            try
            {
                log?.Invoke($"安装 {info.Version} 到 {bin}…");
                Directory.CreateDirectory(root);
                manifest = CopyPayload(payload, bin);
                manifest.Version = info.Version;
                manifest.Source = baseDir;
                manifest.InstalledAt = DateTimeOffset.Now.ToString("O");
                manifest.Save(manifestPath);
            }
            catch
            {
                // 回滚：删掉半成品，把备份换回去
                try { if (Directory.Exists(bin)) Directory.Delete(bin, recursive: true); } catch { }
                if (moved)
                {
                    try { Directory.Move(backup, bin); } catch { CopyTree(backup, bin); }
                }
                else if (Directory.Exists(backup))
                {
                    CopyTree(backup, bin);
                }
                throw;
            }

            // 包和 CLI 分开放：CLI 在 app\，包在 <root>\apps。装包失败不影响已装好的 CLI，
            // 重跑 upgrade --force 或 pack install 都能补上，所以放在回滚范围之外。
            Distribution.InstallPacks(payload, Path.Combine(root, "apps"), log);
            log?.Invoke($"已升级到 {info.Version}（{manifest.Files.Count} 个文件）");
            return (from, info.Version, manifest);
        }
        finally
        {
            try { Directory.Delete(work, recursive: true); } catch { }
            // 成功时删备份（失败时已经还原过，也删）
            try { if (Directory.Exists(backup)) Directory.Delete(backup, recursive: true); } catch { }
        }
    }

    private static void Download(ReleaseInfo info, string baseDir, string dest)
    {
        if (IsHttp(baseDir))
        {
            Http.GetFile(baseDir + info.File, dest);
            return;
        }
        var source = Path.Combine(baseDir, info.File);
        if (!File.Exists(source)) throw new OpException($"发布目录里没有升级包：{source}");
        File.Copy(source, dest, overwrite: true);
    }

    /// <summary>整棵树复制（备份用）；目标已存在就覆盖。</summary>
    private static void CopyTree(string from, string to)
    {
        Directory.CreateDirectory(to);
        foreach (var dir in Directory.EnumerateDirectories(from, "*", SearchOption.AllDirectories))
            Directory.CreateDirectory(Path.Combine(to, Path.GetRelativePath(from, dir)));
        foreach (var file in Directory.EnumerateFiles(from, "*", SearchOption.AllDirectories))
            File.Copy(file, Path.Combine(to, Path.GetRelativePath(from, file)), overwrite: true);
    }

    /// <summary>把解出来的包铺进安装目录，按最终落盘结果写清单（sha256 用复制后的文件算，不抄包里的）。</summary>
    private static InstallManifest CopyPayload(string payload, string bin)
    {
        Directory.CreateDirectory(bin);
        // apps\ 不算 CLI 文件：发布包把 7 个应用包和 CLI 打在一起，包要落到 <root>\apps，运行时才找得到。
        foreach (var file in Directory.EnumerateFiles(payload, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(payload, file);
            if (Distribution.IsPackPath(rel)) continue;
            var target = Path.Combine(bin, rel);
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            File.Copy(file, target, overwrite: true);
        }
        // 备份目录夹在安装根里，别让它混进新清单
        var manifest = InstallManifest.Build(bin, "", payload, bin);
        return manifest;
    }
}
