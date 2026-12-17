using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>索引里的一条：一个 .htapkg 的摘要与元数据（值来自包内 hta.app.json）。</summary>
public sealed class PackIndexEntry
{
    public string Id { get; set; } = "";
    public string Version { get; set; } = "";
    public string Description { get; set; } = "";
    /// <summary>包文件名，相对索引所在目录。</summary>
    public string File { get; set; } = "";
    public string Sha256 { get; set; } = "";
    public long Size { get; set; }

    public string Describe() =>
        $"{Id} {Version}  {Size / 1024.0:0.#} KB  {Sha256[..Math.Min(12, Sha256.Length)]}  {Description}";
}

/// <summary>
/// 分发索引：<c>index.json</c>。内容是「包文件名 + sha256 + 元数据」，整份用一个 keyId 签名。
/// 索引只负责找到包并核对字节；包自己的 signature.json 仍然由装包流程校验，两道都要过。
/// </summary>
public sealed class PackIndex
{
    public const string FileName = "index.json";

    public int Version { get; set; } = 1;
    public string Generated { get; set; } = "";
    public List<PackIndexEntry> Entries { get; set; } = new();
    public string? KeyId { get; set; }
    public string? Signature { get; set; }

    /// <summary>扫描目录里的 *.htapkg，按 id 排序建索引（不签名）。</summary>
    public static PackIndex Build(string dir)
    {
        if (!Directory.Exists(dir)) throw new OpException($"目录不存在：{dir}");

        var index = new PackIndex { Generated = DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss") };
        foreach (var file in Directory.EnumerateFiles(dir, "*.htapkg").OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
        {
            var manifest = ReadManifest(file);
            using var stream = File.OpenRead(file);
            var hash = Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
            index.Entries.Add(new PackIndexEntry
            {
                Id = manifest.Id,
                Version = manifest.Version,
                Description = manifest.Description ?? manifest.Name,
                File = Path.GetFileName(file),
                Sha256 = hash,
                Size = new FileInfo(file).Length,
            });
        }
        index.Entries = index.Entries.OrderBy(e => e.Id, StringComparer.Ordinal).ThenBy(e => e.Version, StringComparer.Ordinal).ToList();
        return index;
    }

    /// <summary>从 .htapkg（zip）里读 hta.app.json。</summary>
    private static AppManifest ReadManifest(string archive)
    {
        try
        {
            using var zip = ZipFile.OpenRead(archive);
            var entry = zip.Entries
                .Where(e => e.FullName.Replace('\\', '/').EndsWith("hta.app.json", StringComparison.OrdinalIgnoreCase))
                .OrderBy(e => e.FullName.Length)
                .FirstOrDefault()
                ?? throw new OpException($"{Path.GetFileName(archive)} 里没有 hta.app.json");
            using var reader = new StreamReader(entry.Open(), Encoding.UTF8);
            var text = reader.ReadToEnd();
            var manifest = JsonSerializer.Deserialize<AppManifest>(text, Wire.Json)
                ?? throw new OpException($"{Path.GetFileName(archive)} 的 hta.app.json 是空的");
            manifest.Validate(Path.GetFileName(archive));
            return manifest;
        }
        catch (InvalidDataException)
        {
            throw new OpException($"{Path.GetFileName(archive)} 不是合法的 .htapkg（zip 打不开）");
        }
    }

    /// <summary>签名覆盖的规范化文本：字段固定顺序，按 id/version/file 排序。</summary>
    public string Payload()
    {
        var sb = new StringBuilder();
        sb.Append("hta-pack-index\n");
        sb.Append(Version).Append('\n');
        sb.Append(Generated).Append('\n');
        foreach (var entry in Entries.OrderBy(e => e.Id, StringComparer.Ordinal)
                     .ThenBy(e => e.Version, StringComparer.Ordinal)
                     .ThenBy(e => e.File, StringComparer.Ordinal))
        {
            sb.Append(entry.Id).Append('\n');
            sb.Append(entry.Version).Append('\n');
            sb.Append(entry.Description).Append('\n');
            sb.Append(entry.File).Append('\n');
            sb.Append(entry.Sha256).Append('\n');
            sb.Append(entry.Size).Append('\n');
        }
        return sb.ToString();
    }

    public string Sign(ECDsa key)
    {
        KeyId = PackSignature.Fingerprint(key);
        var data = Encoding.UTF8.GetBytes(Payload());
        Signature = Convert.ToBase64String(key.SignData(data, HashAlgorithmName.SHA256));
        return KeyId;
    }

    /// <summary>核对索引签名；没签名/信任列表空/被吊销都会抛。</summary>
    public void Verify(IReadOnlyList<ECDsa> trusted)
    {
        if (string.IsNullOrWhiteSpace(KeyId) || string.IsNullOrWhiteSpace(Signature))
            throw new OpException("索引没有签名（index.json 缺 keyId/signature）。远端索引必须签名");

        var revoked = PackSignature.Revoked(KeyId);
        if (revoked is not null)
            throw new OpException($"索引签名者 {KeyId} 已被吊销（{revoked.When} {revoked.Reason}）");

        var key = trusted.FirstOrDefault(k => PackSignature.Fingerprint(k) == KeyId)
            ?? throw new OpException($"索引签名者 {KeyId} 不受信任。用 hta pack trust <公钥> 加入信任列表");

        byte[] signature;
        try { signature = Convert.FromBase64String(Signature); }
        catch (FormatException) { throw new OpException("索引签名不是合法的 base64"); }

        if (!key.VerifyData(Encoding.UTF8.GetBytes(Payload()), signature, HashAlgorithmName.SHA256))
            throw new OpException("索引签名无效（内容与签名对不上，可能被改过）");
    }

    public void Save(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        File.WriteAllText(path, JsonSerializer.Serialize(this, new JsonSerializerOptions(Wire.Json) { WriteIndented = true }) + "\n",
            new UTF8Encoding(false));
    }

    public static PackIndex Load(string path)
    {
        if (!File.Exists(path)) throw new OpException($"找不到索引：{path}");
        return Parse(File.ReadAllText(path), path);
    }

    public static PackIndex Parse(string text, string source)
    {
        PackIndex? index;
        try { index = JsonSerializer.Deserialize<PackIndex>(text, Wire.Json); }
        catch (JsonException ex) { throw new OpException($"索引格式坏了（{source}）：{ex.Message}"); }
        return index ?? throw new OpException($"索引是空的：{source}");
    }

    /// <summary>读远端索引：http(s) 地址或本地目录/文件。baseDir 用来拼包路径。</summary>
    public static PackIndex Fetch(string urlOrPath, out string baseDir)
    {
        var text = urlOrPath.Trim();
        if (text.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            text.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
        {
            var uri = new Uri(text);
            baseDir = text[..(text.LastIndexOf('/') + 1)];
            return Parse(Http.Get(uri), text);
        }

        var path = Path.GetFullPath(HtaPaths.Expand(text));
        if (Directory.Exists(path))
        {
            baseDir = path;
            return Load(Path.Combine(path, FileName));
        }
        baseDir = Path.GetDirectoryName(path)!;
        return Load(path);
    }

    /// <summary>把索引里的包取到本地；先比大小、再比 sha256，不符就删掉。</summary>
    public void Download(PackIndexEntry entry, string baseDir, string dest)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(dest))!);
        var source = baseDir.StartsWith("http", StringComparison.OrdinalIgnoreCase)
            ? baseDir + Uri.EscapeDataString(entry.File)
            : Path.Combine(baseDir, entry.File);

        if (source.StartsWith("http", StringComparison.OrdinalIgnoreCase)) Http.GetFile(source, dest);
        else
        {
            if (!File.Exists(source)) throw new OpException($"索引里的包不存在：{source}");
            File.Copy(source, dest, true);
        }

        var size = new FileInfo(dest).Length;
        if (entry.Size > 0 && size != entry.Size)
        {
            File.Delete(dest);
            throw new OpException($"下载的 {entry.File} 大小不符：索引写 {entry.Size} 字节，实际 {size}");
        }

        string hash;
        using (var stream = File.OpenRead(dest))
            hash = Convert.ToHexString(SHA256.HashData(stream)).ToLowerInvariant();
        if (!string.Equals(hash, entry.Sha256, StringComparison.OrdinalIgnoreCase))
        {
            File.Delete(dest);
            throw new OpException($"下载的 {entry.File} 摘要不符：索引写 {entry.Sha256[..12]}…，实际 {hash[..12]}…（可能被换过）");
        }
    }
}

/// <summary>远端索引地址（本地目录或 http 目录），存在 <c>%LOCALAPPDATA%\hta\remotes.json</c>。</summary>
public sealed class Remote
{
    public string Name { get; set; } = "";
    public string Url { get; set; } = "";

    public static string FileName => Path.Combine(HtaPaths.Root, "remotes.json");

    public static List<Remote> Load()
    {
        if (!File.Exists(FileName)) return new List<Remote>();
        try
        {
            return JsonSerializer.Deserialize<List<Remote>>(File.ReadAllText(FileName), Wire.Json) ?? new List<Remote>();
        }
        catch (JsonException ex)
        {
            throw new OpException($"remotes.json 格式坏了（{FileName}）：{ex.Message}");
        }
    }

    private static void Save(List<Remote> list) =>
        File.WriteAllText(FileName, JsonSerializer.Serialize(list, new JsonSerializerOptions(Wire.Json) { WriteIndented = true }) + "\n",
            new UTF8Encoding(false));

    public static Remote Add(string name, string url)
    {
        name = name.Trim();
        url = url.Trim();
        if (name.Length == 0) throw new OpException("远端名字不能为空");
        if (url.Length == 0) throw new OpException("远端地址不能为空");
        if (!url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
            !url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) && !Path.IsPathRooted(url))
            throw new OpException($"远端地址要写绝对路径或 http(s) 地址：{url}");

        var list = Load();
        var existing = list.FirstOrDefault(r => string.Equals(r.Name, name, StringComparison.OrdinalIgnoreCase));
        if (existing is not null)
        {
            existing.Url = url;
            Save(list);
            return existing;
        }

        var remote = new Remote { Name = name, Url = url };
        list.Add(remote);
        Save(list);
        return remote;
    }

    public static bool Remove(string name)
    {
        var list = Load();
        var removed = list.RemoveAll(r => string.Equals(r.Name, name, StringComparison.OrdinalIgnoreCase));
        if (removed == 0) return false;
        Save(list);
        return true;
    }
}

/// <summary>分发用的小 HTTP 客户端：超时可配、只做 GET。</summary>
public static class Http
{
    private static HttpClient Client(TimeSpan? timeout = null) =>
        new() { Timeout = timeout ?? TimeSpan.FromSeconds(30) };

    public static string Get(Uri uri)
    {
        using var client = Client();
        try { return client.GetStringAsync(uri).GetAwaiter().GetResult(); }
        catch (Exception ex) { throw new OpException($"取索引失败（{uri}）：{ex.GetBaseException().Message}"); }
    }

    public static void GetFile(string url, string dest)
    {
        using var client = Client(TimeSpan.FromSeconds(120));
        try
        {
            using var response = client.GetAsync(url, HttpCompletionOption.ResponseHeadersRead).GetAwaiter().GetResult();
            response.EnsureSuccessStatusCode();
            using var input = response.Content.ReadAsStreamAsync().GetAwaiter().GetResult();
            using var output = File.Create(dest);
            input.CopyTo(output);
        }
        catch (Exception ex)
        {
            if (File.Exists(dest)) File.Delete(dest);
            throw new OpException($"下载失败（{url}）：{ex.GetBaseException().Message}");
        }
    }
}
