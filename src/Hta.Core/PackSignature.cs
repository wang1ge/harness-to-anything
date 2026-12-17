using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 应用包签名：对包目录里每个文件的 SHA-256 做一次规范化摘要，
/// 再用 ECDSA P-256 签摘要。签名文件 <c>signature.json</c> 随包分发。
/// </summary>
public sealed class PackSignature
{
    public const string FileName = "signature.json";
    public const string Algorithm = "ecdsa-p256-sha256";

    public int Version { get; set; } = 1;

    public string AlgorithmName { get; set; } = Algorithm;

    /// <summary>签名公钥的短指纹，用来在信任列表里找对应公钥。</summary>
    public string KeyId { get; set; } = "";

    /// <summary>base64 的 ECDSA 签名（DER 格式的 IEEE P1363 由 SignData 产出）。</summary>
    public string Signature { get; set; } = "";

    /// <summary>相对路径（`/` 分隔）→ 小写十六进制 SHA-256。</summary>
    public Dictionary<string, string> Files { get; set; } = new(StringComparer.Ordinal);

    /// <summary>对目录里所有文件（跳过 signature.json）算哈希。</summary>
    public static Dictionary<string, string> HashDirectory(string dir)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var file in Directory.EnumerateFiles(dir, "*", SearchOption.AllDirectories))
        {
            var rel = Path.GetRelativePath(dir, file).Replace('\\', '/');
            if (string.Equals(rel, FileName, StringComparison.OrdinalIgnoreCase)) continue;
            result[rel] = Convert.ToHexStringLower(SHA256.HashData(File.ReadAllBytes(file)));
        }
        return result;
    }

    /// <summary>把「路径 → 哈希」规范成一段稳定的字节串：按路径排序，`path\nhash\n` 拼接，再取 SHA-256。</summary>
    public static string Digest(IReadOnlyDictionary<string, string> files)
    {
        var sb = new StringBuilder();
        foreach (var key in files.Keys.OrderBy(x => x, StringComparer.Ordinal))
            sb.Append(key).Append('\n').Append(files[key]).Append('\n');
        return Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(sb.ToString())));
    }

    public static string Fingerprint(ECDsa key)
    {
        var spki = key.ExportSubjectPublicKeyInfo();
        return Convert.ToHexStringLower(SHA256.HashData(spki))[..16];
    }

    public static ECDsa GenerateKey() => ECDsa.Create(ECCurve.NamedCurves.nistP256);

    public static string ExportPrivate(ECDsa key) => Convert.ToBase64String(key.ExportPkcs8PrivateKey());

    public static string ExportPublic(ECDsa key) => Convert.ToBase64String(key.ExportSubjectPublicKeyInfo());

    public static ECDsa ImportPrivate(string base64)
    {
        var key = ECDsa.Create();
        key.ImportPkcs8PrivateKey(Convert.FromBase64String(base64.Trim()), out _);
        return key;
    }

    public static ECDsa ImportPublic(string base64)
    {
        var key = ECDsa.Create();
        key.ImportSubjectPublicKeyInfo(Convert.FromBase64String(base64.Trim()), out _);
        return key;
    }

    /// <summary>给目录生成签名（不写文件）。</summary>
    public static PackSignature Create(string dir, ECDsa key)
    {
        var files = HashDirectory(dir);
        var signature = new PackSignature
        {
            Version = 1,
            AlgorithmName = Algorithm,
            KeyId = Fingerprint(key),
            Files = files,
        };
        var digest = Digest(files);
        signature.Signature = Convert.ToBase64String(key.SignData(Encoding.UTF8.GetBytes(digest), HashAlgorithmName.SHA256));
        return signature;
    }

    /// <summary>签名并写入 <c>signature.json</c>，返回 keyId。</summary>
    public static string Sign(string dir, ECDsa key)
    {
        var signature = Create(dir, key);
        var json = JsonSerializer.Serialize(signature, Wire.Json);
        File.WriteAllText(Path.Combine(dir, FileName), json, new UTF8Encoding(false));
        return signature.KeyId;
    }

    public static PackSignature Load(string dir)
    {
        var file = Path.Combine(dir, FileName);
        if (!File.Exists(file)) throw new OpException($"包里没有签名（{FileName}）。开发期可以用 --allow-unsigned 放行");
        PackSignature? signature;
        try
        {
            signature = JsonSerializer.Deserialize<PackSignature>(File.ReadAllText(file), Wire.Json);
        }
        catch (JsonException ex)
        {
            throw new OpException($"签名文件格式坏了：{ex.Message}");
        }
        return signature ?? throw new OpException("签名文件是空的");
    }

    /// <summary>
    /// 校验目录内容与签名是否一致，且签名来自 <paramref name="trusted"/> 里的某把公钥。
    /// 失败抛 <see cref="OpException"/>，消息直接给调用方看。
    /// </summary>
    public static void VerifyDirectory(string dir, PackSignature signature, IReadOnlyList<ECDsa> trusted)
    {
        if (signature.AlgorithmName != Algorithm)
            throw new OpException($"不认识的签名算法：{signature.AlgorithmName}（只支持 {Algorithm}）");

        // 吊销优先于一切校验：私钥泄漏后，旧签名本身还是「有效」的，只有名单能拦住。
        var revoked = Revoked(signature.KeyId);
        if (revoked is not null)
            throw new OpException($"签名者 {signature.KeyId} 已被吊销（{revoked.When} {revoked.Reason}）。" +
                                  "用新密钥重签，或 hta pack unrevoke 撤销这条吊销");

        var actual = HashDirectory(dir);
        var missing = signature.Files.Keys.Where(k => !actual.ContainsKey(k)).ToList();
        var extra = actual.Keys.Where(k => !signature.Files.ContainsKey(k)).ToList();
        if (missing.Count > 0) throw new OpException($"包内容与签名不符，缺少文件：{string.Join(", ", missing.Take(5))}");
        if (extra.Count > 0) throw new OpException($"包内容与签名不符，多出未签名的文件：{string.Join(", ", extra.Take(5))}");

        foreach (var (path, hash) in signature.Files)
        {
            if (!string.Equals(hash, actual[path], StringComparison.Ordinal))
                throw new OpException($"包内容与签名不符，{path} 被改过");
        }

        var key = trusted.FirstOrDefault(k => Fingerprint(k) == signature.KeyId);
        if (key is null)
            throw new OpException($"签名者 {signature.KeyId} 不受信任。用 hta pack trust <公钥> 加入信任列表");

        var digest = Digest(signature.Files);
        try
        {
            if (!key.VerifyData(Encoding.UTF8.GetBytes(digest),
                    Convert.FromBase64String(signature.Signature), HashAlgorithmName.SHA256))
                throw new OpException("签名无效（摘要和签名对不上）");
        }
        catch (FormatException)
        {
            throw new OpException("签名不是合法的 base64");
        }
    }

    /// <summary>信任列表目录：%LOCALAPPDATA%\hta\keys\trusted。</summary>
    public static string TrustedDir => Path.Combine(AppCatalog.KeyDir, "trusted");

    /// <summary>读取所有受信任公钥（跳过坏文件并记警告）。</summary>
    public static List<ECDsa> LoadTrusted(out List<string> warnings)
    {
        warnings = new List<string>();
        var keys = new List<ECDsa>();
        if (!Directory.Exists(TrustedDir)) return keys;

        foreach (var file in Directory.EnumerateFiles(TrustedDir, "*.pub"))
        {
            try { keys.Add(ImportPublic(File.ReadAllText(file))); }
            catch (Exception ex) { warnings.Add($"忽略坏公钥 {Path.GetFileName(file)}：{ex.Message}"); }
        }
        if (keys.Count == 0) warnings.Add($"信任列表是空的（{TrustedDir}）。开发期可以加 --allow-unsigned");
        return keys;
    }

    public static string Trust(string base64PublicKey)
    {
        ECDsa key;
        try { key = ImportPublic(base64PublicKey); }
        catch (Exception ex) { throw new OpException($"不是合法的公钥（base64 SPKI）：{ex.Message}"); }

        var id = Fingerprint(key);
        Directory.CreateDirectory(TrustedDir);
        File.WriteAllText(Path.Combine(TrustedDir, id + ".pub"), base64PublicKey.Trim(), new UTF8Encoding(false));
        return id;
    }

    /// <summary>吊销名单：<c>%LOCALAPPDATA%\hta\keys\revoked.txt</c>，每行「keyId 时间 原因」，# 开头是注释。</summary>
    public static string RevokedFile => Path.Combine(AppCatalog.KeyDir, "revoked.txt");

    /// <summary>一条吊销记录。</summary>
    public sealed record Revocation(string KeyId, string When, string Reason);

    /// <summary>读取吊销名单（坏行跳过，不抛）。</summary>
    public static List<Revocation> LoadRevoked()
    {
        var list = new List<Revocation>();
        if (!File.Exists(RevokedFile)) return list;

        foreach (var line in File.ReadAllLines(RevokedFile))
        {
            var text = line.Trim();
            if (text.Length == 0 || text.StartsWith("#", StringComparison.Ordinal)) continue;
            var parts = text.Split(new[] { ' ', '\t' }, 3, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 2) continue;
            list.Add(new Revocation(parts[0], parts[1], parts.Length > 2 ? parts[2] : ""));
        }
        return list;
    }

    /// <summary>这个 keyId 是否在吊销名单里；不在返回 null。</summary>
    public static Revocation? Revoked(string keyId)
    {
        var id = keyId.Trim();
        return LoadRevoked().FirstOrDefault(r => string.Equals(r.KeyId, id, StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>把 keyId 加进吊销名单（幂等：已经有了就返回旧记录）。</summary>
    public static Revocation Revoke(string keyId, string reason)
    {
        var id = keyId.Trim();
        if (id.Length < 8) throw new OpException($"keyId 太短：{keyId}（hta pack keys 里那串 16 位 hex）");

        var existing = Revoked(id);
        if (existing is not null) return existing;

        // 时间不能带空格：名单是一行「keyId 时间 原因」，空格是分隔符。
        var entry = new Revocation(id, DateTime.Now.ToString("yyyy-MM-ddTHH:mm:ss"), reason.Trim());
        Directory.CreateDirectory(AppCatalog.KeyDir);
        File.AppendAllText(RevokedFile, $"{entry.KeyId} {entry.When} {entry.Reason}\n", new UTF8Encoding(false));
        return entry;
    }

    /// <summary>从吊销名单里删掉一条；本来就没有返回 false。</summary>
    public static bool Unrevoke(string keyId)
    {
        var id = keyId.Trim();
        if (!File.Exists(RevokedFile)) return false;

        var lines = File.ReadAllLines(RevokedFile).ToList();
        var kept = lines.Where(line =>
        {
            var text = line.Trim();
            if (text.Length == 0 || text.StartsWith("#", StringComparison.Ordinal)) return true;
            var head = text.Split(new[] { ' ', '\t' }, 2, StringSplitOptions.RemoveEmptyEntries)[0];
            return !string.Equals(head, id, StringComparison.OrdinalIgnoreCase);
        }).ToList();

        if (kept.Count == lines.Count) return false;
        File.WriteAllText(RevokedFile, string.Join("\n", kept) + "\n", new UTF8Encoding(false));
        return true;
    }
}