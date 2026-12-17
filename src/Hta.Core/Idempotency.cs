using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>一次带幂等键的写操作执行结果（落盘复用，避免重放把同一个动作做两遍）。</summary>
public sealed class IdempotencyRecord
{
    /// <summary>op + 参数规范化后的 SHA-256；复用时用来核对"是不是同一个调用"。</summary>
    public string Signature { get; set; } = "";

    public string Op { get; set; } = "";

    /// <summary>UTC ISO-8601，用于过期清理与排查。</summary>
    public string At { get; set; } = "";

    public string? Diff { get; set; }

    public JsonElement? Data { get; set; }
}

/// <summary>
/// 幂等键账本。<c>idempotencyKey</c> 只在 mutate / destructive 上生效：
/// 同一个 key + 同一个签名再来一次，直接返回第一次的结果，不再碰应用；
/// 同一个 key 换了参数则报错（宁可让人发现，也不静默执行）。
/// 账本落在 <c>%LOCALAPPDATA%\hta\idem\&lt;key&gt;.json</c>，默认保留 7 天。
/// </summary>
public static class Idempotency
{
    public const int KeyMaxLength = 120;

    /// <summary>账本保留时长；超过就在写入时顺手删除。</summary>
    public static readonly TimeSpan Ttl = TimeSpan.FromDays(7);

    public static string Dir => Path.Combine(HtaPaths.Root, "idem");

    /// <summary>只允许可当文件名的字符，避免 key 变成路径穿越。</summary>
    public static string Validate(string key)
    {
        if (string.IsNullOrWhiteSpace(key))
            throw new OpException("idempotencyKey 不能为空");
        if (key.Length > KeyMaxLength)
            throw new OpException($"idempotencyKey 太长（{key.Length} > {KeyMaxLength}）");
        foreach (var c in key)
        {
            var ok = c is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' or '_' or '-' or '.' or ':';
            if (!ok) throw new OpException($"idempotencyKey 只能含字母数字与 _ - . :（遇到 '{c}'）");
        }
        return key;
    }

    /// <summary>op 名 + 参数（对象键排序后的规范 JSON）的 SHA-256。</summary>
    public static string Signature(string op, JsonElement? args)
    {
        var raw = op + "\n" + Canonical(args);
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(raw))).ToLowerInvariant();
    }

    /// <summary>
    /// 把参数写成与键顺序无关的规范文本：对象键排序、数组保持顺序、数字用原始文本。
    /// 不这样做，"先写 a 再写 b" 与 "先写 b 再写 a" 会被当成同一个调用。
    /// </summary>
    public static string Canonical(JsonElement? args)
    {
        if (args is not { } value || value.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null)
            return "";
        var sb = new StringBuilder();
        WriteCanonical(value, sb);
        return sb.ToString();
    }

    private static void WriteCanonical(JsonElement element, StringBuilder sb)
    {
        switch (element.ValueKind)
        {
            case JsonValueKind.Object:
                sb.Append('{');
                var first = true;
                foreach (var p in element.EnumerateObject().OrderBy(p => p.Name, StringComparer.Ordinal))
                {
                    if (!first) sb.Append(',');
                    first = false;
                    sb.Append(JsonSerializer.Serialize(p.Name));
                    sb.Append(':');
                    WriteCanonical(p.Value, sb);
                }
                sb.Append('}');
                break;
            case JsonValueKind.Array:
                sb.Append('[');
                var index = 0;
                foreach (var item in element.EnumerateArray())
                {
                    if (index++ > 0) sb.Append(',');
                    WriteCanonical(item, sb);
                }
                sb.Append(']');
                break;
            case JsonValueKind.String:
                sb.Append(JsonSerializer.Serialize(element.GetString()));
                break;
            case JsonValueKind.Number:
                sb.Append(element.GetRawText());
                break;
            case JsonValueKind.True:
                sb.Append("true");
                break;
            case JsonValueKind.False:
                sb.Append("false");
                break;
            default:
                sb.Append("null");
                break;
        }
    }

    private static string PathFor(string key) => Path.Combine(Dir, key + ".json");

    /// <summary>读一次账本；文件坏了当作没有（不因为缓存文件影响正常执行）。</summary>
    public static bool TryGet(string key, out IdempotencyRecord record)
    {
        record = new IdempotencyRecord();
        try
        {
            var path = PathFor(key);
            if (!File.Exists(path)) return false;
            var text = File.ReadAllText(path, Encoding.UTF8);
            var parsed = JsonSerializer.Deserialize<IdempotencyRecord>(text, Wire.Json);
            if (parsed is null || string.IsNullOrEmpty(parsed.Signature)) return false;
            record = parsed;
            return true;
        }
        catch (Exception)
        {
            return false;
        }
    }

    /// <summary>落一次账本（覆盖同 key 的旧记录），顺手清理过期项。</summary>
    public static void Put(string key, IdempotencyRecord record)
    {
        try
        {
            Directory.CreateDirectory(Dir);
            File.WriteAllText(PathFor(key), JsonSerializer.Serialize(record, Wire.Json), new UTF8Encoding(false));
            Prune();
        }
        catch (Exception)
        {
            // 账本写不进去不该让已经成功的 op 变成失败；下一次重放最多多做一次。
        }
    }

    /// <summary>删除超过 <see cref="Ttl"/> 的记录；返回删了几个。</summary>
    public static int Prune()
    {
        try
        {
            if (!Directory.Exists(Dir)) return 0;
            var removed = 0;
            var now = DateTime.UtcNow;
            foreach (var file in Directory.EnumerateFiles(Dir, "*.json"))
            {
                if (now - File.GetLastWriteTimeUtc(file) < Ttl) continue;
                try
                {
                    File.Delete(file);
                    removed++;
                }
                catch (Exception)
                {
                    // 单个文件删不掉就跳过
                }
            }
            return removed;
        }
        catch (Exception)
        {
            return 0;
        }
    }
}