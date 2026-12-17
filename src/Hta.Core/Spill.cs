using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 大结果落盘：op 的 data 超过阈值时不再原样塞进响应。
/// 一张截图转成 base64 就有几 MB，走管道/HTTP 会把对端一次性撑爆（模型那边更是直接爆上下文），
/// 所以这里把完整 JSON 写到 <c>%HTA_HOME%\results\</c>，响应里只留路径、字节数和一小段预览。
/// 阈值默认 256 KB，环境变量 <c>HTA_SPILL_BYTES</c> 可改，单次请求用 <c>--no-spill</c> 关掉。
/// </summary>
public static class Spill
{
    public const int DefaultLimitBytes = 256 * 1024;

    /// <summary>预览多少字符——够看清结构，又不至于把响应撑大。</summary>
    public const int PreviewChars = 2048;

    private static int _limit = ReadEnvironment();
    private static int _sequence;

    /// <summary>0 表示不落盘。</summary>
    public static int LimitBytes
    {
        get => _limit;
        set => _limit = Math.Max(0, value);
    }

    public static string Directory => Path.Combine(HtaPaths.Root, "results");

    private static int ReadEnvironment()
    {
        var raw = Environment.GetEnvironmentVariable("HTA_SPILL_BYTES");
        if (int.TryParse(raw, out var value) && value >= 0) return value;
        return DefaultLimitBytes;
    }

    /// <summary>
    /// 超过阈值就落盘并返回句柄；否则原样返回 <paramref name="data"/>（引用相同，调用方可以放心比）。
    /// 序列化失败时原样返回，让上层照常报错——这里不吞错。
    /// </summary>
    public static object? Apply(object? data, string op, bool disabled = false)
    {
        if (data is null || disabled || LimitBytes == 0) return data;

        byte[] bytes;
        try { bytes = JsonSerializer.SerializeToUtf8Bytes(data, Wire.Json); }
        catch { return data; }

        if (bytes.Length <= LimitBytes) return data;

        var text = Encoding.UTF8.GetString(bytes);
        var path = Write(op, bytes);
        return new
        {
            spilled = true,
            op,
            bytes = bytes.Length,
            path,
            preview = text.Length <= PreviewChars ? text : text[..PreviewChars],
            note = $"结果 {bytes.Length} 字节，超过 {LimitBytes} 字节的阈值，已落盘。" +
                   "完整内容读上面的 path；要原样塞进响应就加 --no-spill（或把 HTA_SPILL_BYTES 调大）",
        };
    }

    /// <summary>落盘文件名：时间 + op + 进程号 + 序号，同一秒里连跑多次也不会互相覆盖。</summary>
    private static string Write(string op, byte[] bytes)
    {
        System.IO.Directory.CreateDirectory(Directory);
        var safe = new string(op.Select(ch => char.IsLetterOrDigit(ch) || ch is '-' or '_' ? ch : '-').ToArray());
        var seq = Interlocked.Increment(ref _sequence);
        var name = $"{DateTime.Now:yyyyMMdd-HHmmss}-{safe}-{Environment.ProcessId}-{seq}.json";
        var path = Path.Combine(Directory, name);
        File.WriteAllBytes(path, bytes);
        return path;
    }
}
