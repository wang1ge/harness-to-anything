using Hta.Core;

namespace Hta.Clipboard;

/// <summary>
/// 剪贴板相关的纯函数：参数解析、标准格式名、DIB 头解析。
/// 不碰 Win32，放在独立 net10.0 工程里，测试工程可以直接引用（Hta.Clipboard 是 net10.0-windows）。
/// </summary>
public static class ClipboardSpec
{
    /// <summary>`clipboard.read` 的 format 参数：text（默认）/ formats / image。</summary>
    public static string Kind(string? raw)
    {
        var kind = (raw ?? "text").Trim().ToLowerInvariant();
        return kind switch
        {
            "text" or "unicode" => "text",
            "formats" or "format" or "list" => "formats",
            "image" or "dib" or "picture" => "image",
            _ => throw new OpException($"clipboard.read：format 只支持 text / formats / image，收到 \"{raw}\"")
        };
    }

    /// <summary>标准剪贴板格式（1–17）的人类可读名；注册格式（≥ 0xC000）返回 null，由调用方查系统名。</summary>
    public static string? FormatName(uint format) => format switch
    {
        1 => "text",
        2 => "bitmap",
        3 => "metafile-picture",
        4 => "sylk",
        5 => "dif",
        6 => "tiff",
        7 => "oem-text",
        8 => "dib",
        9 => "palette",
        10 => "pen-data",
        11 => "riff",
        12 => "wave",
        13 => "unicode-text",
        14 => "enhanced-metafile",
        15 => "files",
        16 => "locale",
        17 => "dibv5",
        _ => null
    };

    /// <summary>从 CF_DIB 的 BITMAPINFOHEADER 前 40 字节里取 (宽, 高, 位深)。头不完整或尺寸非法时返回 null。</summary>
    public static (int Width, int Height, int BitsPerPixel)? DibSize(byte[] header)
    {
        if (header.Length < 16) return null;

        var headerSize = BitConverter.ToInt32(header, 0);
        if (headerSize < 12) return null;

        var width = BitConverter.ToInt32(header, 4);
        var height = BitConverter.ToInt32(header, 8);
        var bpp = header.Length >= 16 ? BitConverter.ToUInt16(header, 14) : 0;

        if (width <= 0) return null;
        var absHeight = Math.Abs(height);
        if (absHeight == 0) return null;

        return (width, absHeight, bpp);
    }

    /// <summary>读回来的文本做一行摘要：换行折成 ⏎，超长截断，便于塞进 JSON 结果。</summary>
    public static string Preview(string text, int max = 120)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var oneLine = text.Replace("\r\n", "⏎").Replace("\r", "⏎").Replace("\n", "⏎");
        return oneLine.Length <= max ? oneLine : oneLine[..max] + "…";
    }
}