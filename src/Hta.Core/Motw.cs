using System.IO;

namespace Hta.Core;

/// <summary>
/// 网络标记（Mark of the Web）：从浏览器/邮件/共享盘落到本机的文件，NTFS 会在
/// <c>Zone.Identifier</c> 备用数据流里记一行 <c>ZoneId=3</c>。Office 见到它就进「受保护的视图」，
/// COM 那边看到的是一个不在 <c>Workbooks</c> 里的空壳窗口——写读全部失败。
///
/// 这里只做「看 + 去掉」两件事，且去掉必须由调用方显式要求（<c>excel.open</c> 的 <c>unblock</c>）。
/// 去掉标记等于替用户说「这个文件我信」，所以不能默认做。
/// </summary>
public static class Motw
{
    /// <summary>备用数据流路径：<c>C:\a\b.xlsx:Zone.Identifier</c>。</summary>
    public static string StreamPath(string path) => Path.GetFullPath(path) + ":Zone.Identifier";

    /// <summary>有没有网络标记（读流失败也当没有）。</summary>
    public static bool HasMark(string path)
    {
        try { return File.Exists(StreamPath(path)); }
        catch { return false; }
    }

    /// <summary>流里的原始内容（拿不到返回 null），形如 <c>[ZoneTransfer]\r\nZoneId=3</c>。</summary>
    public static string? Read(string path)
    {
        try { return File.Exists(StreamPath(path)) ? File.ReadAllText(StreamPath(path)) : null; }
        catch { return null; }
    }

    /// <summary>区内编号（3=Internet、4=受限站点…）；没有标记或读不到返回 null。</summary>
    public static int? ZoneId(string path)
    {
        var text = Read(path);
        if (text is null) return null;
        foreach (var line in text.Split('\n'))
        {
            var trimmed = line.Trim();
            if (!trimmed.StartsWith("ZoneId=", StringComparison.OrdinalIgnoreCase)) continue;
            return int.TryParse(trimmed["ZoneId=".Length..].Trim(), out var zone) ? zone : null;
        }

        return null;
    }

    /// <summary>删掉标记，返回原本是否存在（不存在返回 false，不报错）。</summary>
    public static bool Clear(string path)
    {
        try
        {
            var stream = StreamPath(path);
            if (!File.Exists(stream)) return false;
            File.Delete(stream);
            return true;
        }
        catch (IOException)
        {
            return false;
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>一句话描述，给报错和 trace 用。</summary>
    public static string Describe(string path)
    {
        var zone = ZoneId(path);
        return zone is null ? "没有网络标记" : $"有网络标记（ZoneId={zone}，来自网络/邮件，Office 会进受保护的视图）";
    }
}
