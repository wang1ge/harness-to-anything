using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace Hta.Core;

/// <summary>
/// 文档模板目录。用户把自己的 Word / PowerPoint 模板丢进 <see cref="Dir"/>，
/// 之后 <c>word.open</c> / <c>ppt.open</c> 就能用 <c>template</c> 参数按名字取，不必记绝对路径。
///
/// 目录位置（按优先级）：
/// <list type="number">
/// <item>环境变量 <c>HTA_TEMPLATES</c>（测试与便携场景）</item>
/// <item>设置了 <c>HTA_HOME</c> 时用 <c>&lt;HTA_HOME&gt;\templates</c></item>
/// <item>否则用 <c>%APPDATA%\hta\templates</c>（交互用户能直接写，沙箱里的%LOCALAPPDATA% 常被拒）</item>
/// </list>
/// </summary>
public static class Templates
{
    /// <summary>模板目录。只算路径，不创建。</summary>
    public static string Dir
    {
        get
        {
            if (Environment.GetEnvironmentVariable("HTA_TEMPLATES") is { Length: > 0 } custom) return Path.GetFullPath(custom);
            if (Environment.GetEnvironmentVariable("HTA_HOME") is { Length: > 0 } home) return Path.Combine(Path.GetFullPath(home), "templates");
            var roaming = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            if (string.IsNullOrEmpty(roaming)) roaming = HtaPaths.Root;
            return Path.Combine(roaming, "hta", "templates");
        }
    }

    /// <summary>各类文档认的扩展名：按顺序找，先命中先用。</summary>
    public static IReadOnlyList<string> Extensions(string kind) => kind switch
    {
        "word" => new[] { ".docx", ".dotx", ".doc", ".dot" },
        "ppt" => new[] { ".pptx", ".potx", ".ppt", ".pot" },
        "excel" => new[] { ".xlsx", ".xltx", ".xls", ".xlt" },
        _ => throw new ArgumentException($"未知的模板类型：{kind}", nameof(kind)),
    };

    /// <summary>
    /// 把 <paramref name="nameOrPath"/> 解析成存在的模板文件：
    /// 带目录分隔符或本身就是存在的文件 → 当路径用；否则在 <see cref="Dir"/> 里按名字 + 扩展名找。
    /// 找不到就抛 <see cref="OpException"/>，文案里带上目录和可用模板，方便调用方自救。
    /// </summary>
    public static string Resolve(string nameOrPath, string kind)
    {
        var exts = Extensions(kind);
        var raw = HtaPaths.Expand(nameOrPath).Trim();
        if (raw.Length == 0) throw new OpException($"模板名不能为空（{KindLabel(kind)} 模板放在 {Dir}）");

        // 明确给的是路径：根路径、带分隔符、或者当前目录真有这个文件
        string? asPath = null;
        try { asPath = Path.GetFullPath(raw); } catch (Exception) { /* 名字里有非法字符：当模板块名字处理 */ }
        if (asPath is not null && (Path.IsPathRooted(raw) || raw.Contains('\\') || raw.Contains('/') || File.Exists(asPath)))
        {
            if (File.Exists(asPath)) return asPath;
            throw new OpException($"模板不存在：{asPath}（{KindLabel(kind)} 模板放在 {Dir}）");
        }

        var name = Path.GetFileNameWithoutExtension(raw);
        var wantedExt = Path.GetExtension(raw);
        var candidates = new List<string>();
        if (wantedExt.Length > 0)
        {
            candidates.Add(Path.Combine(Dir, name + wantedExt));
        }
        foreach (var ext in exts) candidates.Add(Path.Combine(Dir, name + ext));

        foreach (var candidate in candidates)
        {
            if (File.Exists(candidate)) return candidate;
        }

        var available = List(kind);
        var hint = available.Count == 0
            ? $"目录里还没有模板——把文件放进去就行"
            : $"现有模板：{string.Join("、", available)}";
        throw new OpException($"模板不存在：{raw}（{KindLabel(kind)} 模板放在 {Dir}；{hint}）");
    }

    /// <summary>列 <see cref="Dir"/> 下该类型认得的模板（返回带扩展名的文件名，按名字排序）。</summary>
    public static IReadOnlyList<string> List(string kind)
    {
        var exts = Extensions(kind);
        var dir = Dir;
        if (!Directory.Exists(dir)) return Array.Empty<string>();

        try
        {
            return Directory.EnumerateFiles(dir)
                .Where(f => exts.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                .Select(f => Path.GetFileName(f))
                .OrderBy(f => f, StringComparer.CurrentCulture)
                .ToList();
        }
        catch (Exception ex)
        {
            throw new OpException($"读模板目录失败：{dir}（{ex.Message}）");
        }
    }


    private static string KindLabel(string kind) => kind switch
    {
        "word" => "Word",
        "ppt" => "PowerPoint",
        "excel" => "Excel",
        _ => kind,
    };
}
