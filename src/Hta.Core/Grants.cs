using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 资源级授权（档 B）：清单里 <c>grants</c> 声明「允许碰哪些目录 / 哪些地址」，
/// 执行前拿 op 的实参去比对。能力（capability）回答「能不能用这类资源」，
/// 授权（grant）回答「能用哪些」——后者才是真正的边界。
///
/// 约定：
/// <list type="bullet">
/// <item>清单不写 <c>grants.fs</c> → 不受限（兼容旧包，安装时警告）。</item>
/// <item>写了但为空数组 → 一个目录都不许（最严）。</item>
/// <item>目录比较用完整路径 + 大小写不敏感 + 分隔符边界（<c>C:\a</c> 不含 <c>C:\ab</c>）。</item>
/// </list>
/// </summary>
public static class ResourceGrants
{
    /// <summary>把授权项里的路径展开成绝对路径（支持 <c>%USERPROFILE%</c> 这类变量）。</summary>
    public static string ExpandRoot(string root)
    {
        var expanded = HtaPaths.Expand((root ?? "").Trim());
        if (expanded.Length == 0) throw new OpException("grants 里的路径不能为空");
        return Path.TrimEndingDirectorySeparator(Path.GetFullPath(expanded));
    }

    public static IReadOnlyList<string> ExpandRoots(IEnumerable<string> roots) =>
        roots.Select(ExpandRoot).Distinct(StringComparer.OrdinalIgnoreCase).ToList();

    /// <summary>候选路径是否落在某个允许目录之内。</summary>
    public static bool FsAllows(IReadOnlyList<string> expandedRoots, string candidate)
    {
        if (candidate is null) return false;
        var trimmed = candidate.Trim();
        if (trimmed.Length == 0) return false;

        string full;
        try
        {
            full = Path.TrimEndingDirectorySeparator(Path.GetFullPath(HtaPaths.Expand(trimmed)));
        }
        catch (Exception)
        {
            return false;
        }

        foreach (var root in expandedRoots)
        {
            if (full.Equals(root, StringComparison.OrdinalIgnoreCase)) return true;
            if (full.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return true;
            if (full.StartsWith(root + Path.AltDirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) return true;
        }
        return false;
    }

    /// <summary>把 <c>host:port</c> / <c>host</c> 拆开；端口缺省为 0（表示任意端口）。</summary>
    public static (string Host, int Port) SplitAddress(string address)
    {
        var text = (address ?? "").Trim();
        if (text.Length == 0) return ("", 0);

        // 允许写完整 URL，取主机段
        if (text.Contains("://", StringComparison.Ordinal) &&
            Uri.TryCreate(text, UriKind.Absolute, out var uri))
            return (uri.Host.ToLowerInvariant(), uri.Port);

        var colon = text.LastIndexOf(':');
        if (colon == text.Length - 1) return (text.TrimEnd(':').ToLowerInvariant(), 0);
        if (colon > 0 && int.TryParse(text[(colon + 1)..], out var port)) return (text[..colon].ToLowerInvariant(), port);
        return (text.ToLowerInvariant(), 0);
    }

    /// <summary><paramref name="address"/>（host 或 host:port）是否被允许。</summary>
    public static bool NetAllows(IEnumerable<string> granted, string address)
    {
        var (host, port) = SplitAddress(address);
        if (host.Length == 0) return false;

        foreach (var raw in granted)
        {
            var (allowedHost, allowedPort) = SplitAddress(raw);
            if (allowedHost.Length == 0) continue;
            if (!string.Equals(allowedHost, host, StringComparison.OrdinalIgnoreCase)) continue;
            if (allowedPort == 0 || allowedPort == port) return true;
        }
        return false;
    }

    /// <summary>生成给人看的允许清单，例如 <c>C:\a、C:\b</c>；空时返回 <c>（无）</c>。</summary>
    public static string Describe(IEnumerable<string> items)
    {
        var list = items.Where(i => !string.IsNullOrWhiteSpace(i)).ToList();
        return list.Count == 0 ? "（无）" : string.Join("、", list);
    }
}