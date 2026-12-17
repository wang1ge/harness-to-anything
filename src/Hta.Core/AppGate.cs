using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 能力词表与规范化。清单（<c>hta.app.json</c>）和包内 op 声明（<c>pack.json</c> 的 <c>caps</c>）
/// 共用同一份词表：拼错一个词就安装失败，而不是运行时静默失效。
/// </summary>
public static class Capabilities
{
    public static readonly string[] Known =
    {
        "com", "uia", "clipboard", "fs", "net", "process", "input", "screen",
    };

    public static string Normalize(string? capability) => (capability ?? "").Trim().ToLowerInvariant();

    public static bool IsKnown(string capability) => Known.Contains(Normalize(capability));

    /// <summary>规范化并去重；遇到不认识的词抛 <see cref="OpException"/>，消息里带出处。</summary>
    public static IReadOnlyList<string> Clean(IEnumerable<string> caps, string where)
    {
        var result = new List<string>();
        foreach (var raw in caps)
        {
            var name = Normalize(raw);
            if (name.Length == 0) throw new OpException($"{where} 的能力名不能为空");
            if (!IsKnown(name))
                throw new OpException($"{where} 的能力「{raw}」不在词表里；可用：{string.Join(" / ", Known)}");
            if (!result.Contains(name)) result.Add(name);
        }
        return result;
    }

    public static string Describe(IEnumerable<string> caps)
    {
        var list = caps.ToList();
        return list.Count == 0 ? "-" : string.Join("+", list);
    }

    /// <summary><paramref name="have"/> 里缺哪些 <paramref name="need"/>（大小写/空格不敏感）。</summary>
    public static IReadOnlyList<string> Missing(IEnumerable<string> have, IEnumerable<string> need)
    {
        var owned = have.Select(Normalize).ToHashSet(StringComparer.OrdinalIgnoreCase);
        return need.Select(Normalize).Where(c => !owned.Contains(c)).Distinct().ToList();
    }
}

/// <summary>
/// 按清单能力做「逐项授权」的装饰器：每个 op 在 <c>pack.json</c> 里声明自己需要哪些能力，
/// 执行前比对清单；缺一项就拒，绝不"先跑起来再说"。
/// 放在适配器最外层，进程内/工作进程两条路径走同一套判断。
/// </summary>
public sealed class GatedAdapter : IAppAdapter, IDiscoverable
{
    private readonly AppManifest _manifest;
    private readonly IAppAdapter _inner;

    public GatedAdapter(AppManifest manifest, IAppAdapter inner)
    {
        _manifest = manifest;
        _inner = inner;
    }

    public string Name => _inner.Name;

    public CapabilityPack Pack => _inner.Pack;

    /// <summary>对象模型检索：包自己没有目录就照实说，不假装能查。</summary>
    public DiscoverResult Discover(string query, int limit) =>
        _inner is IDiscoverable discoverable
            ? discoverable.Discover(query, limit)
            : throw new OpException($"{Name} 还没有对象模型目录");

    /// <summary>被授权的清单（展示授权范围用）。</summary>
    public AppManifest Manifest => _manifest;

    public string Layer => _inner.Layer;

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        Authorize(op);
        Enforce(op, args);
        return _inner.ExecuteAsync(op, args, ct);
    }

    /// <summary>
    /// 资源级授权（档 B）：能力只回答「能不能用这类资源」，这里回答「能用哪些」。
    /// 清单没写对应 grants 键 = 不限制（兼容旧包）；写了就要逐个比对实参。
    /// </summary>
    public void Enforce(string op, Args args)
    {
        if (!Pack.Ops.TryGetValue(op, out var spec)) return;

        if (spec.Paths.Count > 0 && _manifest.HasGrant("fs"))
        {
            var roots = _manifest.Grant("fs") ?? Array.Empty<string>();
            foreach (var name in spec.Paths)
            {
                foreach (var value in PathValues(args, name))
                {
                    if (ResourceGrants.FsAllows(roots, value)) continue;

                    var expanded = roots.Count == 0 ? "（一个目录都没允许）" : ResourceGrants.Describe(roots);
                    throw new OpException(
                        $"应用包 {_manifest.Id} 的 {Name}.{op} 要访问 {value}，但清单只允许 {expanded}。" +
                        "拒绝执行——把目录加进 hta.app.json 的 grants.fs 后重新安装（hta pack install … --force）");
                }
            }
        }

        if (spec.Caps.Contains("net", StringComparer.OrdinalIgnoreCase) && _manifest.HasGrant("net"))
        {
            var granted = _manifest.Grant("net") ?? Array.Empty<string>();
            foreach (var name in new[] { "url", "address", "host", "endpoint" })
            {
                var value = args.Str(name);
                if (string.IsNullOrWhiteSpace(value)) continue;
                if (ResourceGrants.NetAllows(granted, value)) continue;

                throw new OpException(
                    $"应用包 {_manifest.Id} 的 {Name}.{op} 要访问 {value}，但清单只允许 " +
                    $"{ResourceGrants.Describe(granted)}。拒绝执行——把地址加进 hta.app.json 的 grants.net 后重新安装");
            }
        }
    }

    /// <summary>
    /// 取路径型参数：可以是一个字符串（多个路径用分号隔开），也可以是字符串数组
    /// （比如 browser.upload 的 files）。每个路径都要单独过 fs 授权。
    /// </summary>
    private static IEnumerable<string> PathValues(Args args, string name)
    {
        var raw = args.Raw(name);
        if (raw.ValueKind == JsonValueKind.String)
        {
            var text = raw.GetString();
            if (string.IsNullOrWhiteSpace(text)) yield break;
            foreach (var part in text.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                yield return part;
            yield break;
        }

        if (raw.ValueKind != JsonValueKind.Array) yield break;
        foreach (var item in raw.EnumerateArray())
        {
            if (item.ValueKind != JsonValueKind.String) continue;
            var text = item.GetString();
            if (!string.IsNullOrWhiteSpace(text)) yield return text;
        }
    }
    /// <summary>缺能力时抛 <see cref="OpException"/>；op 未声明能力则放行（纯计算类）。</summary>
    public void Authorize(string op)
    {
        if (!Pack.Ops.TryGetValue(op, out var spec) || spec.Caps.Count == 0) return;

        var missing = Capabilities.Missing(_manifest.Capabilities, spec.Caps);
        if (missing.Count == 0) return;

        var need = Capabilities.Describe(missing);
        var have = Capabilities.Describe(_manifest.Capabilities);
        throw new OpException(
            $"应用包 {_manifest.Id} 没有声明能力 {need}，op {Name}.{op} 需要它；" +
            $"当前清单只声明了 {have}。拒绝执行——改清单重新安装（hta pack install … --force）");
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        _inner.ProbeAsync(kind, args, ct);

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
        _inner.ListTargetsAsync(ct);

    public void Prewarm() => _inner.Prewarm();

    public Task WarmUpAsync() => _inner.WarmUpAsync();

    public void SetTrace(Action<string>? sink) => _inner.SetTrace(sink);

    /// <summary>收尾要穿过授权壳一路传到真正的适配器，否则权限检查挡住了"关自己拉起的窗口"。</summary>
    public void EndOfRun(bool keepOpen) => _inner.EndOfRun(keepOpen);

    public ValueTask DisposeAsync() => _inner.DisposeAsync();
}
