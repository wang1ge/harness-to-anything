using System.Text.Json;
using System.Text.Json.Serialization;

namespace Hta.Core;

/// <summary>一个应用的能力清单。加应用 = 加一份能力包，不改内核。</summary>
public sealed class CapabilityPack
{
    public string App { get; set; } = "";
    public string? Title { get; set; }
    /// <summary>com | cdp | uia | cli</summary>
    public string Transport { get; set; } = "uia";
    public string Version { get; set; } = "*";
    public Dictionary<string, OpSpec> Ops { get; set; } = new();

    /// <summary>
    /// 任务 → op 序列。给 AI 的"怎么组合"，不是"有哪些动作"；纯数据、随包分发，
    /// 避免做法沉在 docs 里慢慢漂掉。
    /// </summary>
    public List<Recipe> Recipes { get; set; } = new();

    /// <summary>前置条件与坑（"先 calc 再 save，否则导出旧值"）。</summary>
    public List<string> Gotchas { get; set; } = new();

    /// <summary>能力边界（"不支持透视表缓存刷新"）。</summary>
    public List<string> Limits { get; set; } = new();

    private static readonly JsonSerializerOptions ReadOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
    };

    public static CapabilityPack Parse(string json)
    {
        CapabilityPack? pack;
        try
        {
            pack = JsonSerializer.Deserialize<CapabilityPack>(json, ReadOptions);
        }
        catch (JsonException ex)
        {
            throw new OpException($"能力包 JSON 解析失败：{ex.Message}");
        }

        if (pack is null) throw new OpException("能力包解析结果为空");
        if (string.IsNullOrWhiteSpace(pack.App)) throw new OpException("能力包缺少 app 字段");
        pack.App = pack.App.Trim().ToLowerInvariant();
        pack.Title ??= pack.App;

        foreach (var (name, spec) in pack.Ops)
        {
            if (string.IsNullOrWhiteSpace(name)) throw new OpException("能力包里有空 op 名");
            // 提前校验，避免第一个请求才发现配置写错
            spec.Tier = Tiers.Name(Tiers.Parse(spec.Tier));
            if (spec.Layer is not ("L0" or "L1" or "L2"))
                throw new OpException($"op {name} 的 layer 必须是 L0 / L1 / L2，实际 {spec.Layer}");
            spec.Caps = Capabilities.Clean(spec.Caps, $"能力包 {pack.App} 的 op {name}").ToList();
        }

        PackDocs.Validate(pack);

        return pack;
    }

    public static CapabilityPack LoadFile(string path)
    {
        if (!File.Exists(path)) throw new OpException($"能力包不存在：{path}");
        return Parse(File.ReadAllText(path));
    }

    public string Describe()
    {
        var ops = Ops.Select(kv => new
        {
            op = $"{App}.{kv.Key}",
            kv.Value.Tier,
            kv.Value.Layer,
            caps = kv.Value.Caps,
            paths = kv.Value.Paths.Count == 0 ? null : kv.Value.Paths,
            kv.Value.Desc,
        });
        return Wire.Serialize(new
        {
            app = App,
            title = Title,
            transport = Transport,
            version = Version,
            ops,
            recipes = Recipes.Select(r => new { task = r.Task, ops = r.Ops, r.Note }),
            gotchas = Gotchas.Count == 0 ? null : Gotchas,
            limits = Limits.Count == 0 ? null : Limits,
        });
    }
}

public sealed class OpSpec
{
    /// <summary>read | mutate | destructive</summary>
    public string Tier { get; set; } = "read";
    public string? Desc { get; set; }
    public string Layer { get; set; } = "L0";
    public Dictionary<string, string>? Params { get; set; }
    /// <summary>典型调用示例，直接抄给模型。</summary>
    public string? Example { get; set; }

    /// <summary>执行这个 op 需要清单声明的哪些能力；空 = 纯计算，不需要。</summary>
    public List<string> Caps { get; set; } = new();

    /// <summary>
    /// 哪些参数是文件路径（如 <c>["path"]</c>）。清单写了 <c>grants.fs</c> 时，
    /// 这些参数必须落在允许目录内，否则拒绝执行。
    /// </summary>
    public List<string> Paths { get; set; } = new();
}

public enum Tier
{
    Read = 0,
    Mutate = 1,
    Destructive = 2,
}

public static class Tiers
{
    public static Tier Parse(string? name) => (name ?? "read").Trim().ToLowerInvariant() switch
    {
        "read" or "r" => Tier.Read,
        "mutate" or "write" or "m" => Tier.Mutate,
        "destructive" or "d" => Tier.Destructive,
        _ => throw new OpException($"未知的授权级别：{name}（可选 read / mutate / destructive）"),
    };

    public static string Name(Tier t) => t switch
    {
        Tier.Read => "read",
        Tier.Mutate => "mutate",
        _ => "destructive",
    };
}

/// <summary>单个 op 的执行结果。</summary>
public sealed class OpOutcome
{
    public object? Data { get; init; }
    /// <summary>一行人类可读的变化描述，用于汇总 diff。</summary>
    public string? Diff { get; init; }

    /// <summary>
    /// 这次结果是"重建后重放"拿到的：宿主进程断了/COM 连接断了，重建一次又跑了一遍才成功。
    /// 写操作看到它为 true 时值得复查一下（万一第一次其实已经落地了）。
    /// </summary>
    public bool Recovered { get; init; }

    public static OpOutcome Of(object? data, string? diff = null) => new() { Data = data, Diff = diff };
}

/// <summary>应用适配器。每个适配器负责一个应用族，对外只暴露能力包里的 op。</summary>
public interface IAppAdapter : IAsyncDisposable
{
    string Name { get; }
    CapabilityPack Pack { get; }
    string Layer { get; }

    /// <summary>执行一个已声明的 op（不含 app 前缀）。</summary>
    Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct);

    /// <summary>能力包之外的轻量探测，供 expect 使用（如读取单元格的值）。不支持则抛 OpException。</summary>
    Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct);

    /// <summary>当前可操作的目标（窗口 / 工作簿 / 标签页）。用于 apps 发现命令。</summary>
    Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct);

    /// <summary>
    /// 预热：提前把宿主应用拉起来（只起进程，不建 COM 对象），让下一次请求付的是"附着"的代价
    /// 而不是"冷启动"的代价。必须可以随时调用：应用已经在跑就什么都不做。
    /// </summary>
    void Prewarm() { }

    /// <summary>
    /// 真的把宿主应用准备到"能接活"为止（不只是起个进程）。
    /// 有些应用（Excel 就是）启动得很早、但登记进 ROT 要几十秒，只有这一步等完，
    /// 后续请求才是毫秒级。必须在 STA 线程上调。
    /// </summary>
    Task WarmUpAsync() => Task.CompletedTask;

    /// <summary>打开/关闭诊断输出（目前只有 Excel 用；默认不做任何事）。</summary>
    void SetTrace(Action<string>? sink) { }

    /// <summary>
    /// 一次请求跑完了：把这次由我们拉起来的窗口/文档收掉，用户本来就开着的一律不动。
    /// </summary>
    /// <remarks>
    /// 为什么需要它：守护进程模式下适配器是常驻的（复用同一个实例才快），
    /// <see cref="IAsyncDisposable.DisposeAsync"/> 只在进程退出时跑一次；没有这个钩子，
    /// "基线任务结束后自己拉起的记事本/我们打开的文档"会一直留在用户桌面上。
    /// <para>
    /// keepOpen = 调用方说"别关"（<c>--keep-open</c>）：此时适配器只清掉归属记录，
    /// 让这些进程以"用户本来就开着"的身份留给下一次复用。
    /// </para>
    /// 必须幂等、可以随时调用；不许关掉用户自己开的实例。
    /// </remarks>
    void EndOfRun(bool keepOpen) { }
}

/// <summary>适配器注册表：按需创建，一个应用一个实例。</summary>
public sealed class AdapterRegistry : IAsyncDisposable
{
    private readonly Dictionary<string, Func<IAppAdapter>> _factories = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, IAppAdapter> _live = new(StringComparer.OrdinalIgnoreCase);

    public void Register(string name, Func<IAppAdapter> factory) => _factories[name] = factory;

    public IEnumerable<string> Names => _factories.Keys;

    public bool Has(string name) => _factories.ContainsKey(name);

    /// <summary>
    /// <c>--keep-open</c>：进程退出前不回收宿主应用（Excel/Chrome 继续跑，下次靠 attach 复用）。
    /// 句柄属于本进程，进程结束时 OS 会回收；应用侧看到的只是"还开着的工作簿/窗口"。
    /// 默认 false = 老行为（结束自己拉起的实例）。
    /// </summary>
    public bool KeepOpen { get; set; }

    public IAppAdapter Get(string name)
    {
        if (_live.TryGetValue(name, out var existing)) return existing;
        if (!_factories.TryGetValue(name, out var factory))
            throw new OpException($"没有名为 {name} 的适配器。可用：{string.Join(", ", _factories.Keys)}");

        var adapter = factory();
        _live[name] = adapter;
        return adapter;
    }

    /// <summary>只创建不与真实应用交互的实例，用于列出能力。</summary>
    public IEnumerable<IAppAdapter> Materialize()
    {
        foreach (var name in _factories.Keys)
        {
            IAppAdapter adapter;
            try { adapter = Get(name); }
            catch { continue; }
            yield return adapter;
        }
    }

    /// <summary>预热所有已注册的应用；适配器不支持就是空操作，失败也不影响正常请求。</summary>
    public void PrewarmAll()
    {
        foreach (var adapter in Materialize())
        {
            try { adapter.Prewarm(); }
            catch { /* 预热是尽力而为 */ }
        }
    }

    /// <summary>逐个把适配器热到"能接活"，返回每个应用是否热成功。异常吞掉，只记结果。</summary>
    public async Task<Dictionary<string, bool>> WarmAllAsync(CancellationToken ct = default)
    {
        var results = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        foreach (var adapter in Materialize())
        {
            try
            {
                await adapter.WarmUpAsync().WaitAsync(ct).ConfigureAwait(false);
                results[adapter.Name] = true;
            }
            catch
            {
                results[adapter.Name] = false;
            }
        }
        return results;
    }

    /// <summary>
    /// 一次请求结束后通知本次真正用过的适配器收尾（关掉它们自己拉起的窗口/文档）。
    /// </summary>
    /// <remarks>
    /// 只通知<b>已经活着的</b>实例：没创建过的适配器不该因为收尾而被拉起（顺带把冷启动提前了）。
    /// 单个适配器收尾失败不许影响其它应用，也不许把异常抛回调用方——请求本身已经跑完了。
    /// </remarks>
    public void EndOfRun(IEnumerable<string> apps, bool keepOpen)
    {
        foreach (var name in apps.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (!_live.TryGetValue(name, out var adapter)) continue;
            try { adapter.EndOfRun(keepOpen); }
            catch { /* 收尾尽力而为：别把一次成功的请求变成失败 */ }
        }
    }

    public async ValueTask DisposeAsync()
    {
        if (KeepOpen)
        {
            // 不调适配器的 DisposeAsync：它里面会 Quit 自己拉起的 Excel / 关浏览器会话。
            // 这里只丢掉引用，剩下的交给进程退出——应用那边保持打开，下一次 attach 直接复用。
            _live.Clear();
            return;
        }

        foreach (var adapter in _live.Values)
        {
            try { await adapter.DisposeAsync().ConfigureAwait(false); }
            catch { /* 关闭失败不影响退出 */ }
        }
        _live.Clear();
    }
}