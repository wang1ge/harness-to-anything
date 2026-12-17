using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Hta.Core;

/// <summary>
/// 配方（pack.json 里的 <c>recipes</c>）→ 可执行步骤。
///
/// <para>
/// 配方原本只是给模型看的「这类事要按这几步做」，写死的是 op 名字；真正跑起来还得
/// 人工把每一步的参数补齐。这里把它变成 <c>exec.script</c> 能直接吃的东西：
/// </para>
/// <code>
/// hta run exec.script --args "{\"recipe\":\"excel.把明细表按维度汇总\",\"args\":{\"1\":{\"path\":\"a.xlsx\"}}}"
/// </code>
/// <para>
/// 任务名用<b>包含</b>匹配（中文短语太长，没人会一字不差敲）。命中多个就报错列出来，
/// 不猜——猜错一步就可能改错文件。
/// </para>
/// </summary>
public static class Recipes
{
    /// <summary>
    /// 一条解析出来的配方：属于哪个包、任务名、按顺序要跑的 op（已带包前缀）、
    /// 配方自带的完整步骤/默认参数（可选，有就直接跑得起来）。
    /// </summary>
    public sealed record Resolved(
        string App,
        string Task,
        IReadOnlyList<string> Ops,
        string? Note,
        IReadOnlyList<JsonElement>? Steps = null,
        JsonElement? Args = null);

    /// <summary>
    /// 解析 <c>"excel"</c>、<c>"excel.把明细表"</c> 或 <c>"把明细表"</c>：
    /// 前缀是包名就只在这个包里找，否则在所有包里找任务名包含这段文字的配方。
    /// </summary>
    public static Resolved Resolve(string spec, AdapterRegistry registry)
    {
        if (string.IsNullOrWhiteSpace(spec))
            throw new OpException("recipe 不能为空（写法：包名.任务名片段，如 excel.透视表）");

        var text = spec.Trim();
        string? app = null;
        var task = text;
        var dot = text.IndexOf('.');
        if (dot > 0)
        {
            var prefix = text[..dot];
            if (registry.Has(prefix))
            {
                app = prefix;
                task = text[(dot + 1)..].Trim();
            }
        }
        else if (registry.Has(text))
        {
            // 只说包名（"excel"）：这个包的配方全算候选，命中多条时让调用方说具体点
            app = text;
            task = "";
        }

        var candidates = new List<Resolved>();
        foreach (var adapter in registry.Materialize())
        {
            if (app is not null && !string.Equals(adapter.Name, app, StringComparison.OrdinalIgnoreCase)) continue;

            foreach (var recipe in PackOf(adapter).Recipes)
            {
                if (task.Length > 0 && !recipe.Task.Contains(task, StringComparison.OrdinalIgnoreCase)) continue;
                candidates.Add(new Resolved(adapter.Name, recipe.Task, recipe.Ops, recipe.Note, recipe.Steps, recipe.Args));
            }
        }

        if (candidates.Count == 1) return candidates[0];

        if (candidates.Count == 0)
        {
            var where = app is null ? "" : $"（{app} 里）";
            throw new OpException($"没有匹配「{spec}」的配方{where}。用 hta apps --json 看各包的 recipes");
        }

        var list = string.Join("、", candidates.Take(6).Select(c => $"{c.App}.{c.Task}"));
        throw new OpException($"「{spec}」匹配到 {candidates.Count} 条配方，说具体点：{list}");
    }

    /// <summary>
    /// 优先读安装目录里的 pack.json：配方是给人和模型看的说明，改一条不该逼着重新编译适配器
    /// （适配器里的副本是编译时嵌进去的，只有装包时才换）。读不到才退回适配器自带的那份。
    /// </summary>
    private static CapabilityPack PackOf(IAppAdapter adapter)
    {
        try
        {
            var file = Path.Combine(HtaPaths.Root, "apps", adapter.Name, "pack.json");
            if (File.Exists(file)) return CapabilityPack.Parse(File.ReadAllText(file, Encoding.UTF8));
        }
        catch (Exception)
        {
            // 安装目录里的那份坏了就退回内嵌的，不让一条配方挡住整条脚本
        }

        return adapter.Pack;
    }
}

/// <summary>
/// 断点：每步成功后把进度落到 <c>%HTA_HOME%\scripts\&lt;名字&gt;.json</c>，
/// 同一条脚本再跑时跳过已经成功的步骤（配上幂等键，连「成功但没写进断点」的边界也安全）。
/// </summary>
public sealed class ScriptCheckpoint
{
    private readonly List<Entry> _done = new();

    private ScriptCheckpoint(string path, string key) => (Path, Key) = (path, key);

    public string Path { get; }
    public string Key { get; }

    public sealed class Entry
    {
        public int Step { get; set; }
        public string? Id { get; set; }
        public string Op { get; set; } = "";
        public string? Data { get; set; }
    }

    public IReadOnlyList<Entry> Done => _done;

    public Entry? Find(int step, string op) =>
        _done.FirstOrDefault(e => e.Step == step && string.Equals(e.Op, op, StringComparison.OrdinalIgnoreCase));

    /// <summary>
    /// 打开断点。<paramref name="name"/> 可以是名字（落在 scripts 目录）也可以是路径。
    /// <paramref name="fingerprint"/> 用来判定「还是不是同一条脚本」——步骤变了就不复用旧进度。
    /// </summary>
    public static ScriptCheckpoint Open(string name, string fingerprint)
    {
        var file = ResolvePath(name);
        var checkpoint = new ScriptCheckpoint(file, fingerprint);
        if (!System.IO.File.Exists(file)) return checkpoint;

        try
        {
            var saved = JsonSerializer.Deserialize<Saved>(System.IO.File.ReadAllText(file), Wire.Json);
            if (saved is null) return checkpoint;

            // 脚本改过（步骤不同）就作废旧进度，别拿旧结果冒充新的一步
            if (!string.Equals(saved.Fingerprint, fingerprint, StringComparison.Ordinal)) return checkpoint;

            checkpoint._done.AddRange(saved.Done);
        }
        catch (Exception)
        {
            // 断点文件坏了就当没有：宁可重跑，也不要拿半截进度骗人
        }

        return checkpoint;
    }

    private static string ResolvePath(string name)
    {
        var trimmed = name.Trim();
        var looksLikePath = trimmed.Contains('\\') || trimmed.Contains('/') ||
                            trimmed.EndsWith(".json", StringComparison.OrdinalIgnoreCase);
        if (looksLikePath) return System.IO.Path.GetFullPath(HtaPaths.Expand(trimmed));

        var safe = new string(trimmed.Select(c => char.IsLetterOrDigit(c) || c is '-' or '_' or '.' ? c : '-').ToArray());
        return System.IO.Path.Combine(HtaPaths.Root, "scripts", safe + ".json");
    }

    public void Mark(int step, string? id, string op, object? data)
    {
        _done.RemoveAll(e => e.Step == step && string.Equals(e.Op, op, StringComparison.OrdinalIgnoreCase));
        _done.Add(new Entry
        {
            Step = step,
            Id = id,
            Op = op,
            Data = data is null ? null : JsonSerializer.Serialize(data, Wire.Json),
        });
        Save();
    }

    public void Clear()
    {
        _done.Clear();
        try { if (System.IO.File.Exists(Path)) System.IO.File.Delete(Path); } catch { /* 删不掉就让下次覆盖 */ }
    }

    private void Save()
    {
        var dir = System.IO.Path.GetDirectoryName(Path);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        var payload = new Saved
        {
            Fingerprint = Key,
            Updated = DateTimeOffset.Now.ToString("O"),
            Done = _done.ToList(),
        };
        System.IO.File.WriteAllText(Path, JsonSerializer.Serialize(payload, Wire.Json), new UTF8Encoding(false));
    }

    /// <summary>同一条脚本的指纹：步骤文本的 SHA-256（短）。</summary>
    public static string Fingerprint(JsonElement steps) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(steps.GetRawText())))[..16].ToLowerInvariant();

    private sealed class Saved
    {
        public int Version { get; set; } = 1;
        public string Fingerprint { get; set; } = "";
        public string Updated { get; set; } = "";
        public List<Entry> Done { get; set; } = new();
    }
}

/// <summary>
/// 脚本级别的 per-app 授权：脚本可以声明 <c>apps:["excel","word"]</c>，
/// 声明了就要求每个步骤的 op 前缀落在声明里、包都已安装、并且服务端开放了这些包。
/// 不声明时不额外限制（仍然受每个 op 自己的能力位与服务端 <c>--allow-app</c> 约束）。
/// </summary>
public static class ScriptApps
{
    public static void Check(IReadOnlyList<string> declared, IReadOnlyList<string> stepOps, AdapterRegistry registry,
        IReadOnlyList<string>? serverAllowed)
    {
        foreach (var app in declared)
        {
            if (!registry.Has(app))
                throw new OpException($"脚本声明要用 {app}，但这台机器上没有装这个包（已装：{string.Join(", ", registry.Names)}）");

            if (serverAllowed is { Count: > 0 } &&
                !serverAllowed.Contains(app, StringComparer.OrdinalIgnoreCase))
            {
                throw new OpException($"脚本声明要用 {app}，但本服务没开放它（开放：{string.Join(", ", serverAllowed)}）");
            }
        }

        // 没声明 apps 就不额外限制：脚本要碰什么由每一步自己的 op 权限决定
        if (declared.Count == 0) return;

        foreach (var op in stepOps)
        {
            var app = AppOf(op);
            if (app is not null && !declared.Contains(app, StringComparer.OrdinalIgnoreCase))
            {
                throw new OpException(
                    $"脚本声明只碰 {string.Join("、", declared)}，却有一步是 {op}（{app}）。要么把 {app} 加进 apps，要么去掉那一步");
            }
        }
    }

    /// <summary>取 op 的包名（<c>excel.write</c> → <c>excel</c>）；没有前缀返回 null。</summary>
    public static string? AppOf(string op)
    {
        var dot = op.IndexOf('.');
        return dot <= 0 ? null : op[..dot];
    }
}
