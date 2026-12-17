using System.Reflection;
using System.Runtime.Loader;
using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 一个应用包的元数据（<c>hta.app.json</c>）。包目录里放这个文件 + 适配器 dll + 它自己的资源，
/// 内核不认识任何具体应用，只按这份清单加载。
/// </summary>
public sealed class AppManifest
{
    /// <summary>应用 id，也是 op 前缀（excel → excel.open）。</summary>
    public string Id { get; set; } = "";

    /// <summary>给人看的名字。</summary>
    public string Name { get; set; } = "";

    /// <summary>语义层：L0（原生 API/COM）/ L1（UIA）/ L2（截图）。</summary>
    public string Layer { get; set; } = "L0";

    /// <summary>适配器版本，安装/升级时比较。</summary>
    public string Version { get; set; } = "0.0.0";

    /// <summary>要求的内核最低版本；为空表示不检查。</summary>
    public string? MinCore { get; set; }

    /// <summary>入口 dll 文件名（相对包目录）。</summary>
    public string Entry { get; set; } = "";

    /// <summary>额外资源（模板、示例、图标），安装时原样解压。</summary>
    public List<string> Assets { get; set; } = new();

    public string? Description { get; set; }

    /// <summary>`process`（默认，每包一个宿主进程）或 `inproc`（调试用，直接加载进当前进程）。</summary>
    public string Isolation { get; set; } = "process";

    /// <summary>
    /// 安全档位：`normal`（默认，去掉特权 + 作业对象约束）或 `strict`（再加降完整性、工作目录 ACL、禁网）。
    /// 安装时展示并记审计；从 strict 放宽到 normal、或新增能力，都要调用方显式确认。
    /// </summary>
    public string Sandbox { get; set; } = "normal";

    /// <summary>包自带的能力包文件名（打包时复制进包目录），宿主据此在不启动进程的情况下列出 op。</summary>
    public string? Pack { get; set; }

    /// <summary>自声明能力（uia / clipboard / com / fs / net / process / input / screen），供展示与策略用。</summary>
    public List<string> Capabilities { get; set; } = new();

    /// <summary>
    /// 资源级授权：<c>{"fs": ["C:\\work"], "net": ["api.example.com:443"]}</c>。
    /// 键必须是已知能力名；不写某个键 = 该类资源不受限，写了空数组 = 一个都不许。
    /// </summary>
    public Dictionary<string, List<string>> Grants { get; set; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>可用的隔离档位。</summary>
    public static readonly string[] SandboxModes = { "normal", "strict" };

    /// <summary>认识的能力名；写错（拼写/别名）直接拒绝，免得声明形同虚设。</summary>
    public static readonly string[] KnownCapabilities = Hta.Core.Capabilities.Known;

    public bool IsStrict => string.Equals((Sandbox ?? "").Trim(), "strict", StringComparison.OrdinalIgnoreCase);

    /// <summary>该类资源是否被清单限定了范围（写了 grants 的这个键）。</summary>
    public bool HasGrant(string capability) =>
        Grants is not null && Grants.Keys.Any(k => string.Equals(k.Trim(), capability, StringComparison.OrdinalIgnoreCase));

    /// <summary>取某个能力的授权项（fs 已展开为绝对路径）；没写返回 null。</summary>
    public IReadOnlyList<string>? Grant(string capability)
    {
        if (Grants is null) return null;
        foreach (var pair in Grants)
        {
            if (!string.Equals(pair.Key.Trim(), capability, StringComparison.OrdinalIgnoreCase)) continue;
            var values = pair.Value ?? new List<string>();
            return string.Equals(capability, "fs", StringComparison.OrdinalIgnoreCase)
                ? ResourceGrants.ExpandRoots(values)
                : values;
        }
        return null;
    }

    /// <summary>fs 授权是否允许这个路径；清单没写 fs = 不受限。</summary>
    public bool AllowsPath(string path)
    {
        var roots = Grant("fs");
        return roots is null || ResourceGrants.FsAllows(roots, path);
    }

    /// <summary>net 授权是否允许这个地址；清单没写 net = 不受限。</summary>
    public bool AllowsAddress(string address)
    {
        var granted = Grant("net");
        return granted is null || ResourceGrants.NetAllows(granted, address);
    }

    /// <summary>安装/列表展示用的一行摘要。</summary>
    public string Describe()
    {
        var caps = Capabilities.Count == 0 ? "-" : string.Join("+", Capabilities);
        var text = $"isolation={Isolation} sandbox={Sandbox} capabilities={caps}";
        var fs = Grant("fs");
        if (fs is not null) text += $" fs={ResourceGrants.Describe(fs)}";
        var net = Grant("net");
        if (net is not null) text += $" net={ResourceGrants.Describe(net)}";
        return text;
    }

    public static AppManifest Load(string file)
    {
        AppManifest? manifest;
        try
        {
            manifest = JsonSerializer.Deserialize<AppManifest>(File.ReadAllText(file), Wire.Json);
        }
        catch (JsonException ex)
        {
            throw new OpException($"hta.app.json 格式坏了（{file}）：{ex.Message}");
        }

        if (manifest is null) throw new OpException($"hta.app.json 是空的：{file}");
        manifest.Validate(file);
        return manifest;
    }

    public void Validate(string? source = null)
    {
        var where = source is null ? "" : $"（{source}）";
        if (string.IsNullOrWhiteSpace(Id)) throw new OpException($"hta.app.json 缺少 id{where}");
        if (!Id.All(ch => char.IsLetterOrDigit(ch) || ch is '-' or '_'))
            throw new OpException($"hta.app.json 的 id 只能字母数字和 -_：{Id}");
        if (string.IsNullOrWhiteSpace(Entry)) throw new OpException($"hta.app.json 缺少 entry{where}");

        var isolation = (Isolation ?? "").Trim().ToLowerInvariant();
        if (isolation.Length > 0 && isolation is not ("process" or "inproc" or "user"))
            throw new OpException($"hta.app.json 的 isolation 只能是 process、inproc 或 user：{Isolation}{where}");

        var sandbox = (Sandbox ?? "").Trim().ToLowerInvariant();
        if (!SandboxModes.Contains(sandbox))
            throw new OpException($"hta.app.json 的 sandbox 只能是 normal 或 strict：{Sandbox}{where}");

        if (Grants is not null)
        {
            foreach (var pair in Grants)
            {
                var key = (pair.Key ?? "").Trim().ToLowerInvariant();
                if (!KnownCapabilities.Contains(key))
                    throw new OpException($"hta.app.json 的 grants 里有不认识的能力「{pair.Key}」{where}；可用：{string.Join(" / ", KnownCapabilities)}");
                foreach (var item in pair.Value ?? new List<string>())
                {
                    if (string.IsNullOrWhiteSpace(item))
                        throw new OpException($"hta.app.json 的 grants.{key} 里有空项{where}");
                    if (key == "fs")
                    {
                        try { ResourceGrants.ExpandRoot(item); }
                        catch (Exception ex) { throw new OpException($"hta.app.json 的 grants.fs 路径「{item}」不合法{where}：{ex.Message}"); }
                    }
                }
            }
        }

        foreach (var capability in Capabilities)
        {
            var name = (capability ?? "").Trim().ToLowerInvariant();
            if (!KnownCapabilities.Contains(name))
                throw new OpException(
                    $"hta.app.json 的 capabilities 里有不认识的项「{capability}」{where}；可用：{string.Join(" / ", KnownCapabilities)}");
        }
    }
}

/// <summary>
/// 升级时的权限变化检查：放宽档位、新增能力都算扩权，必须让人看见并显式确认。
/// 收紧（strict 更严、能力变少）不需要确认。
/// </summary>
public static class SandboxGuard
{
    /// <summary>返回本次升级里所有「扩权」项；空表示没有放宽。</summary>
    public static List<string> Loosenings(AppManifest? before, AppManifest after)
    {
        var changes = new List<string>();
        if (before is null) return changes;

        if (before.IsStrict && !after.IsStrict)
            changes.Add($"sandbox 从 strict 放宽到 {after.Sandbox}");

        var old = before.Capabilities
            .Select(c => (c ?? "").Trim().ToLowerInvariant())
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        foreach (var capability in after.Capabilities)
        {
            var name = (capability ?? "").Trim().ToLowerInvariant();
            if (name.Length > 0 && !old.Contains(name)) changes.Add($"新增能力 {name}");
        }

        // 授权范围变大也是扩权：新增目录、或从「受限」变成「不受限」
        foreach (var pair in after.Grants ?? new Dictionary<string, List<string>>())
        {
            var capability = pair.Key.Trim().ToLowerInvariant();
            var previousGrant = before.Grant(capability);
            if (previousGrant is null)
            {
                changes.Add($"新增 {capability} 授权（{ResourceGrants.Describe(pair.Value ?? new List<string>())}）");
                continue;
            }
            var values = capability == "fs" ? ResourceGrants.ExpandRoots(pair.Value ?? new List<string>()) : (IReadOnlyList<string>)(pair.Value ?? new List<string>());
            var added = values.Where(v => !previousGrant.Contains(v, StringComparer.OrdinalIgnoreCase)).ToList();
            if (added.Count > 0) changes.Add($"{capability} 授权放宽：新增 {ResourceGrants.Describe(added)}");
        }
        foreach (var capability in before.Grants?.Keys ?? Enumerable.Empty<string>())
        {
            if (after.Grant(capability) is null) changes.Add($"取消 {capability} 授权范围限制（改为不受限）");
        }
        return changes;
    }
}

/// <summary>已安装的一个应用包：清单 + 目录。</summary>
public sealed record InstalledApp(AppManifest Manifest, string Directory)
{
    public string EntryPath => Path.Combine(Directory, Manifest.Entry);
    public string Id => Manifest.Id;
}

/// <summary>
/// 按目录发现应用包。默认 <c>%LOCALAPPDATA%\hta\apps</c>，可用 <c>HTA_APPS</c> 覆盖；
/// 每个子目录必须含 <c>hta.app.json</c>。坏包不会让内核起不来，只在 <see cref="Warnings"/> 里记一笔。
/// </summary>
public sealed class AppCatalog
{
    private readonly List<string> _warnings = new();

    public static string Dir =>
        Environment.GetEnvironmentVariable("HTA_APPS") is { Length: > 0 } custom
            ? Path.GetFullPath(HtaPaths.Expand(custom))
            : Path.Combine(HtaPaths.Root, "apps");

    /// <summary>签名密钥目录：<c>%LOCALAPPDATA%\hta\keys</c>。</summary>
    public static string KeyDir => Path.Combine(HtaPaths.Root, "keys");

    public IReadOnlyList<string> Warnings => _warnings;

    /// <summary>扫描已安装的包，按 id 去重（同 id 以目录名排序第一个为准）。</summary>
    public IReadOnlyList<InstalledApp> Discover()
    {
        _warnings.Clear();
        var dir = Dir;
        if (!Directory.Exists(dir)) return Array.Empty<InstalledApp>();

        var result = new List<InstalledApp>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var sub in Directory.GetDirectories(dir).OrderBy(x => x, StringComparer.OrdinalIgnoreCase))
        {
            var manifestFile = Path.Combine(sub, "hta.app.json");
            if (!File.Exists(manifestFile)) continue;

            InstalledApp app;
            try
            {
                var manifest = AppManifest.Load(manifestFile);
                if (!File.Exists(Path.Combine(sub, manifest.Entry)))
                {
                    _warnings.Add($"{Path.GetFileName(sub)}：清单指向的 {manifest.Entry} 不存在，跳过");
                    continue;
                }
                app = new InstalledApp(manifest, sub);
            }
            catch (OpException ex)
            {
                _warnings.Add($"{Path.GetFileName(sub)}：{ex.Message}");
                continue;
            }

            if (!seen.Add(app.Id))
            {
                _warnings.Add($"{app.Id}：有重复的包目录，用 {Path.GetFileName(sub)} 之前的那个");
                continue;
            }

            result.Add(app);
        }

        return result;
    }

    public InstalledApp? Find(string id) =>
        Discover().FirstOrDefault(x => string.Equals(x.Id, id, StringComparison.OrdinalIgnoreCase));
}

/// <summary>
/// 每个应用一个独立的 <see cref="AssemblyLoadContext"/>，互不干扰；Hta.Core 始终共用主上下文，
/// 这样适配器看到的 <see cref="IAppAdapter"/> 才是同一个类型。
/// </summary>
public sealed class AppLoadContext : AssemblyLoadContext
{
    private readonly AssemblyDependencyResolver _resolver;

    public AppLoadContext(InstalledApp app) : base("hta-app-" + app.Id, isCollectible: true)
    {
        _resolver = new AssemblyDependencyResolver(app.EntryPath);
    }

    protected override Assembly? Load(AssemblyName assemblyName)
    {
        // 内核与宿主框架必须共用默认上下文，否则接口类型对不上（InvalidCastException 的经典来源）
        if (string.Equals(assemblyName.Name, "Hta.Core", StringComparison.OrdinalIgnoreCase)) return null;

        var path = _resolver.ResolveAssemblyToPath(assemblyName);
        return path is null ? null : LoadFromAssemblyPath(path);
    }

    protected override IntPtr LoadUnmanagedDll(string unmanagedDllName)
    {
        var path = _resolver.ResolveUnmanagedDllToPath(unmanagedDllName);
        return path is null ? IntPtr.Zero : LoadUnmanagedDllFromPath(path);
    }
}

/// <summary>把一个应用包装成一个延迟创建的适配器工厂。</summary>
public static class AppFactory
{
    public static Func<IAppAdapter> Create(InstalledApp app)
    {
        return () =>
        {
            var context = new AppLoadContext(app);
            var assembly = context.LoadFromAssemblyPath(app.EntryPath);
            var type = assembly.GetTypes().FirstOrDefault(t =>
                !t.IsAbstract && typeof(IAppAdapter).IsAssignableFrom(t));
            if (type is null)
                throw new OpException($"{app.Id} 包里找不到实现 IAppAdapter 的类型（{app.EntryPath}）");

            var instance = Activator.CreateInstance(type)
                           ?? throw new OpException($"{app.Id} 的适配器无法实例化：{type.FullName}");
            return (IAppAdapter)instance;
        };
    }

    /// <summary>把发现到的包全部注册进注册表，并返回扫描警告（供 apps 命令显示）。</summary>
    public static IReadOnlyList<string> RegisterAll(AdapterRegistry registry, AppCatalog catalog)
    {
        foreach (var app in catalog.Discover()) registry.Register(app.Id, Create(app));
        return catalog.Warnings;
    }
}