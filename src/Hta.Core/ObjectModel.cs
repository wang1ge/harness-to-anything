using System.Text.Json;

namespace Hta.Core;

/// <summary>对象模型里的一个类型（Excel 的 Chart、Range …）。</summary>
public sealed class ObjType
{
    public string Name { get; init; } = "";
    public string Kind { get; init; } = "";
    public List<ObjMember> Members { get; init; } = new();
}

/// <summary>类型的一个成员。Kind：m=方法、get=只读属性、put=只写属性、get/put=可读写属性。</summary>
public sealed class ObjMember
{
    public string Name { get; init; } = "";
    public string Kind { get; init; } = "m";
    public List<string> Params { get; init; } = new();
    public string Returns { get; init; } = "";

    /// <summary>不带类型前缀的签名，例如 <c>AddChart2(ChartType, [Left], …)</c>；枚举常量是 <c>xlColumnClustered = 51</c>。</summary>
    public string Signature => Kind == "const"
        ? Name + " = " + Returns
        : Name + "(" + string.Join(", ", Params) + ")";

    public string KindText => Kind switch
    {
        "m" => "方法",
        "get" => "只读",
        "put" => "只写",
        "get/put" => "读写",
        "const" => "常量",
        _ => Kind,
    };
}

/// <summary>一次发现命中的一条：类型级（Member 为 null）或某个具体成员。</summary>
public sealed record DiscoverHit(
    string TypeName,
    string? Member,
    string Kind,
    IReadOnlyList<string> Params,
    string Returns,
    int Score,
    int MemberCount)
{
    public string? Signature => Member is null
        ? null
        : Kind == "const"
            ? Member + " = " + Returns
            : Member + "(" + string.Join(", ", Params) + ")";
}

/// <summary>发现结果：原始查询、展开后的检索词、命中列表。</summary>
public sealed record DiscoverResult(string Query, IReadOnlyList<string> Terms, IReadOnlyList<DiscoverHit> Hits);

/// <summary>能回答「这个词在对象模型里叫什么」的能力包。目前只有 Excel 实现。</summary>
public interface IDiscoverable
{
    DiscoverResult Discover(string query, int limit);
}

/// <summary>
/// 一份类型库导出的对象模型：只读、可检索。数据由 <c>scripts/build-object-model.ps1</c> 生成。
/// </summary>
public sealed class ObjectModel
{
    private static readonly string[] Boilerplate =
    {
        "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo",
        "GetIDsOfNames", "Invoke", "_NewEnum",
    };

    private readonly Dictionary<string, ObjType> _types = new(StringComparer.OrdinalIgnoreCase);

    public string Lib { get; private init; } = "";
    public string Path { get; private init; } = "";
    public IReadOnlyList<ObjType> Types { get; private init; } = Array.Empty<ObjType>();

    public ObjType? Find(string name) => _types.TryGetValue(Normalize(name), out var type) ? type : null;

    public static ObjectModel Load(Stream stream)
    {
        using var doc = JsonDocument.Parse(stream);
        var root = doc.RootElement;

        var types = new List<ObjType>();
        if (root.TryGetProperty("types", out var typeArray) && typeArray.ValueKind == JsonValueKind.Array)
        {
            foreach (var t in typeArray.EnumerateArray())
            {
                var members = new List<ObjMember>();
                if (t.TryGetProperty("members", out var memberArray) && memberArray.ValueKind == JsonValueKind.Array)
                {
                    foreach (var m in memberArray.EnumerateArray())
                    {
                        var pars = new List<string>();
                        if (m.TryGetProperty("p", out var p) && p.ValueKind == JsonValueKind.Array)
                        {
                            foreach (var item in p.EnumerateArray())
                            {
                                var text = item.GetString();
                                if (!string.IsNullOrEmpty(text)) { pars.Add(text!); }
                            }
                        }

                        members.Add(new ObjMember
                        {
                            Name = Str(m, "n"),
                            Kind = Str(m, "k"),
                            Params = pars,
                            Returns = Str(m, "r"),
                        });
                    }
                }

                if (members.Count == 0) { continue; }
                types.Add(new ObjType { Name = Str(t, "name"), Kind = Str(t, "kind"), Members = members });
            }
        }

        return new ObjectModel
        {
            Lib = Str(root, "lib"),
            Path = Str(root, "path"),
            Types = types,
        }.Index();
    }

    public static ObjectModel Load(string file)
    {
        using var stream = File.OpenRead(file);
        return Load(stream);
    }

    private ObjectModel Index()
    {
        foreach (var type in Types)
        {
            _types[Normalize(type.Name)] = type;
        }

        return this;
    }

    /// <summary>把「Chart.ChartType」这类检索词解析成命中；认不出返回空。</summary>
    public IEnumerable<DiscoverHit> Resolve(string term)
    {
        term = term.Trim();
        if (term.Length == 0) { yield break; }

        var dot = term.IndexOf('.');
        if (dot > 0)
        {
            var type = Find(term[..dot]);
            if (type is null) { yield break; }

            var wanted = NormalizeMember(term[(dot + 1)..]);
            foreach (var member in type.Members)
            {
                if (!string.Equals(NormalizeMember(member.Name), wanted, StringComparison.OrdinalIgnoreCase)) { continue; }
                yield return Hit(type, member, 240);
                yield break;
            }

            yield break;
        }

        var exactType = Find(term);
        if (exactType is not null)
        {
            yield return TypeHit(exactType, 220);
            foreach (var member in Headline(exactType, 6)) { yield return Hit(exactType, member, 200); }
            yield break;
        }

        foreach (var type in Types)
        {
            foreach (var member in type.Members)
            {
                if (!string.Equals(NormalizeMember(member.Name), term, StringComparison.OrdinalIgnoreCase)) { continue; }
                yield return Hit(type, member, 210);
            }
        }
    }

    /// <summary>按名字做包含匹配（类型名优先）。</summary>
    public IEnumerable<DiscoverHit> Search(string keyword, int limit)
    {
        var needle = keyword.Trim();
        if (needle.Length == 0) { yield break; }

        var ranked = new List<(int Score, DiscoverHit Hit)>();

        foreach (var type in Types)
        {
            var score = Rank(type.Name, needle);
            if (score > 0) { ranked.Add((score + 20, TypeHit(type, score + 20))); }

            foreach (var member in type.Members)
            {
                var memberScore = Rank(NormalizeMember(member.Name), needle);
                if (memberScore > 0) { ranked.Add((memberScore, Hit(type, member, memberScore))); }
            }
        }

        foreach (var item in ranked.OrderByDescending(x => x.Score).ThenBy(x => x.Hit.TypeName).ThenBy(x => x.Hit.Member))
        {
            yield return item.Hit;
            if (--limit <= 0) { yield break; }
        }
    }

    private static int Rank(string name, string needle)
    {
        if (string.Equals(name, needle, StringComparison.OrdinalIgnoreCase)) { return 150; }
        if (name.StartsWith(needle, StringComparison.OrdinalIgnoreCase)) { return 120; }
        if (name.Contains(needle, StringComparison.OrdinalIgnoreCase)) { return 80; }
        return 0;
    }

    private static DiscoverHit TypeHit(ObjType type, int score) =>
        new(type.Name, null, "type", Array.Empty<string>(), type.Kind, score, type.Members.Count);

    private static DiscoverHit Hit(ObjType type, ObjMember member, int score) =>
        new(type.Name, member.Name, member.Kind, member.Params, member.Returns, score, type.Members.Count);

    /// <summary>
    /// 类型级命中时展示的样例。挑「能干活」的成员：常见动作名 &gt; 带参数的调用 &gt; 有具体返回类型的属性；
    /// 纯字母序的话 Chart 会先给出 Arcs/Lines 这种老式绘图方法，看着像噪声。
    /// </summary>
    private static IEnumerable<ObjMember> Headline(ObjType type, int count)
    {
        static int Rank(ObjMember member)
        {
            if (Verbs.Contains(member.Name)) { return 400; }
            if (member.Kind == "m" && member.Name.Contains("Add")) { return 350; }
            if (member.Kind == "m" && member.Name.Contains("Create")) { return 340; }
            if (member.Kind == "m" && member.Params.Count >= 2) { return 300; }
            if (member.Kind is "get" or "get/put" && !string.IsNullOrEmpty(member.Returns) && member.Returns != "variant") { return 260; }
            if (member.Kind is "get" or "get/put") { return 200; }
            if (member.Kind == "m") { return 180; }
            return 100;
        }

        return type.Members
            .Where(member => !Boring.Contains(member.Name))
            .OrderByDescending(Rank)
            .ThenByDescending(m => m.Params.Count)
            .ThenBy(m => m.Name, StringComparer.Ordinal)
            .Take(count);
    }

    /// <summary>每个对象都有的样板属性、以及老式绘图方法，样例里出现只是噪声。</summary>
    private static readonly HashSet<string> Boring = new(StringComparer.OrdinalIgnoreCase)
    {
        "Application", "Creator", "Parent", "GetProperty", "SetProperty", "Arcs", "Lines", "Child",
    };

    private static readonly HashSet<string> Verbs = new(StringComparer.OrdinalIgnoreCase)
    {
        "Add", "Add2", "AddChart", "AddChart2", "AddPicture", "AddTextbox", "Create", "New", "Insert",
        "Open", "Save", "SaveAs", "Close", "Export", "ExportAsFixedFormat", "SetSourceData", "ChartWizard",
        "ApplyChartTemplate", "Refresh", "Sort", "AutoFilter", "Find", "Replace", "PrintOut", "Select",
        "Activate", "Copy", "Move", "Delete", "Calculate", "Recalculate", "Run", "Evaluate",
    };

    private static string Normalize(string name)
    {
        var n = name.Trim();
        if (n.StartsWith('_')) { n = n[1..]; }
        return n;
    }

    private static string NormalizeMember(string name)
    {
        var n = name.Trim();
        while (n.StartsWith('_')) { n = n[1..]; }
        return n;
    }

    private static string Str(JsonElement element, string name) =>
        element.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
            ? value.GetString() ?? ""
            : "";

    /// <summary>从程序集内嵌资源读一份对象模型。</summary>
    public static ObjectModel LoadEmbedded(System.Reflection.Assembly assembly, string resourceName)
    {
        using var stream = assembly.GetManifestResourceStream(resourceName)
            ?? throw new OpException($"程序集 {assembly.GetName().Name} 里没有对象模型资源 {resourceName}");
        return Load(stream);
    }

    /// <summary>把检索词展开成命中：先按检索词解析，不够再按原文做包含搜索。</summary>
    public DiscoverResult Discover(IEnumerable<string> terms, string query, int limit)
    {
        var hits = new List<DiscoverHit>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var used = new List<string>();

        void Add(DiscoverHit hit)
        {
            var key = hit.TypeName + "." + (hit.Member ?? "");
            if (seen.Add(key)) { hits.Add(hit); }
        }

        foreach (var term in terms)
        {
            if (string.IsNullOrWhiteSpace(term)) { continue; }
            used.Add(term.Trim());
            foreach (var hit in Resolve(term)) { Add(hit); }
        }

        if (hits.Count == 0 || hits.TrueForAll(h => h.Member is null))
        {
            foreach (var hit in Search(query, Math.Max(limit * 20, 200))) { Add(hit); }
        }

        var ordered = Grouped(hits)
            .Take(Math.Max(limit, 1))
            .SelectMany(group => group)
            .ToList();

        return new DiscoverResult(query, used, ordered);
    }

    /// <summary>
    /// 按类型分组：类型内最好得分高的组在前，组内按得分降序。
    /// `--limit` 数的是**类型**而不是行，否则一个类型命中后它的示例方法会被截掉，
    /// 输出里就只剩一个空标题。
    /// </summary>
    public static IEnumerable<List<DiscoverHit>> Grouped(IEnumerable<DiscoverHit> hits) =>
        hits.GroupBy(hit => hit.TypeName, StringComparer.Ordinal)
            .Select(group => group
                .OrderByDescending(hit => hit.Score)
                .ThenBy(hit => hit.Member ?? "", StringComparer.Ordinal)
                .ToList())
            .OrderByDescending(group => group[0].Score)
            .ThenBy(group => group[0].TypeName, StringComparer.Ordinal);

    /// <summary>剔除 IUnknown/IDispatch 样板成员，供生成脚本与测试共用。</summary>
    public static bool IsBoilerplate(string memberName) =>
        Boilerplate.Contains(memberName, StringComparer.OrdinalIgnoreCase);
}