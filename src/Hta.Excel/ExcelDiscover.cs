using System.Reflection;
using System.Text.Json;
using Hta.Core;

namespace Hta.Excel;

/// <summary>
/// Excel 对象模型的检索入口：内嵌的类型库目录（<c>object-model.json</c>）加上一份
/// 中文别名表（<c>aliases.json</c>），让 <c>hta discover excel 数据标签</c> 这种问法
/// 能落到具体的成员签名上。
/// </summary>
internal static class ExcelDiscover
{
    private const string ModelResource = "Hta.Excel.object-model.json";
    private const string AliasResource = "Hta.Excel.aliases.json";

    private static readonly Lazy<State> Data = new(Load, LazyThreadSafetyMode.ExecutionAndPublication);

    private sealed class State
    {
        public ObjectModel Model { get; init; } = null!;
        public Dictionary<string, string[]> Aliases { get; init; } = new(StringComparer.OrdinalIgnoreCase);
    }

    internal static DiscoverResult Search(string query, int limit)
    {
        var state = Data.Value;
        var terms = new List<string>();

        if (state.Aliases.TryGetValue(query.Trim(), out var mapped))
        {
            terms.AddRange(mapped);
        }

        terms.Add(query);

        return state.Model.Discover(terms.Distinct(StringComparer.OrdinalIgnoreCase), query, limit);
    }

    private static State Load()
    {
        var assembly = typeof(ExcelDiscover).Assembly;
        return new State
        {
            Model = ObjectModel.LoadEmbedded(assembly, ModelResource),
            Aliases = LoadAliases(assembly, AliasResource),
        };
    }

    private static Dictionary<string, string[]> LoadAliases(Assembly assembly, string resourceName)
    {
        using var stream = assembly.GetManifestResourceStream(resourceName)
            ?? throw new OpException($"程序集 {assembly.GetName().Name} 里没有别名表 {resourceName}");

        using var doc = JsonDocument.Parse(stream);
        var aliases = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
        foreach (var property in doc.RootElement.EnumerateObject())
        {
            if (property.Name.StartsWith('_')) { continue; }
            if (property.Value.ValueKind != JsonValueKind.Array) { continue; }

            var terms = property.Value.EnumerateArray()
                .Where(v => v.ValueKind == JsonValueKind.String)
                .Select(v => v.GetString() ?? "")
                .Where(v => v.Length > 0)
                .ToArray();

            if (terms.Length > 0) { aliases[property.Name] = terms; }
        }

        return aliases;
    }
}