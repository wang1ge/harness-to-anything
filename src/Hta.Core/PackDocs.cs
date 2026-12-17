using System.Text.Json;
using System.Text.Json.Nodes;

namespace Hta.Core;

/// <summary>一个"任务 → op 序列"的配方。装在包里，随安装走。</summary>
public sealed class Recipe
{
    /// <summary>一句话任务描述，用户/模型能认出来的说法。</summary>
    public string Task { get; set; } = "";

    /// <summary>顺序执行的 op 名（可带 <c>app.</c> 前缀，校验时会去掉）。</summary>
    public List<string> Ops { get; set; } = new();

    /// <summary>
    /// 完整步骤（带参数），格式同 <c>exec.script</c> 的 steps。给了它就按它跑，
    /// 比 <see cref="Ops"/> 多带参数，能一条命令跑完；两个都给时以它为准。
    /// </summary>
    public List<JsonElement>? Steps { get; set; }

    /// <summary>配方的默认参数（同 <c>exec.script</c> 的 args 映射）；调用方给了就覆盖。</summary>
    public JsonElement? Args { get; set; }

    /// <summary>这条配方的关键注意点（"先 calc 再 save"）。</summary>
    public string? Note { get; set; }
}

/// <summary>
/// 包的自描述部分（<c>recipes</c> / <c>gotchas</c> / <c>limits</c>）的校验与摘要。
/// 结构本身是纯数据，这里只做"别写错引用"的检查：recipe 里点名的 op 必须真的存在。
/// </summary>
public static class PackDocs
{
    /// <summary>校验并就地规范化；返回补全过前缀的 recipe op 名，方便测试断言。</summary>
    public static void Validate(CapabilityPack pack)
    {
        for (var i = 0; i < pack.Recipes.Count; i++)
        {
            var recipe = pack.Recipes[i] ?? throw new OpException($"能力包 {pack.App} 的 recipes 第 {i + 1} 条是 null");
            recipe.Task = (recipe.Task ?? "").Trim();
            if (recipe.Task.Length == 0)
                throw new OpException($"能力包 {pack.App} 的 recipes 第 {i + 1} 条没有 task");

            var hasSteps = recipe.Steps is { Count: > 0 };
            if ((recipe.Ops is null || recipe.Ops.Count == 0) && !hasSteps)
                throw new OpException($"能力包 {pack.App} 的 recipe「{recipe.Task}」没有 ops（也没有 steps）");

            if (recipe.Ops is not null)
            {
                for (var k = 0; k < recipe.Ops.Count; k++)
                {
                    var name = (recipe.Ops[k] ?? "").Trim();
                    if (name.Length == 0)
                        throw new OpException($"能力包 {pack.App} 的 recipe「{recipe.Task}」里有空 op");

                    recipe.Ops[k] = OpName(pack, name, recipe.Task);
                }
            }

            if (hasSteps)
            {
                for (var k = 0; k < recipe.Steps!.Count; k++)
                {
                    var step = recipe.Steps[k];
                    if (step.ValueKind != JsonValueKind.Object
                        || !step.TryGetProperty("op", out var opEl)
                        || opEl.ValueKind != JsonValueKind.String)
                        throw new OpException($"能力包 {pack.App} 的 recipe「{recipe.Task}」第 {k + 1} 步缺少 op");

                    var name = OpName(pack, opEl.GetString()!.Trim(), recipe.Task);
                    var fixedStep = new JsonObject();
                    foreach (var p in step.EnumerateObject())
                        fixedStep[p.Name] = JsonNode.Parse(p.Value.GetRawText());
                    fixedStep["op"] = name;
                    recipe.Steps[k] = JsonSerializer.SerializeToElement(fixedStep, Wire.Json);
                }
            }

            if (recipe.Args is { ValueKind: not JsonValueKind.Object } bad)
                throw new OpException($"能力包 {pack.App} 的 recipe「{recipe.Task}」的 args 必须是对象（现在 {bad.ValueKind}）");
        }

        pack.Gotchas = Clean(pack.Gotchas, $"{pack.App} 的 gotchas");
        pack.Limits = Clean(pack.Limits, $"{pack.App} 的 limits");
    }

    /// <summary>把 op 名去掉包前缀并确认它真的存在；返回规范化后的名字。</summary>
    private static string OpName(CapabilityPack pack, string name, string task)
    {
        var prefix = pack.App + ".";
        if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) name = name[prefix.Length..];
        if (!pack.Ops.ContainsKey(name))
            throw new OpException($"能力包 {pack.App} 的 recipe「{task}」引用了不存在的 op {name}（本包有：{string.Join(", ", pack.Ops.Keys)}）");
        return name;
    }

    private static List<string> Clean(List<string>? items, string what)
    {
        var result = new List<string>();
        if (items is null) return result;
        foreach (var item in items)
        {
            var text = (item ?? "").Trim();
            if (text.Length == 0) throw new OpException($"{what} 里有空条目");
            result.Add(text);
        }
        return result;
    }

    /// <summary>一行摘要，给 <c>hta apps</c> / <c>pack install</c> 的人看。</summary>
    public static string Summary(CapabilityPack pack)
    {
        if (pack.Recipes.Count == 0 && pack.Gotchas.Count == 0 && pack.Limits.Count == 0) return "";
        var parts = new List<string>();
        if (pack.Recipes.Count > 0) parts.Add($"{pack.Recipes.Count} 条配方");
        if (pack.Gotchas.Count > 0) parts.Add($"{pack.Gotchas.Count} 条注意");
        if (pack.Limits.Count > 0) parts.Add($"{pack.Limits.Count} 条边界");
        return string.Join("、", parts);
    }
}