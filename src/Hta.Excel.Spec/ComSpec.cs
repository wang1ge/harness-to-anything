using System.Globalization;
using System.Text;
using System.Text.Json;
using Hta.Core;

namespace Hta.Excel;

/// <summary>excel.com 的一步：取属性（可带参数，如 Range("A1")）。</summary>
public sealed class ComStep
{
    public ComStep(string get, object?[] args)
    {
        Get = get;
        Args = args;
    }

    public string Get { get; }
    public object?[] Args { get; }
}

/// <summary>excel.com 的收尾调用：对走到对象调一个方法。</summary>
public sealed class ComCall
{
    public ComCall(string name, object?[] args)
    {
        Name = name;
        Args = args;
    }

    public string Name { get; }
    public object?[] Args { get; }
}

/// <summary>excel.com 的收尾赋值：对走到对象设一个属性。</summary>
public sealed class ComSet
{
    public ComSet(string name, object? value)
    {
        Name = name;
        Value = value;
    }

    public string Name { get; }
    public object? Value { get; }
}

/// <summary>
/// 受控通用出口 <c>excel.com</c> 的参数规格：<c>steps</c>（从 Application 逐级走）+
/// 收尾的 <c>call</c> 或 <c>set</c>。
///
/// 纯函数：解析、校验、拒绝会执行代码或退出 Excel 的成员，不依赖 COM，便于单测。
/// </summary>
public sealed class ComSpec
{
    /// <summary>这些成员会执行 VBA / XLM 宏、拉外部进程或直接退出 Excel，一律拒绝。</summary>
    private static readonly string[] Blocked =
    {
        "run", "evaluate", "executeexcel4macro", "shell", "sendkeys", "quit",
        "ontime", "onkey", "registerxll",
    };

    private const int MaxSteps = 12;

    private ComSpec(IReadOnlyList<ComStep> steps, ComCall? call, ComSet? set)
    {
        Steps = steps;
        Call = call;
        Set = set;
    }

    public IReadOnlyList<ComStep> Steps { get; }
    public ComCall? Call { get; }
    public ComSet? Set { get; }

    public static bool IsBlocked(string member) =>
        Blocked.Contains(member.Trim(), StringComparer.OrdinalIgnoreCase);

    /// <summary>校验一个成员名；会执行代码或退出 Excel 的成员直接抛。</summary>
    public static string Member(string? name)
    {
        var m = (name ?? "").Trim();
        if (m.Length == 0) throw new OpException("成员名不能为空");
        if (m.Contains('.'))
            throw new OpException($"成员名里不要写点号：{m}（逐级写成多个 step）");
        if (IsBlocked(m))
            throw new OpException($"成员 {m} 会执行代码或退出 Excel，excel.com 不允许（需要就走专用 op）");
        return m;
    }

    public static ComSpec Parse(Args args)
    {
        var steps = new List<ComStep>();
        var raw = args.Raw("steps");

        switch (raw.ValueKind)
        {
            case JsonValueKind.String:
                steps.Add(new ComStep(Member(raw.GetString()), Array.Empty<object?>()));
                break;
            case JsonValueKind.Array:
                foreach (var item in raw.EnumerateArray()) steps.Add(ParseStep(item));
                break;
            case JsonValueKind.Undefined:
            case JsonValueKind.Null:
                break;
            default:
                throw new OpException("steps 必须是数组，或直接给一个成员名字符串");
        }

        if (steps.Count > MaxSteps)
            throw new OpException($"steps 最多 {MaxSteps} 级（给了 {steps.Count} 级）");

        var call = ParseCall(args.Raw("call"));
        var set = ParseSet(args.Raw("set"));

        if (call is not null && set is not null)
            throw new OpException("call 与 set 只能给一个");

        if (steps.Count == 0 && call is null && set is null)
            throw new OpException("要给 steps、call 或 set 至少一个");

        return new ComSpec(steps, call, set);
    }

    private static ComStep ParseStep(JsonElement item)
    {
        if (item.ValueKind == JsonValueKind.String)
            return new ComStep(Member(item.GetString()), Array.Empty<object?>());

        if (item.ValueKind != JsonValueKind.Object)
            throw new OpException("steps 的每一项要么是成员名字符串，要么是 {\"get\":\"Range\",\"args\":[\"A1\"]}");

        var name = Member(GetString(item, "get"));
        return new ComStep(name, Arguments(item, "args"));
    }

    private static ComCall? ParseCall(JsonElement raw)
    {
        if (raw.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null) return null;
        if (raw.ValueKind != JsonValueKind.Object)
            throw new OpException("call 必须是 {\"name\":\"SetSourceData\",\"args\":[...]}");

        return new ComCall(Member(GetString(raw, "name")), Arguments(raw, "args"));
    }

    private static ComSet? ParseSet(JsonElement raw)
    {
        if (raw.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null) return null;
        if (raw.ValueKind != JsonValueKind.Object)
            throw new OpException("set 必须是 {\"name\":\"Value2\",\"value\":...}");

        var name = Member(GetString(raw, "name"));
        if (!raw.TryGetProperty("value", out var value))
            throw new OpException($"set.{name} 缺少 value");

        return new ComSet(name, Value(value));
    }

    private static string GetString(JsonElement obj, string name)
    {
        if (!obj.TryGetProperty(name, out var v) || v.ValueKind != JsonValueKind.String)
            throw new OpException($"缺少 {name}（字符串）");
        return v.GetString()!;
    }

    private static object?[] Arguments(JsonElement obj, string name)
    {
        if (!obj.TryGetProperty(name, out var arr) || arr.ValueKind != JsonValueKind.Array)
            return Array.Empty<object?>();

        return arr.EnumerateArray().Select(Value).ToArray();
    }

    /// <summary>JSON 值 → 晚期绑定能吃的 CLR 值：标量、嵌套数组（二维区域）。</summary>
    public static object? Value(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.String => e.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        JsonValueKind.Number => e.TryGetInt32(out var i) ? (object)i : e.GetDouble(),
        JsonValueKind.Array => e.EnumerateArray().Select(Value).ToArray(),
        _ => throw new OpException($"参数不支持 {e.ValueKind}（只能是标量或数组）"),
    };

    /// <summary>人读形式：<c>ActiveSheet.Range("A1").Value2</c>。</summary>
    public string Describe()
    {
        var sb = new StringBuilder("Application");
        foreach (var step in Steps) sb.Append('.').Append(Render(step.Get, step.Args));

        if (Call is not null) sb.Append('.').Append(Render(Call.Name, Call.Args));
        if (Set is not null) sb.Append('.').Append(Set.Name).Append(" = ").Append(Show(Set.Value));
        return sb.ToString();
    }

    private static string Render(string name, object?[] args)
    {
        var head = name.Length == 0 ? "" : name;
        if (args.Length == 0) return head;
        return head + "(" + string.Join(", ", args.Select(Show)) + ")";
    }

    private static string Show(object? v) => v switch
    {
        null => "null",
        string s => "\"" + s + "\"",
        bool b => b ? "true" : "false",
        Array a => "[" + string.Join(",", a.Cast<object?>().Select(Show)) + "]",
        _ => Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture) ?? "",
    };
}