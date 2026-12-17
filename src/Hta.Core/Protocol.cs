using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace Hta.Core;

/// <summary>统一 JSON 序列化配置。中文不转 \uXXXX，直接决定 token 成本。</summary>
public static class Wire
{
    public static readonly JsonSerializerOptions Json = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        WriteIndented = false,
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    public static string Serialize<T>(T value) => JsonSerializer.Serialize(value, Json);

    public static string Line<T>(T value) => Serialize(value) + "\n";
}

/// <summary>客户端 -> 守护进程的请求信封。</summary>
public sealed class WireRequest
{
    /// <summary>run | apps | help | ping | shutdown</summary>
    public string Command { get; set; } = "run";
    public string? Token { get; set; }
    public List<OpCall>? Ops { get; set; }
    public RequestOptions? Opts { get; set; }
    public string? Topic { get; set; }
}

/// <summary>一次批量执行的入参。</summary>
public sealed class OpRequest
{
    public List<OpCall> Ops { get; set; } = new();
    public RequestOptions Opts { get; set; } = new();
}

public sealed class OpCall
{
    public string Op { get; set; } = "";
    public JsonElement? Args { get; set; }
    public JsonElement? Expect { get; set; }

    /// <summary>
    /// 写操作的幂等键（可选）。同 key + 同参数重放时直接返回第一次的结果，不再执行；
    /// 同 key 换参数会报错。只对 mutate / destructive 生效，read 忽略。
    /// </summary>
    public string? IdempotencyKey { get; set; }
}

public sealed class RequestOptions
{
    /// <summary>read | mutate | destructive。由 CLI 依据用户授权推导，模型无权自行提升。</summary>
    public string Consent { get; set; } = "read";
    public bool DryRun { get; set; }
    public bool ContinueOnError { get; set; } = true;

    /// <summary>
    /// <c>--keep-open</c>：这批跑完不要把本次拉起的宿主应用关掉，让下一次 attach 直接复用。
    /// 只对进程内执行（<c>hta run</c> / <c>hta call</c>）与 <c>hta mcp serve</c> 收尾有意义；
    /// 常驻的 <c>hta serve</c> 本来就复用，忽略这项。
    /// </summary>
    public bool KeepOpen { get; set; }

    /// <summary>
    /// 本次请求允许碰哪些应用（由 broker 依客户端身份填写，模型改不了——服务端在 Run 之前覆盖）。
    /// null / 空 = 不限制。
    /// </summary>
    public List<string>? AllowedApps { get; set; }

    /// <summary>
    /// <c>--no-spill</c>：结果再大也原样放在响应里，不落盘。
    /// 默认超过 <see cref="Spill.LimitBytes"/> 就落盘并返回句柄（大截图/大表格走这条）。
    /// </summary>
    public bool DisableSpill { get; set; }

    /// <summary>引擎内部用：当前处于第几层 exec.script（防无限嵌套），调用方不用填。</summary>
    public int ScriptDepth { get; set; }
}

public sealed class OpResponse
{
    public bool Ok { get; set; }
    public List<OpResult> Results { get; set; } = new();
    public string? Diff { get; set; }
    public CostInfo Cost { get; set; } = new();
    public string? Error { get; set; }
    public string? Hint { get; set; }
}

public sealed class OpResult
{
    public int I { get; set; }
    /// <summary>ok | error | skipped | dry</summary>
    public string Status { get; set; } = "ok";
    public string? Op { get; set; }
    public object? Data { get; set; }
    public string? Expect { get; set; }
    public string? Error { get; set; }
    public long Ms { get; set; }

    /// <summary>true = 这次没有真的执行，返回的是同一个幂等键第一次的结果。</summary>
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    public bool Replayed { get; set; }

    /// <summary>true = 宿主/COM 断了以后重建并重放了一次才成功；写操作值得复查是否已落地两次。</summary>
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingDefault)]
    public bool Recovered { get; set; }
}

public sealed class CostInfo
{
    public long Ms { get; set; }
    public int Ops { get; set; }
    public int Failed { get; set; }
    /// <summary>本次实际使用的最高层：L0 / L1 / L2。</summary>
    public string Layer { get; set; } = "L0";
    public int EstTokens { get; set; }
}

/// <summary>op 参数的只读访问器。</summary>
public readonly struct Args
{
    private static readonly JsonElement EmptyElement =
        JsonDocument.Parse("{}").RootElement.Clone();

    private readonly JsonElement _e;

    public Args(JsonElement e) => _e = e.ValueKind == JsonValueKind.Object ? e : EmptyElement;

    public static Args Empty => new(EmptyElement);

    public static Args From(JsonElement? e) => e is null ? Empty : new Args(e.Value);

    /// <summary>原样拿回参数对象，用于跨进程转发（应用包宿主）。</summary>
    public JsonElement Root => _e;

    public bool Has(string name) =>
        _e.ValueKind == JsonValueKind.Object && _e.TryGetProperty(name, out _);

    public JsonElement Raw(string name) =>
        _e.TryGetProperty(name, out var v) ? v : default;

    public string? Str(string name, string? fallback = null)
    {
        var v = Raw(name);
        return v.ValueKind switch
        {
            JsonValueKind.String => v.GetString(),
            JsonValueKind.Number => v.GetRawText(),
            JsonValueKind.True => "true",
            JsonValueKind.False => "false",
            JsonValueKind.Null or JsonValueKind.Undefined => fallback,
            _ => fallback,
        };
    }

    public string StrReq(string name) =>
        Str(name) ?? throw new OpException($"缺少参数 {name}");

    public int Int(string name, int fallback = 0)
    {
        var v = Raw(name);
        if (v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out var i)) return i;
        if (v.ValueKind == JsonValueKind.String && int.TryParse(v.GetString(), out var s)) return s;
        return fallback;
    }

    public bool Bool(string name, bool fallback = false)
    {
        var v = Raw(name);
        return v.ValueKind switch
        {
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.String => bool.TryParse(v.GetString(), out var b) && b,
            _ => fallback,
        };
    }

    /// <summary>二维数组参数（行优先）。单值会被视为 1x1。</summary>
    public object?[][]? Matrix(string name)
    {
        var v = Raw(name);
        if (v.ValueKind == JsonValueKind.Undefined || v.ValueKind == JsonValueKind.Null) return null;
        if (v.ValueKind != JsonValueKind.Array) return new[] { new object?[] { Scalar(v) } };

        var outer = v.EnumerateArray().ToList();
        if (outer.Count == 0) return Array.Empty<object?[]>();

        // 一维数组视为单行，避免模型写错维度时静默失败
        if (outer[0].ValueKind != JsonValueKind.Array)
            return new[] { outer.Select(Scalar).ToArray() };

        return outer.Select(row => row.EnumerateArray().Select(Scalar).ToArray()).ToArray();
    }

    /// <summary>把任意 JSON 标量转成 CLR 值，供 expect 比较。</summary>
    public static object? ScalarOf(JsonElement e) => Scalar(e);

    private static object? Scalar(JsonElement e) => e.ValueKind switch
    {
        JsonValueKind.String => e.GetString(),
        JsonValueKind.Number => e.TryGetDouble(out var d) ? d : e.GetRawText(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null or JsonValueKind.Undefined => null,
        _ => e.GetRawText(),
    };
}

/// <summary>可预期的 op 失败，消息会原样返回给调用方。</summary>
public class OpException : Exception
{
    public OpException(string message) : base(message) { }
    public OpException(string message, Exception? inner) : base(message, inner) { }
}