using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace Hta.Core;

/// <summary>
/// 一次工具调用的结果：给模型看的文本（通常是 JSON）+ 是否失败。
/// 失败不抛给协议层——MCP 里工具报错要以 <c>isError</c> 回给模型，
/// 让它可以改参数重试，而不是让整个连接断掉。
/// </summary>
public sealed record McpToolResult(bool IsError, string Text)
{
    public static McpToolResult Json(object payload) => new(false, Wire.Serialize(payload));
    public static McpToolResult Plain(string text) => new(false, text);
    public static McpToolResult Fail(string message) => new(true, message);
}

/// <summary>一条 MCP 工具：名字、说明、入参 schema、实现。</summary>
public sealed record McpTool(string Name, string Description, JsonObject InputSchema, Func<JsonElement, McpToolResult> Invoke);

/// <summary>
/// 极简 MCP 服务端：按行读 JSON-RPC 2.0 消息，实现 <c>initialize</c> / <c>tools/list</c> / <c>tools/call</c> / <c>ping</c>。
///
/// 为什么只做 tool：AI 指挥桌面软件需要的是两件事——「这里有哪些 op、参数怎么填」和
/// 「把这几步跑起来」。把 apps/help/discover 做成三个只读工具，run 做成一个执行工具，
/// 模型看 5 条工具定义就能干活，比把 71 个 op 平铺成 71 条工具省一个数量级的 context。
///
/// 协议细节按 MCP 2025-06-18：iostream 上每条消息是一行 JSON；通知（没有 id）不回包。
/// </summary>
public sealed class McpServer
{
    public const string ProtocolVersion = "2025-06-18";

    private static readonly JsonSerializerOptions Line = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
    };

    private readonly List<McpTool> _tools;
    private readonly string _name;
    private readonly string _version;
    private readonly string _instructions;

    public McpServer(IEnumerable<McpTool> tools, string name = "hta", string version = "0.1.0", string instructions = "")
    {
        _tools = tools.ToList();
        _name = name;
        _version = version;
        _instructions = instructions;
    }

    public IReadOnlyList<McpTool> Tools => _tools;

    /// <summary>处理一行消息，返回要写回去的那一行；通知或空行返回 null。</summary>
    public string? HandleLine(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return null;

        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(line);
        }
        catch (JsonException ex)
        {
            return Error(null, -32700, "JSON 解析失败：" + ex.Message);
        }

        using (document)
        {
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
                return Error(null, -32600, "请求必须是 JSON 对象（一次一条消息，批量请求不支持）");

            var id = root.TryGetProperty("id", out var idElement) && idElement.ValueKind != JsonValueKind.Null
                ? idElement.Clone()
                : (JsonElement?)null;

            if (!root.TryGetProperty("method", out var methodElement) || methodElement.ValueKind != JsonValueKind.String)
            {
                // 没有 method 的多半是对端发来的响应（我们不主动请求，忽略）。
                return id is null ? Error(null, -32600, "缺少 method") : null;
            }

            var method = methodElement.GetString()!;
            var parameters = root.TryGetProperty("params", out var p) && p.ValueKind == JsonValueKind.Object
                ? p.Clone()
                : (JsonElement?)null;

            // 通知一律不回包，包括客户端发完 initialize 后的 notifications/initialized。
            if (id is null) return null;

            try
            {
                return method switch
                {
                    "initialize" => Result(id, Initialize()),
                    "ping" => Result(id, new JsonObject()),
                    "tools/list" => Result(id, ToolsList()),
                    "tools/call" => Result(id, CallTool(parameters)),
                    _ => Error(id, -32601, $"没有这个方法：{method}（支持 initialize / tools/list / tools/call / ping）"),
                };
            }
            catch (OpException ex)
            {
                return Error(id, -32602, ex.Message);
            }
            catch (Exception ex)
            {
                return Error(id, -32603, OpEngine.Describe(ex));
            }
        }
    }

    private JsonObject Initialize() => new()
    {
        ["protocolVersion"] = ProtocolVersion,
        ["capabilities"] = new JsonObject
        {
            // 工具列表是固定的，不会中途变。
            ["tools"] = new JsonObject { ["listChanged"] = false },
        },
        ["serverInfo"] = new JsonObject { ["name"] = _name, ["version"] = _version },
        ["instructions"] = _instructions,
    };

    private JsonObject ToolsList()
    {
        var tools = new JsonArray();
        foreach (var tool in _tools)
        {
            tools.Add(new JsonObject
            {
                ["name"] = tool.Name,
                ["description"] = tool.Description,
                ["inputSchema"] = tool.InputSchema.DeepClone(),
            });
        }

        return new JsonObject { ["tools"] = tools };
    }

    private JsonObject CallTool(JsonElement? parameters)
    {
        if (parameters is null || !parameters.Value.TryGetProperty("name", out var nameElement))
            throw new OpException("tools/call 需要 name（要调用的工具名）");

        var name = nameElement.GetString() ?? "";
        var tool = _tools.FirstOrDefault(t => t.Name == name)
                   ?? throw new OpException($"未知工具 {name}。可用：{string.Join("、", _tools.Select(t => t.Name))}");

        JsonElement arguments;
        if (parameters.Value.TryGetProperty("arguments", out var argumentsElement) && argumentsElement.ValueKind == JsonValueKind.Object)
        {
            arguments = argumentsElement.Clone();
        }
        else
        {
            using var empty = JsonDocument.Parse("{}");
            arguments = empty.RootElement.Clone();
        }

        // 工具自身的失败要以 isError 回给模型（它可以改参数重试），不能升级成协议错误让连接断掉。
        McpToolResult result;
        try
        {
            result = tool.Invoke(arguments);
        }
        catch (OpException ex)
        {
            result = McpToolResult.Fail(ex.Message);
        }
        catch (Exception ex)
        {
            result = McpToolResult.Fail(OpEngine.Describe(ex));
        }

        return new JsonObject
        {
            ["content"] = new JsonArray(new JsonObject { ["type"] = "text", ["text"] = result.Text }),
            ["isError"] = result.IsError,
        };
    }

    /// <summary>成功响应，直接序列化成一行。</summary>
    private static string Result(JsonElement? id, JsonObject result) => Serialize(new JsonObject
    {
        ["jsonrpc"] = "2.0",
        ["id"] = id is null ? null : JsonNode.Parse(id.Value.GetRawText()),
        ["result"] = result,
    });

    /// <summary>错误响应（协议层错误，工具自身的失败走 isError 而不是这里）。</summary>
    private static string Error(JsonElement? id, int code, string message) => Serialize(new JsonObject
    {
        ["jsonrpc"] = "2.0",
        ["id"] = id is null ? null : JsonNode.Parse(id.Value.GetRawText()),
        ["error"] = new JsonObject { ["code"] = code, ["message"] = message },
    });

    /// <summary>把响应节点序列化成单行 JSON（不转义中文，stdio 上直接写）。</summary>
    public static string Serialize(JsonNode node) => node.ToJsonString(Line);
}
