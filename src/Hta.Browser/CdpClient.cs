using System.Net.WebSockets;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Hta.Core;

namespace Hta.Browser;

/// <summary>
/// 一个最小的 CDP 客户端：一条 WebSocket、一个自增 id、"发一条等一条"。
/// 不订阅事件——快照走 <c>Accessibility.getFullAXTree</c> 拉全量，导航靠轮询 readyState，
/// 所以收到的非本 id 消息（各种事件）直接丢掉。
/// </summary>
internal sealed class CdpClient : IAsyncDisposable
{
    private static readonly JsonSerializerOptions SendOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
    };

    private readonly ClientWebSocket _ws = new();
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly byte[] _buffer = new byte[64 * 1024];
    private int _nextId;

    public string Url { get; }
    public bool Alive => _ws.State == WebSocketState.Open;

    private CdpClient(string url) => Url = url;

    public static async Task<CdpClient> ConnectAsync(string url, TimeSpan timeout, CancellationToken ct)
    {
        var client = new CdpClient(url);
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        cts.CancelAfter(timeout);
        try
        {
            await client._ws.ConnectAsync(new Uri(url), cts.Token);
        }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested)
        {
            try { client._ws.Dispose(); } catch { }
            throw new OpException($"连不上浏览器的调试端口（{url}，等了 {timeout.TotalSeconds:N0} 秒）");
        }
        catch (WebSocketException ex)
        {
            try { client._ws.Dispose(); } catch { }
            throw new OpException($"连不上浏览器的调试端口（{url}）：{ex.Message}");
        }

        return client;
    }

    /// <summary>发一条命令并等它的回执；<paramref name="timeoutMs"/> 只约束这一次调用。</summary>
    public async Task<JsonElement> SendAsync(string method, object? parameters, int timeoutMs, CancellationToken ct)
    {
        if (!Alive) throw new OpException("浏览器的调试连接已经断了（浏览器被关掉或崩了）");

        var id = Interlocked.Increment(ref _nextId);
        var message = new JsonObject { ["id"] = id, ["method"] = method };
        if (parameters is not null)
            message["params"] = JsonSerializer.SerializeToNode(parameters, SendOptions);

        var payload = Encoding.UTF8.GetBytes(message.ToJsonString());
        using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        cts.CancelAfter(Math.Max(1000, timeoutMs));

        await _gate.WaitAsync(cts.Token);
        try
        {
            await _ws.SendAsync(payload, WebSocketMessageType.Text, endOfMessage: true, cts.Token);

            var text = new StringBuilder();
            while (true)
            {
                var received = await _ws.ReceiveAsync(_buffer, cts.Token);
                if (received.MessageType == WebSocketMessageType.Close)
                    throw new OpException("浏览器的调试连接被对端关闭（浏览器被关掉或崩了）");

                text.Append(Encoding.UTF8.GetString(_buffer, 0, received.Count));
                if (!received.EndOfMessage) continue;

                var frame = text.ToString();
                text.Clear();
                var match = ParseId(frame);
                if (match != id) continue; // 事件或别人的回执，丢掉

                using var doc = JsonDocument.Parse(frame);
                if (doc.RootElement.TryGetProperty("error", out var error))
                {
                    var message0 = error.TryGetProperty("message", out var m) ? m.GetString() : error.GetRawText();
                    throw new OpException($"CDP {method} 失败：{message0}");
                }

                return doc.RootElement.TryGetProperty("result", out var result)
                    ? result.Clone()
                    : JsonDocument.Parse("{}").RootElement.Clone();
            }
        }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested)
        {
            throw new OpException($"CDP {method} 等了 {timeoutMs} ms 没有回执");
        }
        catch (WebSocketException ex)
        {
            throw new OpException(
                $"和浏览器的调试连接断了（{method}）：{ex.Message}" + Integrity.Hint());
        }
        catch (IOException ex)
        {
            throw new OpException(
                $"和浏览器的调试连接断了（{method}）：{ex.Message}" + Integrity.Hint());
        }
        finally
        {
            _gate.Release();
        }
    }

    private static int ParseId(string frame)
    {
        try
        {
            using var doc = JsonDocument.Parse(frame);
            return doc.RootElement.TryGetProperty("id", out var id) && id.TryGetInt32(out var value) ? value : -1;
        }
        catch (JsonException)
        {
            return -1;
        }
    }

    public async ValueTask DisposeAsync()
    {
        try
        {
            if (_ws.State is WebSocketState.Open or WebSocketState.CloseReceived)
                await _ws.CloseAsync(WebSocketCloseStatus.NormalClosure, "done", CancellationToken.None);
        }
        catch
        {
            // 关不掉就算了，进程会被回收
        }

        _ws.Dispose();
        _gate.Dispose();
    }
}