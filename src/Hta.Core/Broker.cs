using System.Diagnostics;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// wire 协议的服务端：一条 JSON 进、一条 JSON 出。
/// 命名管道和 HTTP 只是两种"把这一行进出一趟"的传输，语义完全一样。
/// </summary>
public sealed class WireRouter
{
    private readonly string _token;
    private readonly AdapterRegistry _registry;
    private readonly OpEngine _engine;
    private readonly StaDispatcher _com;
    private readonly Func<object> _apps;
    private readonly Func<string?, object> _help;
    private readonly Action<string>? _log;
    private readonly string? _maxConsent;
    private List<ClientProfile>? _clients;
    private readonly List<string>? _serveApps;

    /// <summary>收到 shutdown、或宿主要求退出时置位。</summary>
    public ManualResetEventSlim Stopped { get; } = new(false);

    public WireRouter(string token, AdapterRegistry registry, OpEngine engine, StaDispatcher com,
        Func<object> apps, Func<string?, object> help, string? maxConsent = null, Action<string>? log = null,
        List<ClientProfile>? clients = null, IEnumerable<string>? serveApps = null)
    {
        _token = token;
        _registry = registry;
        _engine = engine;
        _com = com;
        _apps = apps;
        _help = help;
        _maxConsent = string.IsNullOrWhiteSpace(maxConsent) ? null : maxConsent.Trim().ToLowerInvariant();
        _log = log;
        _clients = clients is { Count: > 0 } ? clients : null;
        _serveApps = serveApps?.ToList();
    }

    /// <summary>处理一条请求，返回要写回去的那一行（空字符串表示不必回复）。</summary>
    public string Handle(string line, string? headerToken = null)
    {
        WireRequest? request;
        try
        {
            request = JsonSerializer.Deserialize<WireRequest>(line, Wire.Json);
        }
        catch (JsonException ex)
        {
            return Wire.Serialize(new OpResponse { Ok = false, Error = $"请求不是合法 JSON：{ex.Message}" });
        }

        if (request is null) return "";

        var token = request.Token ?? headerToken;

        // 有 clients.json 时，token 就是身份：它能碰哪些 app、能到哪一级授权，都由这个 profile 决定。
        // 没有时退回单 token 全权模式（本地 CLI 的老用法）。
        ClientProfile? identity = null;
        var clients = CurrentClients();
        if (clients is not null)
        {
            identity = clients.FirstOrDefault(c =>
                !string.IsNullOrEmpty(c.Token) && string.Equals(c.Token, token, StringComparison.Ordinal));

            if (identity is null)
            {
                _log?.Invoke($"未登记的客户端 token（命令 {request.Command}）");
                return Wire.Serialize(new OpResponse
                {
                    Ok = false,
                    Error = "token 未登记。运行 hta client add <名字> 生成一个，或用 hta client list 查看",
                });
            }
        }
        else if (!string.Equals(token, _token, StringComparison.Ordinal))
        {
            _log?.Invoke($"token 不匹配（命令 {request.Command}）");
            return Wire.Serialize(new OpResponse
            {
                Ok = false,
                Error = $"token 不匹配，请读取 {HtaPaths.TokenFile}",
            });
        }

        switch (request.Command)
        {
            case "ping":
                return Wire.Serialize(new { ok = true, pong = true, pid = Environment.ProcessId });

            case "shutdown":
                _log?.Invoke("收到 shutdown");
                Stopped.Set();
                return Wire.Serialize(new { ok = true });

            case "apps":
                return Wire.Serialize(_apps());

            case "help":
                return Wire.Serialize(_help(request.Topic));

            default:
                return Run(request, identity);
        }
    }

    /// <summary>
    /// 磁盘上有 clients.json 就以磁盘为准：`hta client add / rm / rotate` 立刻生效，不必重启 serve。
    /// 没有这个文件时用构造时传进来的列表（测试用）或退回单 token 模式。
    /// </summary>
    private List<ClientProfile>? CurrentClients()
    {
        if (!File.Exists(Clients.File)) return _clients;
        var fresh = Clients.Load();
        if (fresh.Count == 0) return _clients;   // 坏了或刚被清空：别因为读不到就放宽成单 token
        _clients = fresh;
        return _clients;
    }
    private string Run(WireRequest request, ClientProfile? identity)
    {
        var opts = request.Opts ?? new RequestOptions();

        // 身份带的应用白名单优先；没有 clients.json 时退回 serve --apps。
        var allowed = identity?.Apps is { Count: > 0 } ? identity.Apps : _serveApps;
        if (allowed is { Count: > 0 })
        {
            // 覆盖而不是合并：客户端在请求里自填 AllowedApps 只会被这里盖掉，不能自己放宽。
            opts.AllowedApps = allowed.ToList();
        }

        // 授权上限两层：客户端身份自己的 Allow，再是服务端的 --allow。取更严的那一层。
        if (identity?.Allow is not null)
            opts.Consent = CapConsent(opts.Consent, identity.Allow, $"客户端 {identity.Name} 的上限");

        if (_maxConsent is not null)
            opts.Consent = CapConsent(opts.Consent, _maxConsent, "服务端上限");

        var opRequest = new OpRequest
        {
            Ops = request.Ops ?? new List<OpCall>(),
            Opts = opts,
        };

        var watch = Stopwatch.StartNew();
        // 已知边界：export_pdf 是唯一会真正 await 的 op（走进程，不碰 COM）。它 await 之后的
        // 续体可能落到线程池，所以「export_pdf 后面还跟 COM op」这种同批组合会踩线程亲和；
        // 单独跑 export_pdf、或把它放最后都是安全的。其他 op 全同步，不会离开这条 STA 线程。
        var response = _com.Run(() => _engine.RunAsync(opRequest, CancellationToken.None).GetAwaiter().GetResult());
        watch.Stop();

        _log?.Invoke($"执行 {opRequest.Ops.Count} 个 op，失败 {response.Cost?.Failed ?? 0}，{watch.ElapsedMilliseconds}ms");
        foreach (var result in response.Results)
            _log?.Invoke($"    {result.Op} {result.Status} {result.Ms}ms");

        return Wire.Serialize(response);
    }

    private string CapConsent(string requested, string cap, string reason)
    {
        var capped = LowerConsent(requested, cap);
        if (capped != requested)
        {
            _log?.Invoke($"把请求的 consent={requested} 降到 {capped}（{reason}）");
        }

        return capped;
    }

    private static string LowerConsent(string requested, string cap)
    {
        // 用 Tiers.Parse 而不是自己 switch：它认识 write / m / d 这些别名，
        // 自己写 switch 会把 "write" 当成未知级别悄悄放行。
        var requestedTier = Tiers.Parse(requested);
        var capTier = Tiers.Parse(cap);
        return requestedTier <= capTier ? Tiers.Name(requestedTier) : Tiers.Name(capTier);
    }
}

/// <summary>
/// 回环 HTTP 通道：给"跑在沙箱里、只能发本机 HTTP 请求"的 AI harness 用。
/// </summary>
/// <remarks>
/// 故意不用 HttpListener：非管理员进程绑 http://127.0.0.1:N/ 需要 URL ACL 预留，
/// 而这东西要能在别人的机器上开箱即用。TcpListener 只绑回环地址，没有这个门槛。
/// 协议只做够用的一点：HTTP/1.1、Connection: close、一个请求一个连接。
/// 仍然校验 Host 头（防 DNS rebinding）并要求 wire token；所有请求串行交给同一个
/// <see cref="WireRouter"/>，因此 COM 亲和性和管道模式完全一致。
/// </remarks>
public sealed class HttpBroker : IDisposable
{
    private readonly WireRouter _router;
    private readonly Action<string>? _log;
    private readonly TcpListener _listener;
    private CancellationTokenSource? _cts;

    public int Port { get; }

    public string Url => $"http://127.0.0.1:{Port}/";

    public HttpBroker(WireRouter router, int port = 0, Action<string>? log = null)
    {
        _router = router;
        _log = log;
        _listener = new TcpListener(IPAddress.Loopback, port);
        _listener.Start();
        Port = ((IPEndPoint)_listener.LocalEndpoint).Port;
    }

    public void Start()
    {
        _cts = new CancellationTokenSource();
        _ = Task.Run(() => LoopAsync(_cts.Token));
        _log?.Invoke($"HTTP 通道已监听 {Url}（/rpc 发请求，/health 探活）");
    }

    public void Dispose()
    {
        try { _cts?.Cancel(); } catch { }
        try { _listener.Stop(); } catch { }
    }

    private async Task LoopAsync(CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            TcpClient client;
            try
            {
                client = await _listener.AcceptTcpClientAsync(ct).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (Exception ex)
            {
                if (ct.IsCancellationRequested) return;
                _log?.Invoke("HTTP 接受连接失败：" + ex.Message);
                continue;
            }

            _ = Task.Run(() => ServeAsync(client), CancellationToken.None);
        }
    }

    // 一条连接上最多连着处理多少个请求就主动换一条（防某个客户端把我们当长连接占着不放）。
    private const int MaxRequestsPerConnection = 200;

    private async Task ServeAsync(TcpClient client)
    {
        using (client)
        {
            try
            {
                client.NoDelay = true;
                using var stream = client.GetStream();

                var served = 0;
                while (true)
                {
                    // 第一条请求给 10 秒读完头；之后是在一条保活连接上等下一单，给 30 秒空闲窗口。
                    var head = await ReadHeadAsync(stream, served == 0 ? HeadTimeoutMs : KeepAliveIdleMs)
                        .ConfigureAwait(false);
                    if (head is null) return;   // 对端关了、发了半截、或者空闲超时

                    if (!HostAllowed(head.Host))
                    {
                        await WriteAsync(stream, 403, Wire.Serialize(new { ok = false, error = "bad_host" }), false)
                            .ConfigureAwait(false);
                        return;
                    }

                    if (head.Method == "GET" && head.Path == "/health")
                    {
                        await WriteAsync(stream, 200,
                                Wire.Serialize(new { ok = true, service = "hta", pid = Environment.ProcessId }),
                                head.KeepAlive)
                            .ConfigureAwait(false);
                        if (!head.KeepAlive) return;
                        served++;
                        continue;
                    }

                    if (head.Method != "POST" || head.Path != "/rpc")
                    {
                        await WriteAsync(stream, 404, Wire.Serialize(new { ok = false, error = "not_found" }), false)
                            .ConfigureAwait(false);
                        return;
                    }

                    var body = await ReadBodyAsync(stream, head.ContentLength).ConfigureAwait(false);
                    if (string.IsNullOrWhiteSpace(body))
                    {
                        await WriteAsync(stream, 400, Wire.Serialize(new { ok = false, error = "empty_body" }), false)
                            .ConfigureAwait(false);
                        return;
                    }

                    var reply = _router.Handle(body, head.Token);
                    await WriteAsync(stream, 200, reply, head.KeepAlive).ConfigureAwait(false);

                    served++;
                    if (!head.KeepAlive || served >= MaxRequestsPerConnection) return;
                }
            }
            catch (Exception ex)
            {
                _log?.Invoke("HTTP 请求处理失败：" + ex.Message);
            }
        }
    }

    private bool HostAllowed(string? host)
    {
        if (string.IsNullOrEmpty(host)) return false;
        return host.Equals($"127.0.0.1:{Port}", StringComparison.OrdinalIgnoreCase)
               || host.Equals($"localhost:{Port}", StringComparison.OrdinalIgnoreCase);
    }

    private const int HeadTimeoutMs = 10_000;
    private const int KeepAliveIdleMs = 30_000;
    private const int BodyTimeoutMs = 120_000;

    private static async Task<HttpHead?> ReadHeadAsync(Stream stream, int timeoutMs)
    {
        var head = new StringBuilder();
        var one = new byte[1];
        var afterNewline = 0;

        // 逐字节读到空行：header 只有几百字节，别为它写缓冲区状态机。
        // 带超时是为了别让「连上就不说话」的客户端长期占着一个处理任务。
        using var cts = new CancellationTokenSource(timeoutMs);
        try
        {
            while (head.Length < 16 * 1024)
            {
                var read = await stream.ReadAsync(one.AsMemory(0, 1), cts.Token).ConfigureAwait(false);
                if (read == 0) return null;

                var ch = (char)one[0];
                head.Append(ch);

                if (ch == '\n')
                {
                    afterNewline++;
                    if (afterNewline == 2) break;
                }
                else if (ch != '\r')
                {
                    afterNewline = 0;
                }
            }
        }
        catch (OperationCanceledException)
        {
            return null;   // 半个请求头晾着不动：当它走了
        }

        return HttpFraming.Parse(head.ToString());
    }

    private static async Task<string> ReadBodyAsync(Stream stream, int length)
    {
        if (length <= 0) return "";
        if (length > 64 * 1024 * 1024) throw new InvalidOperationException("请求体太大");

        var buffer = new byte[length];
        var offset = 0;
        using var cts = new CancellationTokenSource(BodyTimeoutMs);
        while (offset < length)
        {
            var read = await stream.ReadAsync(buffer.AsMemory(offset, length - offset), cts.Token).ConfigureAwait(false);
            if (read == 0) break;
            offset += read;
        }

        return Encoding.UTF8.GetString(buffer, 0, offset);
    }

    private static async Task WriteAsync(Stream stream, int status, string json, bool keepAlive)
    {
        var bytes = Encoding.UTF8.GetBytes(json);
        var head = HttpFraming.ResponseHead(status, bytes.Length, keepAlive);

        await stream.WriteAsync(Encoding.ASCII.GetBytes(head)).ConfigureAwait(false);
        await stream.WriteAsync(bytes).ConfigureAwait(false);
        await stream.FlushAsync().ConfigureAwait(false);
    }
}

/// <summary>一条已经解析好的 HTTP 请求头。</summary>
public sealed record HttpHead(string Method, string Path, string? Host, string? Token, int ContentLength, bool KeepAlive);

/// <summary>
/// HTTP 头的解析与拼装。抽成纯函数是为了单测能直接喂字符串，
/// 不用为了试一行 header 去起监听、连端口。
/// </summary>
public static class HttpFraming
{
    /// <summary>解析请求头；认不出的形状返回 null（调用方直接断开）。</summary>
    public static HttpHead? Parse(string head)
    {
        var lines = head.Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        if (lines.Length == 0) return null;

        var requestLine = lines[0].Split(' ');
        if (requestLine.Length < 2) return null;

        var version = requestLine.Length >= 3 ? requestLine[2] : "HTTP/1.0";
        string? host = null, token = null, connection = null;
        var length = 0;

        foreach (var line in lines.Skip(1))
        {
            var colon = line.IndexOf(':');
            if (colon <= 0) continue;

            var name = line[..colon].Trim();
            var value = line[(colon + 1)..].Trim();

            if (name.Equals("Host", StringComparison.OrdinalIgnoreCase)) host = value;
            else if (name.Equals("X-HTA-Token", StringComparison.OrdinalIgnoreCase)) token = value;
            else if (name.Equals("Content-Length", StringComparison.OrdinalIgnoreCase)) int.TryParse(value, out length);
            else if (name.Equals("Connection", StringComparison.OrdinalIgnoreCase)) connection = value;
        }

        // HTTP/1.1 默认保活，HTTP/1.0 默认关；Connection 头可以把这两个默认改掉。
        var keepAlive = version.Equals("HTTP/1.1", StringComparison.OrdinalIgnoreCase);
        if (!string.IsNullOrEmpty(connection))
        {
            if (connection.Contains("close", StringComparison.OrdinalIgnoreCase)) keepAlive = false;
            else if (connection.Contains("keep-alive", StringComparison.OrdinalIgnoreCase)) keepAlive = true;
        }

        return new HttpHead(requestLine[0].ToUpperInvariant(), requestLine[1], host, token, length, keepAlive);
    }

    /// <summary>拼响应头。keepAlive=false 时回 Connection: close，让客户端别再往这条连接上发。</summary>
    public static string ResponseHead(int status, int contentLength, bool keepAlive)
    {
        var phrase = status switch
        {
            200 => "OK",
            400 => "Bad Request",
            403 => "Forbidden",
            404 => "Not Found",
            _ => "OK",
        };

        return $"HTTP/1.1 {status} {phrase}\r\n" +
               "Content-Type: application/json; charset=utf-8\r\n" +
               $"Content-Length: {contentLength}\r\n" +
               (keepAlive ? "Connection: keep-alive\r\n" : "Connection: close\r\n") +
               "\r\n";
    }
}
