using System.Diagnostics;
using System.Net.WebSockets;
using System.Text.Json;
using System.Text.Json.Nodes;
using Hta.Core;

namespace Hta.Browser;

/// <summary>
/// 一次浏览器会话：启动进程（或附着到用户已经开着的浏览器）、读到调试端口、连上某个页面
/// target，然后提供 navigate / snapshot / click / fill / select / text / eval / 上传下载 / 多标签
/// 这一组动作。ref 只在一次快照内有效——页面一变（或切了标签）就该重新拍。
/// </summary>
internal sealed class BrowserSession : IAsyncDisposable
{
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromSeconds(5) };

    private readonly Dictionary<string, SnapshotNode> _refs = new(StringComparer.OrdinalIgnoreCase);
    private Process? _proc;
    private CdpClient? _cdp;
    private string? _baseUrl;
    private string? _targetId;

    public string Exe { get; private init; } = "";
    public string Profile { get; private init; } = "";
    public int Port { get; private set; }
    public bool Headless { get; private init; }

    /// <summary>启动时指定的 UA（空 = 浏览器默认）。HTTP 直取下载时复用它，免得被站点按 UA 拦。</summary>
    public string UserAgent { get; private set; } = "";

    /// <summary>true = 附着到用户自己开着的浏览器（不带 --user-data-dir 的那份），关的时候只断开、不杀进程。</summary>
    public bool Attached { get; private init; }

    /// <summary>附着模式的调试端点，如 <c>http://127.0.0.1:9222</c>。</summary>
    public string? Endpoint { get; private init; }

    /// <summary>当前连着的页面 target id（多标签时用来标记"活动页"）。</summary>
    public string? TargetId => _targetId;

    /// <summary>进程和调试连接都还活着——附着模式没有自己的进程，只看连接。</summary>
    public bool Alive => (Attached || _proc is { HasExited: false }) && _cdp is { Alive: true };
    public int? Pid => _proc is { HasExited: false } ? _proc.Id : null;

    /// <summary>HTA_TRACE=1 时由适配器接上，诊断连接问题时用。</summary>
    public Action<string>? Trace { get; set; }

    private void TraceLine(string message)
    {
        var sink = Trace;
        if (sink is null) return;
        try { sink(message); } catch { }
    }

    private BrowserSession() { }

    /// <summary>
    /// 启动浏览器并连上它。端口传 0 让浏览器自己挑，再读 profile 目录里的
    /// <c>DevToolsActivePort</c>；等待期间浏览器自己退出会立刻报出来（而不是干等 20 秒）。
    /// </summary>
    public static async Task<BrowserSession> LaunchAsync(LaunchOptions options, int timeoutMs, Action<string>? trace, CancellationToken ct)
    {
        var session = new BrowserSession
        {
            Exe = options.Exe,
            Profile = options.Profile,
            Headless = options.Headless,
            UserAgent = options.UserAgent,
            Trace = trace,
        };

        Directory.CreateDirectory(session.Profile);
        var portFile = Path.Combine(session.Profile, "DevToolsActivePort");
        if (File.Exists(portFile)) File.Delete(portFile);

        var psi = new ProcessStartInfo(session.Exe)
        {
            UseShellExecute = false,
            RedirectStandardOutput = false,
            RedirectStandardError = false,
            CreateNoWindow = false,
            WorkingDirectory = session.Profile,
        };
        foreach (var arg in BrowserSpec.LaunchArgs(options)) psi.ArgumentList.Add(arg);

        try
        {
            session._proc = Process.Start(psi)
                            ?? throw new OpException($"browser.launch：{session.Exe} 没有启动");
        }
        catch (System.ComponentModel.Win32Exception ex)
        {
            throw new OpException($"browser.launch：启动 {session.Exe} 失败：{ex.Message}");
        }

        session.TraceLine($"启动 {session.Exe}（pid {session.Pid}，profile {session.Profile}）");

        var deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
        while (DateTime.UtcNow < deadline)
        {
            if (session._proc.HasExited)
            {
                var hint = Integrity.IsLow()
                    ? "当前进程是低完整性（沙箱）：Chrome/Edge 的沙箱在 Low 下起不来，需要在普通桌面里跑。"
                    : "常见原因：浏览器已经在用同一个 profile（换个 profile 或先关掉那个窗口）、或没有可用的桌面会话。";
                throw new OpException(
                    $"browser.launch：浏览器启动后就退出了（退出码 {session._proc.ExitCode}）。{hint}");
            }

            if (options.Port > 0 && await ProbePortAsync(options.Port, ct))
            {
                // 显式给了端口时浏览器不一定会写 DevToolsActivePort，直接探测端口更靠谱。
                session.Port = options.Port;
                session.TraceLine($"调试端口就绪：{options.Port}（显式指定）");
                break;
            }

            if (File.Exists(portFile))
            {
                var port = BrowserSpec.PortFromFile(await ReadAllTextRetry(portFile, ct));
                if (port is not null)
                {
                    session.Port = port.Value;
                    break;
                }
            }

            await Task.Delay(100, ct);
        }

        if (session.Port == 0)
        {
            session.Kill();
            throw new OpException($"browser.launch：等了 {timeoutMs / 1000} 秒还没拿到调试端口（{portFile}）");
        }

        await session.ConnectAsync(timeoutMs, options.Url, ownProcess: true, ct);
        return session;
    }

    /// <summary>探测显式指定的调试端口是否已经能应答（浏览器不一定为显式端口写 DevToolsActivePort）。</summary>
    private static async Task<bool> ProbePortAsync(int port, CancellationToken ct)
    {
        try
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromMilliseconds(700));
            var text = await Http.GetStringAsync($"http://127.0.0.1:{port}/json/version", timeout.Token);
            return !string.IsNullOrWhiteSpace(text);
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or OperationCanceledException)
        {
            return false;
        }
    }

    /// <summary>
    /// 附着到一个已经开着调试端口的浏览器（用户自己的会话，或别处起的实例）。
    /// 不启动进程、不碰 profile；<c>browser.close</c> 只断开连接，不会关掉用户的浏览器。
    /// </summary>
    public static async Task<BrowserSession> AttachAsync(string endpointRaw, int timeoutMs, Action<string>? trace, CancellationToken ct)
    {
        var endpoint = BrowserSpec.NormalizeEndpoint(endpointRaw);
        var session = new BrowserSession
        {
            Attached = true,
            Endpoint = endpoint,
            Trace = trace,
            _baseUrl = endpoint,
        };
        if (Uri.TryCreate(endpoint, UriKind.Absolute, out var uri)) session.Port = uri.Port;

        string? browser = null;
        try
        {
            var text = await Http.GetStringAsync(endpoint + "/json/version", ct);
            using var doc = JsonDocument.Parse(text);
            if (doc.RootElement.TryGetProperty("Browser", out var b)) browser = b.GetString();
            if (doc.RootElement.TryGetProperty("User-Agent", out var ua)) session.UserAgent = ua.GetString() ?? "";
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException)
        {
            throw new OpException(
                $"browser.attach：连不上 {endpoint} 的调试端口（{ex.Message}）。要让浏览器开调试端口：完全退出它，" +
                "再用 msedge.exe --remote-debugging-port=9222 启动；或者用 browser.launch 开的独立实例（它自己带调试端口）。");
        }

        session.TraceLine($"附着到 {endpoint}（{browser ?? "浏览器"}）");
        await session.ConnectAsync(timeoutMs, null, ownProcess: false, ct);
        return session;
    }

    /// <summary>
    /// 连上某个页面并握手（<c>Page.enable</c> 必须成功）。启动瞬间浏览器会换掉最初那个
    /// about:blank target，连上去马上就被对端关掉；所以失败就重新挑 target 再连一次。
    /// 2026-12-11 实测：launch 报成功、紧随其后的 navigate 却报「调试连接已经断了」，
    /// 根因就是四个 enable 全被静默吞掉、连接其实早就断了。
    /// </summary>
    private async Task ConnectAsync(int timeoutMs, string? preferredUrl, bool ownProcess, CancellationToken ct)
    {
        const int attempts = 3;
        Exception? last = null;
        for (var attempt = 1; attempt <= attempts; attempt++)
        {
            (string Ws, string? Id) entry;
            try
            {
                entry = await WaitForTargetEntry(timeoutMs, preferredUrl, ct);
            }
            catch
            {
                if (ownProcess) Kill();
                throw;
            }

            try
            {
                await ConnectEntryAsync(entry.Ws, entry.Id, attempt, ct);
                return;
            }
            catch (Exception ex) when (ex is WebSocketException or IOException or OpException)
            {
                last = ex;
                TraceLine($"第 {attempt} 次连接失败：{ex.Message}");
                await DropCdpAsync();
                if (attempt < attempts) await Task.Delay(400, ct);
            }
        }

        if (ownProcess) Kill();
        var why = Integrity.IsLow()
            ? "当前是低完整性（Low）环境：Edge/Chrome 在 Low 下能启动，但页面是死的（调试命令永远不回），请用普通 PowerShell（Medium）跑。"
            : Attached
                ? "那个浏览器可能已经关了，或者不允许远程调试。确认 --remote-debugging-port 还开着。"
                : "浏览器起来了，但调试连接建不稳（多半是启动瞬间换页面）。再 launch 一次；顽固时删掉 profile 目录重来。";
        var action = Attached ? "attach" : "launch";
        throw new OpException(
            $"browser.{action}：调试端口开着（:{Port}），试了 {attempts} 次都握不上手（{last?.Message}）。{why}" +
            $"［进程完整性 {Integrity.Detail()}］");
    }

    private async Task ConnectEntryAsync(string ws, string? targetId, int attempt, CancellationToken ct)
    {
        TraceLine($"第 {attempt} 次连接 target（{ws}）");
        var cdp = await CdpClient.ConnectAsync(ws, TimeSpan.FromSeconds(10), ct);
        _cdp = cdp;
        try
        {
            await cdp.SendAsync("Page.enable", null, 5_000, ct);
        }
        catch
        {
            _cdp = null;
            await cdp.DisposeAsync();
            throw;
        }

        foreach (var domain in new[] { "DOM.enable", "Runtime.enable", "Accessibility.enable" })
        {
            try { await cdp.SendAsync(domain, null, 10_000, ct); }
            catch (Exception ex) when (ex is OpException or WebSocketException or IOException) { /* 老版本某些域可能不支持 */ }
        }

        // 无头窗口通常没有真正的键盘焦点，CDP 的 Input.* 事件会被直接丢掉（Puppeteer 也是靠这个开关
        // 保证输入生效）。开焦点模拟后 Input.insertText 才会落到 focus() 过的元素上。
        try { await cdp.SendAsync("Emulation.setFocusEmulationEnabled", new { enabled = true }, 10_000, ct); }
        catch (Exception ex) when (ex is OpException or WebSocketException or IOException) { /* 老版本不支持 */ }

        _targetId = targetId;
        _refs.Clear();
        TraceLine($"连接稳定（第 {attempt} 次，target {targetId ?? "?"}）");
    }

    private async Task DropCdpAsync()
    {
        if (_cdp is not null)
        {
            try { await _cdp.DisposeAsync(); } catch { }
            _cdp = null;
        }
    }

    private static async Task<string?> ReadAllTextRetry(string path, CancellationToken ct)
    {
        // 浏览器是分两次写这个文件的（先写端口、再写路径），刚出现时可能是空的
        for (var i = 0; i < 10; i++)
        {
            try { return await File.ReadAllTextAsync(path, ct); }
            catch (IOException) { await Task.Delay(50, ct); }
        }
        return null;
    }

    private async Task<(string Ws, string? Id)> WaitForTargetEntry(int timeoutMs, string? url, CancellationToken ct)
    {
        var started = DateTime.UtcNow;
        var deadline = started.AddMilliseconds(Math.Max(3000, timeoutMs));
        var created = false;
        while (DateTime.UtcNow < deadline)
        {
            var list = await TryGetJson($"/json/list");
            if (list is not null)
            {
                var hit = PickEntry(list.Value, url);
                if (hit is not null) return hit.Value;
            }

            // 刚启动时 /json/list 常有一小段是空的，先老实等一会儿再自己开页面：
            // 一上来就 PUT /json/new 会和浏览器自己的启动页叠加，用户会看到两个空白标签。
            if (!created && (DateTime.UtcNow - started).TotalMilliseconds > 1500)
            {
                created = true;
                TraceLine("1.5 秒还没等到页面，自己开一个标签");
                await TryPut($"/json/new?{Uri.EscapeDataString(url ?? "about:blank")}");
            }

            await Task.Delay(200, ct);
        }

        var why = Integrity.IsLow()
            ? "当前进程是低完整性（沙箱）：浏览器的渲染进程在 Low 下起不来，所以一个页面都没有。要在普通 PowerShell（Medium）里跑。"
            : Attached
                ? "附着到的浏览器一个 page target 都没有：它可能停在启动画面，或者远程调试没真的打开。"
                : "浏览器起来了但没给出页面：可能是启动参数被拒、或 profile 被另一个实例占着。先 browser.close 再试；顽固时删掉 profile 目录。";
        throw new OpException($"browser.{(Attached ? "attach" : "launch")}：调试端口开了（:{Port}），但拿不到可操作的页面（/json/list 一直是空的）。{why}");
    }

    /// <summary>从 /json/list 里挑一条 page target：优先 url 相同的，否则第一条。</summary>
    private static (string Ws, string? Id)? PickEntry(JsonElement list, string? preferredUrl)
    {
        if (list.ValueKind != JsonValueKind.Array) return null;

        (string Ws, string? Id)? first = null;
        foreach (var target in list.EnumerateArray())
        {
            if (target.ValueKind != JsonValueKind.Object) continue;
            var type = target.TryGetProperty("type", out var t) ? t.GetString() : null;
            if (!string.Equals(type, "page", StringComparison.OrdinalIgnoreCase)) continue;
            var ws = target.TryGetProperty("webSocketDebuggerUrl", out var w) ? w.GetString() : null;
            if (string.IsNullOrWhiteSpace(ws)) continue;
            var id = target.TryGetProperty("id", out var i) ? i.GetString() : null;
            first ??= (ws!, id);

            var url = target.TryGetProperty("url", out var u) ? u.GetString() : null;
            if (!string.IsNullOrWhiteSpace(preferredUrl) && string.Equals(url, preferredUrl, StringComparison.OrdinalIgnoreCase))
                return (ws!, id);
        }

        return first;
    }

    /// <summary>从 /json/list 里按 target id 找 ws 地址。</summary>
    private static string? LookupWs(JsonElement list, string targetId)
    {
        if (list.ValueKind != JsonValueKind.Array) return null;
        foreach (var target in list.EnumerateArray())
        {
            if (target.ValueKind != JsonValueKind.Object) continue;
            var id = target.TryGetProperty("id", out var i) ? i.GetString() : null;
            if (!string.Equals(id, targetId, StringComparison.OrdinalIgnoreCase)) continue;
            var ws = target.TryGetProperty("webSocketDebuggerUrl", out var w) ? w.GetString() : null;
            return string.IsNullOrWhiteSpace(ws) ? null : ws;
        }

        return null;
    }

    private string BaseUrl => _baseUrl ?? "http://127.0.0.1:" + Port;

    private async Task<JsonElement?> TryGetJson(string path)
    {
        try
        {
            var text = await Http.GetStringAsync(BaseUrl + path);
            using var doc = JsonDocument.Parse(text);
            return doc.RootElement.Clone();
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException)
        {
            return null;
        }
    }

    private async Task TryPut(string path)
    {
        try { await Http.PutAsync(BaseUrl + path, null); }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException) { }
    }

    private CdpClient Cdp => _cdp ?? throw new OpException("浏览器的调试连接已经断了，重新 browser.launch 一次");

    // ---- 动作 -------------------------------------------------------------

    public async Task<object> NavigateAsync(string url, int timeoutMs, CancellationToken ct)
    {
        var result = await Cdp.SendAsync("Page.navigate", new { url }, timeoutMs, ct);
        if (result.TryGetProperty("errorText", out var error) && error.ValueKind == JsonValueKind.String)
            throw new OpException($"browser.navigate：浏览器拒绝打开 {url}：{error.GetString()}");

        var deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs);
        var state = "";
        while (DateTime.UtcNow < deadline)
        {
            state = await EvaluateString("document.readyState", ct) ?? "";
            if (state is "complete" or "interactive") break;
            await Task.Delay(100, ct);
        }
        await Task.Delay(120, ct); // 让首屏脚本再跑一下

        _refs.Clear();
        return new
        {
            url = await EvaluateString("location.href", ct) ?? url,
            title = await EvaluateString("document.title", ct) ?? "",
            readyState = state,
            snapshot = false,
        };
    }

    public async Task<object> SnapshotAsync(int max, bool all, int timeoutMs, CancellationToken ct)
    {
        var request = all ? (object)new { maxDepth = -1 } : new { };
        var result = await Cdp.SendAsync("Accessibility.getFullAXTree", request, timeoutMs, ct);
        var nodes = BrowserSpec.Flatten(result, max);

        _refs.Clear();
        foreach (var node in nodes) _refs[node.Ref] = node;

        return new
        {
            url = await EvaluateString("location.href", ct) ?? "",
            title = await EvaluateString("document.title", ct) ?? "",
            count = nodes.Count,
            nodes = nodes.Select(n => new { @ref = n.Ref, role = n.Role, name = n.Name, value = n.Value }),
        };
    }

    /// <summary>
    /// 定位一个元素：给了 CSS 选择器就用页面里的 querySelector，否则用快照的 ref。
    /// 基准里写死 ref 太脆（AX 树一变编号就漂），选择器稳定得多。
    /// </summary>
    private async Task<(string ObjectId, string Ref, string Role, string Name)> LocateAsync(
        string? reference, string? selector, int timeoutMs, CancellationToken ct)
    {
        if (!string.IsNullOrWhiteSpace(selector))
        {
            var quoted = System.Text.Json.JsonSerializer.Serialize(selector);
            var reply = await Cdp.SendAsync("Runtime.evaluate", new
            {
                expression = "document.querySelector(" + quoted + ")",
                returnByValue = false,
                timeout = timeoutMs,
            }, timeoutMs, ct);

            if (reply.TryGetProperty("exceptionDetails", out var details))
                throw new OpException($"browser：选择器 {selector} 执行出错（{BrowserSpec.Collapse(details.ToString())}）");

            if (!reply.TryGetProperty("result", out var obj) || obj.ValueKind != JsonValueKind.Object
                || !obj.TryGetProperty("objectId", out var id) || id.ValueKind != JsonValueKind.String)
                throw new OpException($"browser：页面上找不到 {selector}（querySelector 返回 null）");

            return (id.GetString()!, "css:" + selector, "", selector.Trim());
        }

        if (string.IsNullOrWhiteSpace(reference))
            throw new OpException("browser：要给 ref（快照里的编号）或 selector（CSS 选择器）之一");

        var node = ResolveRef(reference);
        var objectId = await ResolveObjectId(node.BackendId, timeoutMs, ct);
        return (objectId, node.Ref, node.Role, node.Name);
    }

    public async Task<object> ClickAsync(string? reference, string? selector, int timeoutMs, CancellationToken ct)
    {
        var (objectId, refName, roleName, displayName) = await LocateAsync(reference, selector, timeoutMs, ct);
        await Call(objectId, "function(){ this.scrollIntoView({block:'center',inline:'center'}); return true; }",
            timeoutMs, ct);

        var clicked = false;
        var point = new { x = 0.0, y = 0.0 };
        try
        {
            var box = await Cdp.SendAsync("DOM.getBoxModel", new { objectId }, timeoutMs, ct);
            if (box.TryGetProperty("model", out var model) && model.TryGetProperty("content", out var quad)
                && quad.ValueKind == JsonValueKind.Array && quad.GetArrayLength() >= 8)
            {
                double xs = 0, ys = 0;
                for (var i = 0; i < 8; i += 2)
                {
                    xs += quad[i].GetDouble();
                    ys += quad[i + 1].GetDouble();
                }

                var x = xs / 4;
                var y = ys / 4;
                point = new { x, y };
                await Cdp.SendAsync("Input.dispatchMouseEvent",
                    new { type = "mouseMoved", x, y, button = "none", clickCount = 0 }, timeoutMs, ct);
                await Cdp.SendAsync("Input.dispatchMouseEvent",
                    new { type = "mousePressed", x, y, button = "left", clickCount = 1 }, timeoutMs, ct);
                await Cdp.SendAsync("Input.dispatchMouseEvent",
                    new { type = "mouseReleased", x, y, button = "left", clickCount = 1 }, timeoutMs, ct);
                clicked = true;
            }
        }
        catch (OpException)
        {
            // 元素没有几何盒子（隐藏、在 iframe 里、或纯 ARIA 节点）：退回 JS click
        }

        if (!clicked)
            await Call(objectId, "function(){ this.click(); return true; }", timeoutMs, ct);

        await Task.Delay(120, ct);
        return new
        {
            @ref = refName,
            role = roleName,
            name = displayName,
            how = clicked ? "mouse" : "js",
            x = clicked ? point.x : (double?)null,
            y = clicked ? point.y : (double?)null,
            url = await EvaluateString("location.href", ct) ?? "",
        };
    }

    public async Task<object> FillAsync(string? reference, string? selector, string text, int timeoutMs, CancellationToken ct)
    {
        var (objectId, refName, roleName, displayName) = await LocateAsync(reference, selector, timeoutMs, ct);

        await Call(objectId,
            "function(){ this.focus(); if (typeof this.select === 'function') this.select(); return true; }",
            timeoutMs, ct);
        await Cdp.SendAsync("Input.insertText", new { text }, timeoutMs, ct);

        var value = await Call(objectId, "function(){ return this.value ?? this.innerText ?? null; }",
            timeoutMs, ct);

        // 焦点没抢到（或元素不接受 InsertText，如 contenteditable 被遮挡）时退到直接赋值：
        // 输入框靠 value + input/change 事件，其它元素靠 textContent。how 里如实标出来。
        var how = "insertText";
        if (!string.IsNullOrEmpty(text) && (value is null || Convert.ToString(value)?.Length == 0))
        {
            value = await Call(objectId,
                "function(t){ const el = this; if ('value' in el) { el.value = t; } else { el.textContent = t; }" +
                " el.dispatchEvent(new Event('input', { bubbles: true }));" +
                " el.dispatchEvent(new Event('change', { bubbles: true }));" +
                " return el.value ?? el.textContent ?? null; }",
                timeoutMs, ct, text);
            how = "js";
        }

        return new { @ref = refName, role = roleName, name = displayName, value, how };
    }

    public async Task<object> SelectAsync(string? reference, string? selector, string value, int timeoutMs, CancellationToken ct)
    {
        var (objectId, refName, roleName, displayName) = await LocateAsync(reference, selector, timeoutMs, ct);
        var applied = await Call(objectId,
            "function(v){ this.value = v; " +
            "this.dispatchEvent(new Event('input',{bubbles:true})); " +
            "this.dispatchEvent(new Event('change',{bubbles:true})); return this.value; }",
            timeoutMs, ct, value);
        return new { @ref = refName, role = roleName, name = displayName, value = applied };
    }

    public async Task<object> TextAsync(int maxChars, string? contains, CancellationToken ct)
    {
        var text = await EvaluateString("document.body ? document.body.innerText : ''", ct, 20_000) ?? "";
        // contains 是给基准/自检用的：正文里没有这串就直接失败，不用把整页正文搬回来比对。
        if (!string.IsNullOrEmpty(contains) && text.IndexOf(contains, StringComparison.OrdinalIgnoreCase) < 0)
            throw new OpException($"browser.text：正文里没找到「{contains}」（正文 {text.Length} 字，开头是「{BrowserSpec.Collapse(text)}」）");
        if (maxChars > 0 && text.Length > maxChars) text = text[..maxChars] + "…";
        return new
        {
            url = await EvaluateString("location.href", ct) ?? "",
            title = await EvaluateString("document.title", ct) ?? "",
            chars = text.Length,
            text,
        };
    }

    // ---- eval / 上传下载 / 多标签 -----------------------------------------

    /// <summary>
    /// 在页面里执行一段 JS，返回值按 JSON 交回（字符串原样、对象/数组给 JSON 文本）。
    /// 这就是"用户在该页控制台里敲一行"的能力，所以 op 定成 destructive。
    /// </summary>
    public async Task<object> EvalAsync(string expression, int maxChars, int timeoutMs, CancellationToken ct)
    {
        var result = await Cdp.SendAsync("Runtime.evaluate", new
        {
            expression,
            returnByValue = true,
            awaitPromise = true,
            userGesture = true,
        }, timeoutMs, ct);

        if (result.TryGetProperty("exceptionDetails", out var ex))
        {
            var text = ex.TryGetProperty("text", out var t) ? t.GetString() : null;
            var described = ex.TryGetProperty("exception", out var e) && e.TryGetProperty("description", out var d)
                ? d.GetString()
                : null;
            throw new OpException($"browser.eval：页面上执行报错：{described ?? text ?? "（没有错误详情）"}");
        }

        var (value, kind) = ValueOf(result);
        _refs.Clear(); // 脚本可能改了 DOM，旧 ref 不一定还指着原来那个东西
        var text2 = BrowserSpec.Truncate(value, maxChars);
        return new { value = text2, kind, chars = text2?.Length ?? 0 };
    }

    public async Task<object> PagesAsync(CancellationToken ct)
    {
        var list = await TryGetJson($"/json/list")
            ?? throw new OpException("browser.pages：调试端口没有响应（/json/list 拿不到）。浏览器可能已经被关了。");
        var pages = BrowserSpec.DescribePages(list, _targetId);
        return new
        {
            count = pages.Count,
            active = _targetId,
            pages = pages.Select((p, i) => new
            {
                index = i + 1,
                id = p.Id,
                url = p.Url,
                title = p.Title,
                active = p.Active,
            }),
        };
    }

    public async Task<object> NewPageAsync(string? url, int timeoutMs, CancellationToken ct)
    {
        var target = string.IsNullOrWhiteSpace(url) ? "about:blank" : BrowserSpec.NormalizeUrl(url);
        var (id, ws) = await OpenTargetAsync(target, timeoutMs, ct);
        await ConnectEntryAsync(ws, id, 1, ct);
        return new
        {
            opened = true,
            id,
            url = await EvaluateString("location.href", ct) ?? target,
            title = await EvaluateString("document.title", ct) ?? "",
        };
    }

    public async Task<object> SwitchPageAsync(string? spec, int timeoutMs, CancellationToken ct)
    {
        var list = await TryGetJson($"/json/list")
            ?? throw new OpException("browser.switch_page：拿不到页面列表（浏览器可能已经被关了）。");
        var pages = BrowserSpec.DescribePages(list, _targetId);
        var index = BrowserSpec.ChoosePage(pages, spec);
        var page = pages[index];

        if (string.Equals(page.Id, _targetId, StringComparison.OrdinalIgnoreCase))
            return new { switched = false, index = index + 1, id = page.Id, url = page.Url, title = page.Title, count = pages.Count };

        var ws = LookupWs(list, page.Id)
            ?? throw new OpException($"browser.switch_page：页面 {page.Id} 没有调试地址（可能正在关）。");
        await DropCdpAsync();
        await ConnectEntryAsync(ws, page.Id, 1, ct);
        return new
        {
            switched = true,
            index = index + 1,
            id = page.Id,
            url = await EvaluateString("location.href", ct) ?? page.Url,
            title = await EvaluateString("document.title", ct) ?? page.Title,
            count = pages.Count,
        };
    }

    public async Task<object> ClosePageAsync(string? spec, int timeoutMs, CancellationToken ct)
    {
        var list = await TryGetJson($"/json/list")
            ?? throw new OpException("browser.close_page：拿不到页面列表（浏览器可能已经被关了）。");
        var pages = BrowserSpec.DescribePages(list, _targetId);
        var index = BrowserSpec.ChoosePage(pages, spec);
        var page = pages[index];
        var closingSelf = string.Equals(page.Id, _targetId, StringComparison.OrdinalIgnoreCase);

        try
        {
            await Cdp.SendAsync("Target.closeTarget", new { targetId = page.Id }, timeoutMs, ct);
        }
        catch (OpException)
        {
            // 老版本没有 Target 域：退到 HTTP 端点。
            await TryGet($"/json/close/{Uri.EscapeDataString(page.Id)}");
        }

        if (!closingSelf)
        {
            // Target.closeTarget 是异步的：发完立刻查 /json/list 还会看到那张正在关的页，
            // 于是紧接着的 pages 会多出一张、remaining 也不准。这里等它从列表里消失（最多 1.5 秒）。
            var remaining = Math.Max(0, pages.Count - 1);
            for (var attempt = 0; attempt < 10; attempt++)
            {
                await Task.Delay(150, ct);
                var rest = await TryGetJson("/json/list");
                if (rest is null) break;
                var after = BrowserSpec.DescribePages(rest.Value, _targetId);
                if (after.All(p => !string.Equals(p.Id, page.Id, StringComparison.OrdinalIgnoreCase)))
                {
                    remaining = after.Count;
                    break;
                }
            }
            return new { closed = page.Id, index = index + 1, remaining, active = _targetId };
        }

        await DropCdpAsync();
        _targetId = null;
        for (var attempt = 0; attempt < 10; attempt++)
        {
            await Task.Delay(150, ct);
            var rest = await TryGetJson($"/json/list");
            if (rest is null) break;
            var after = BrowserSpec.DescribePages(rest.Value);
            if (after.Count == 0) break;
            var ws = LookupWs(rest.Value, after[0].Id);
            if (ws is null) continue;
            await ConnectEntryAsync(ws, after[0].Id, 1, ct);
            return new
            {
                closed = page.Id,
                index = 1,
                remaining = after.Count,
                id = after[0].Id,
                url = await EvaluateString("location.href", ct) ?? after[0].Url,
                title = await EvaluateString("document.title", ct) ?? after[0].Title,
            };
        }

        return new { closed = page.Id, index = 1, remaining = 0, id = (string?)null, url = (string?)null, title = (string?)null };
    }

    /// <summary>把本地文件塞进页面上的 &lt;input type=file&gt;（不走模拟点击，浏览器也拦不住）。</summary>
    public async Task<object> UploadAsync(string reference, IReadOnlyList<string> files, int timeoutMs, CancellationToken ct)
    {
        if (files.Count == 0) throw new OpException("browser.upload：files 是空的，给一个或多个文件路径");

        var paths = new List<string>();
        foreach (var raw in files)
        {
            var full = HtaPaths.Expand(raw);
            if (!File.Exists(full)) throw new OpException($"browser.upload：找不到文件 {raw}（{full}）");
            paths.Add(full);
        }

        var node = ResolveRef(reference);
        await Cdp.SendAsync("DOM.setFileInputFiles", new { files = paths, backendNodeId = node.BackendId }, timeoutMs, ct);
        var objectId = await ResolveObjectId(node.BackendId, timeoutMs, ct);
        var names = await Call(objectId,
            "function(){ return Array.prototype.map.call(this.files || [], function(f){ return f.name; }).join(', '); }",
            timeoutMs, ct) as string ?? "";

        return new
        {
            @ref = node.Ref,
            files = paths,
            input = names,
            count = paths.Count,
            // 有些页面（或上传进度）要等网络回来；这里只保证"文件已填入控件"。
            hint = "文件已经填进控件；页面如果还有「上传」按钮，再 click 它。",
        };
    }

    /// <summary>
    /// 打开"允许下载 + 指定目录"。Browser.setDownloadBehavior 只在 browser 级会话上有效，
    /// 而这里连的是 page 级 ws，所以在 page 会话上发会报找不到命令（旧代码吞掉了这个错，
    /// 表现为下载永远等不到文件）。正确做法：拿 /json/version 里的 webSocketDebuggerUrl
    /// 另开一条 browser 级连接发一次，再把 page 级的两条退化写法留作兜底。
    /// </summary>
    private async Task EnableDownloadsAsync(string dir, int timeoutMs, CancellationToken ct)
    {
        try
        {
            var version = await TryGetJson("/json/version");
            var ws = version is { } v && v.TryGetProperty("webSocketDebuggerUrl", out var w) ? w.GetString() : null;
            if (!string.IsNullOrWhiteSpace(ws))
            {
                await using var browserCdp = await CdpClient.ConnectAsync(ws!, TimeSpan.FromSeconds(10), ct);
                await browserCdp.SendAsync("Browser.setDownloadBehavior",
                    new { behavior = "allow", downloadPath = dir, eventsEnabled = true }, timeoutMs, ct);
                TraceLine($"下载目录已设为 {dir}（browser 级会话）");
                return;
            }
        }
        catch (Exception ex) when (ex is OpException or WebSocketException or IOException or TaskCanceledException)
        {
            TraceLine($"browser 级设置下载目录失败，退回 page 级：{ex.Message}");
        }

        try
        {
            await Cdp.SendAsync("Browser.setDownloadBehavior",
                new { behavior = "allow", downloadPath = dir, eventsEnabled = true }, timeoutMs, ct);
        }
        catch (OpException)
        {
            await Cdp.SendAsync("Page.setDownloadBehavior", new { behavior = "allow", downloadPath = dir }, timeoutMs, ct);
        }
    }

    /// <summary>
    /// 触发一次下载并等文件落盘。ref 指向页面里的下载按钮（click 它），或者给 url 直接导航到下载地址。
    /// 默认目录 &lt;HTA_HOME&gt;\browser\downloads。
    /// </summary>
    public async Task<object> DownloadAsync(string? directory, string? reference, string? selector, string? url, int timeoutMs, long limit, int quietMs, CancellationToken ct)
    {
        if (string.IsNullOrWhiteSpace(reference) && string.IsNullOrWhiteSpace(selector) && string.IsNullOrWhiteSpace(url))
            throw new OpException("browser.download：ref / selector / url 至少给一个（页面里已经有下载按钮就传 ref 或 selector）");

        // 一定要用绝对路径：CDP 的 downloadPath 由浏览器进程解析，相对路径会落到它的工作目录里，
        // 而我们在自己的进程里等文件，于是永远等不到（drivethelife 那次排查的真因）。
        var dir = Path.GetFullPath(string.IsNullOrWhiteSpace(directory)
            ? Path.Combine(HtaPaths.Root, "browser", "downloads")
            : HtaPaths.Expand(directory));
        Directory.CreateDirectory(dir);

        var before = new HashSet<string>(
            Directory.EnumerateFiles(dir).Select(f => Path.GetFileName(f)),
            StringComparer.OrdinalIgnoreCase);

        // Edge 会忽略 Browser.setDownloadBehavior 的 downloadPath，把文件写进用户默认下载目录（本机 Edge 156 实测：
        // 目标目录一个字都没有，D:\Downloads 里每次多一份）。所以除了盯目标目录，还要盯默认目录，把落在
        // 那儿的文件搬回来——否则每跑一次下载，用户目录里就多一个副本。
        var altDir = DefaultDownloadsFolder();
        if (altDir is not null && string.Equals(Path.GetFullPath(altDir), dir, StringComparison.OrdinalIgnoreCase))
            altDir = null;
        HashSet<string>? altBefore = null;
        if (altDir is not null)
        {
            try
            {
                altBefore = new HashSet<string>(
                    Directory.EnumerateFiles(altDir).Select(f => Path.GetFileName(f)),
                    StringComparer.OrdinalIgnoreCase);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                TraceLine($"默认下载目录读不了（{altDir}）：{ex.Message}，这次只盯目标目录");
                altDir = null;
            }
        }

        // 只给了绝对 http(s) 地址时不必过浏览器：下载本身不依赖页面上下文（不需要 cookie 也从
        // 请求头拿到了），而浏览器那条路会被下载类扩展/策略劫持——用户装了"捕获下载"插件时，
        // 导航会被插件接管，文件落盘很慢甚至一直不落。这里直接用 HTTP 取，结果等价且确定性更好。
        if (string.IsNullOrWhiteSpace(reference) && string.IsNullOrWhiteSpace(selector) && IsHttpUrl(url))
        {
            var startedAt = DateTime.UtcNow;
            var (fetched, cut) = await HttpFetchAsync(url!, dir, limit, ct);
            if (fetched is null)
                throw new OpException(
                    $"browser.download：按 url 直取失败（{url}），检查地址是否可达、是否需要登录态");

            return new
            {
                path = fetched.FullName,
                files = new[] { new { name = fetched.Name, bytes = fetched.Length } },
                count = 1,
                how = "http",
                truncated = cut,
                ms = (int)(DateTime.UtcNow - startedAt).TotalMilliseconds,
            };
        }

        try
        {
            await EnableDownloadsAsync(dir, timeoutMs, ct);
        }
        catch (Exception ex) when (ex is OpException or WebSocketException or IOException or TaskCanceledException)
        {
            // 下载目录设不上就继续：至少让后续点击/导航发生，等不到文件时会报出更具体的错。
            TraceLine($"设置下载目录失败（{dir}）：{ex.Message}");
        }

        var started = DateTime.UtcNow;
        // 点之前先把链接地址抄下来：点击后页面可能就跳走/被替换，而且下载失败时要用它兜底。
        string? knownHref = null;
        if (string.IsNullOrWhiteSpace(url) && !string.IsNullOrWhiteSpace(reference))
        {
            try
            {
                var (objectId, _, _, _) = await LocateAsync(reference, null, timeoutMs, ct);
                knownHref = await Call(objectId, "function(){ return this.href || this.getAttribute('href') || ''; }",
                    timeoutMs, ct) as string;
            }
            catch (OpException)
            {
                // 抄不到就算了，后面还能按 selector / url 兜底。
            }
        }

        if (!string.IsNullOrWhiteSpace(reference) || !string.IsNullOrWhiteSpace(selector))
            await ClickAsync(reference, selector, timeoutMs, ct);
        else
        {
            // 直接导航到下载地址时，Chromium 会把这次导航以 net::ERR_ABORTED 结束（正文被交给下载器了）。
            // 这是"下载已经开始"的正常信号，不该让整个 op 失败；后面照常等文件落盘。
            try { await NavigateAsync(url!, timeoutMs, ct); }
            catch (OpException ex) when (ex.Message.Contains("ERR_ABORTED", StringComparison.OrdinalIgnoreCase)) { }
        }

        var candidateHref = await TryResolveHrefAsync(knownHref, selector, url, ct);
        var deadline = started.AddMilliseconds(Math.Max(3000, timeoutMs));
        // 浏览器认真下载时会立刻建 .crdownload/.tmp（或直接落成品）。安静超过 quietMs、而我们又抄到了
        // 链接地址，就没必要干等整个 timeout 了，提前转 HTTP 直取。quietMs 由调用方的 wait 参数给
        // （默认 500 ms）：浏览器管道根本不落盘的机器上，这个值直接决定下载快慢。
        var quietFallbackAt = started.AddMilliseconds(Math.Clamp(quietMs, 200, Math.Max(200, timeoutMs)));
        var (landed, quiet) = await WaitForLandedAsync(dir, before, altDir, altBefore, deadline, quietFallbackAt, candidateHref, ct);

        // 浏览器的下载管道在某些环境里会把响应取下来却不落盘：服务端日志看得到 GET /a.bin，
        // 下载目录里却始终没有文件（本机 Edge 126 无头/有头都一样）。这时按页面里的 href
        // 自己用 HTTP 再取一次——下载本身不含 JS 逻辑，结果等价；how 字段标明走的哪条路。
        var how = "browser";
        var truncated = false;
        if (landed is null && !string.IsNullOrWhiteSpace(candidateHref))
        {
            TraceLine($"浏览器没有落盘，改用 HTTP 直取：{candidateHref}");
            try
            {
                (landed, truncated) = await HttpFetchAsync(candidateHref!, dir, limit, ct);
            }
            catch (Exception ex) when (ex is OpException or HttpRequestException or IOException or TaskCanceledException)
            {
                // 没取到不等于没得取：可能是地址需要登录态，或者是 POST 型下载。
                TraceLine($"HTTP 直取失败（{ex.Message}），回浏览器继续等剩下的时间");
                landed = null;
            }

            if (landed is not null)
            {
                how = "http";
                // 浏览器可能同时在默认目录里写了同一份：HTTP 已经拿到，就把那份清掉，别污染用户目录。
                CleanupAltCopies(altDir, altBefore, landed);
            }
            else if (quiet)
            {
                // 安静窗口可能设得太短：浏览器其实还在慢慢下。别急着报错，把剩下的 timeout 等完。
                TraceLine("等待窗口到点时浏览器还在安静期、HTTP 也没取到，回到浏览器等到 timeout 为止");
                (landed, _) = await WaitForLandedAsync(dir, before, altDir, altBefore, deadline, null, null, ct);
            }
        }

        var files = new DirectoryInfo(dir).EnumerateFiles()
            .Where(f => !before.Contains(f.Name))
            .OrderBy(f => f.Name)
            .Select(f => new { name = f.Name, bytes = f.Length })
            .ToList();

        if (landed is null && files.Count == 0)
        {
            throw new OpException(
                $"browser.download：等了 {timeoutMs / 1000} 秒没等到文件（目录 {dir}）。" +
                "可能被浏览器拦了（看地址栏右侧的下载/权限图标），或者这次点击没触发下载。" +
                "传 selector 时适配器还会按链接 href 直接 HTTP 取一次；ref 定位的元素没有 CSS 选择器，退不了这条路。");
        }

        return new
        {
            path = landed?.FullName ?? Path.Combine(dir, files[0].name),
            files,
            count = files.Count,
            how,
            truncated,
            ms = (int)(DateTime.UtcNow - started).TotalMilliseconds,
        };
    }

    /// <summary>
    /// 在目录里等一个新文件「稳定下来」（连续两次看到同样大小）。quietAt 非空时，到点还是一片安静
    /// （连 .crdownload 都没有）就提前返回 null + quiet=true，让调用方先试 HTTP 兜底；第二轮传 null
    /// 就老实等到 deadline——万一浏览器只是慢、或者下载是 POST 型（HTTP 直取取不到），也不能提前判死。
    /// altDir 是「浏览器实际会写的地方」（用户默认下载目录）：Edge 会忽略 downloadPath，文件落那儿，
    /// 所以这里一并盯着，稳定了就搬进 dir，并在返回值里说明搬过。
    /// </summary>
    private async Task<(FileInfo? Landed, bool Quiet)> WaitForLandedAsync(
        string dir, HashSet<string> before, string? altDir, HashSet<string>? altBefore,
        DateTime deadline, DateTime? quietAt, string? candidateHref, CancellationToken ct)
    {
        var sawTemp = false;
        long lastSize = -1;
        var altSizes = new Dictionary<string, long>(StringComparer.OrdinalIgnoreCase);
        while (DateTime.UtcNow < deadline)
        {
            var sawSomething = false;
            foreach (var file in new DirectoryInfo(dir).EnumerateFiles())
            {
                if (before.Contains(file.Name)) continue;
                if (IsTempName(file.Name))
                {
                    sawTemp = true;
                    continue;
                }

                // 浏览器有时候先建一个 0 字节的占位文件就不再写了（drivethelife 的 83 MB 安装包就是）。
                // 空文件不算下载完成，也不算"有进展"，否则会拿一个 0 字节的"成功"去骗调用方。
                if (file.Length <= 0) continue;

                sawSomething = true;
                if (file.Length == lastSize) return (file, false);
                lastSize = file.Length;
            }

            if (altDir is not null && altBefore is not null)
            {
                foreach (var file in new DirectoryInfo(altDir).EnumerateFiles())
                {
                    if (altBefore.Contains(file.Name)) continue;
                    if (IsTempName(file.Name))
                    {
                        // 默认目录里出现未确认的 .crdownload：说明浏览器正在写，别急着转 HTTP。
                        sawTemp = true;
                        continue;
                    }

                    if (file.Length <= 0) continue;
                    sawSomething = true;
                    if (altSizes.TryGetValue(file.Name, out var seen) && seen == file.Length)
                    {
                        var moved = TryMoveInto(file, dir);
                        if (moved is not null)
                        {
                            TraceLine($"浏览器把文件写在了默认下载目录（{altDir}），已搬回 {dir}");
                            return (moved, false);
                        }

                        continue;
                    }

                    altSizes[file.Name] = file.Length;
                }
            }

            if (quietAt is DateTime quiet && !sawSomething && !sawTemp && candidateHref is not null &&
                DateTime.UtcNow > quiet)
            {
                TraceLine("浏览器在等待窗口内没写任何文件（连 .crdownload 都没有），提前转 HTTP 直取");
                return (null, true);
            }

            await Task.Delay(150, ct);
        }

        return (null, false);
    }

    /// <summary>
    /// HTTP 已经拿到成品时，把默认下载目录里浏览器顺手写下的同一份清掉（按「同名去序号 + 同大小」认，
    /// 不去碰用户自己下的文件）。删不掉只记一行，不影响这次下载的结果。
    /// </summary>
    private void CleanupAltCopies(string? altDir, HashSet<string>? altBefore, FileInfo landed)
    {
        if (altDir is null || altBefore is null) return;
        try
        {
            foreach (var file in new DirectoryInfo(altDir).EnumerateFiles())
            {
                if (altBefore.Contains(file.Name) || IsTempName(file.Name)) continue;
                if (file.Length != landed.Length) continue;
                if (!SameBaseName(file.Name, landed.Name)) continue;
                try
                {
                    file.Delete();
                    TraceLine($"默认下载目录里的重复副本已清理：{file.FullName}");
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    TraceLine($"清理默认目录副本失败（{file.Name}）：{ex.Message}");
                }
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // 默认目录不在/读不了都不影响主流程。
        }
    }

    /// <summary>「a.bin」与「a (3).bin」算同一个文件（浏览器重名时会加序号）。</summary>
    private static bool SameBaseName(string left, string right)
    {
        static string Strip(string name)
        {
            var stem = Path.GetFileNameWithoutExtension(name);
            var dot = stem.LastIndexOf('.');
            var cut = stem.LastIndexOf(" (", StringComparison.Ordinal);
            if (cut > 0 && stem.EndsWith(")", StringComparison.Ordinal))
            {
                var inner = stem.Substring(cut + 2, stem.Length - cut - 3);
                if (inner.Length > 0 && inner.All(char.IsDigit)) return stem.Substring(0, cut) + Path.GetExtension(name);
            }

            _ = dot;
            return name;
        }

        return string.Equals(Strip(left), Strip(right), StringComparison.OrdinalIgnoreCase);
    }
    /// <summary>浏览器的未完成文件：Edge 在默认目录里叫「未确认 NNNN.crdownload」，Chrome 叫 .crdownload/.tmp。</summary>
    private static bool IsTempName(string name) =>
        name.EndsWith(".crdownload", StringComparison.OrdinalIgnoreCase) ||
        name.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase) ||
        name.StartsWith("未确认", StringComparison.OrdinalIgnoreCase);

    /// <summary>把浏览器落在别处的文件搬进目标目录（同名就加序号）。浏览器还占着句柄时返回 null，下一轮再试。</summary>
    private static FileInfo? TryMoveInto(FileInfo source, string dir)
    {
        var target = UniquePath(dir, source.Name);
        try
        {
            File.Move(source.FullName, target);
            return new FileInfo(target);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return null;
        }
    }

    /// <summary>
    /// 系统默认下载目录（Edge/Chrome 自己不认 downloadPath 时会写这里）。先读注册表里的 Known Folder，
    /// 拿不到就退回 %USERPROFILE%\Downloads。
    /// </summary>
    private string? DefaultDownloadsFolder()
    {
        try
        {
            using var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(
                @"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders");
            if (key?.GetValue("{374DE290-123F-4565-9164-39C4925E467B}") is string raw && raw.Trim().Length > 0)
            {
                var expanded = Environment.ExpandEnvironmentVariables(raw).Trim();
                if (expanded.Length > 0) return Path.GetFullPath(expanded);
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.Security.SecurityException)
        {
            TraceLine($"读默认下载目录失败（{ex.Message}），退回 %USERPROFILE%\\Downloads");
        }

        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        return string.IsNullOrEmpty(home) ? null : Path.Combine(home, "Downloads");
    }
    /// <summary>
    /// 找出这次下载真正要拿的 URL：已知 href（ref 元素上抄的）或 url 参数优先；否则用 selector 读
    /// 元素的 href（相对地址原样返回，由 HttpFetchAsync 结合当前页面 URL 解析）。
    /// </summary>
    private static bool IsHttpUrl(string? value) =>
        Uri.TryCreate(value, UriKind.Absolute, out var u) && (u.Scheme == Uri.UriSchemeHttp || u.Scheme == Uri.UriSchemeHttps);

    private async Task<string?> TryResolveHrefAsync(string? knownHref, string? selector, string? url, CancellationToken ct)
    {
        if (!string.IsNullOrWhiteSpace(knownHref)) return knownHref;
        if (!string.IsNullOrWhiteSpace(url)) return url;
        if (string.IsNullOrWhiteSpace(selector)) return null;

        try
        {
            var quoted = System.Text.Json.JsonSerializer.Serialize(selector);
            var href = await EvaluateString(
                "(function(){var e=document.querySelector(" + quoted + ");" +
                "return e ? (e.href || e.getAttribute('href') || '') : '';})()", ct);
            return string.IsNullOrWhiteSpace(href) ? null : href;
        }
        catch (OpException)
        {
            return null;
        }
    }

    /// <summary>
    /// 用页面里的 href 直接 GET 到下载目录；带 UA / Referer / 同源 cookie，尽量和浏览器一致。
    /// <paramref name="limit"/> &gt; 0 时只取前 N 字节（大文件验证用，避免为了"链路能通"等几十秒），
    /// 返回的 truncated 标明是否被截断。
    /// </summary>
    private async Task<(FileInfo? File, bool Truncated)> HttpFetchAsync(string href, string dir, long limit, CancellationToken ct)
    {
        try
        {
            var pageUrl = await EvaluateString("location.href", ct) ?? _baseUrl ?? "";
            if (!Uri.TryCreate(pageUrl, UriKind.Absolute, out var page)) return (null, false);
            if (!Uri.TryCreate(page, href, out var target)) return (null, false);
            if (target.Scheme == Uri.UriSchemeFile) return await CopyLocalAsync(target, dir, limit, ct);
            if (target.Scheme != Uri.UriSchemeHttp && target.Scheme != Uri.UriSchemeHttps) return (null, false);

            string? cookie = null;
            if (string.Equals(target.Host, page.Host, StringComparison.OrdinalIgnoreCase))
                cookie = await EvaluateString("document.cookie", ct);

            using var client = new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
            using var request = new HttpRequestMessage(HttpMethod.Get, target);
            if (!string.IsNullOrWhiteSpace(UserAgent))
                request.Headers.TryAddWithoutValidation("User-Agent", UserAgent);
            request.Headers.TryAddWithoutValidation("Referer", page.ToString());
            request.Headers.TryAddWithoutValidation("Accept", "*/*");
            if (!string.IsNullOrWhiteSpace(cookie))
                request.Headers.TryAddWithoutValidation("Cookie", cookie);

            using var response = await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, ct);
            if (!response.IsSuccessStatusCode)
            {
                TraceLine($"HTTP 直取返回 {(int)response.StatusCode} {response.ReasonPhrase}");
                return (null, false);
            }

            var path = UniquePath(dir, NameFromResponse(response, target));

            var declared = response.Content.Headers.ContentLength;
            var cap = limit > 0 ? limit : long.MaxValue;
            long total = 0;
            await using (var target0 = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            await using (var source = await response.Content.ReadAsStreamAsync(ct))
            {
                var buffer = new byte[81920];
                while (total < cap)
                {
                    var want = (int)Math.Min(buffer.Length, cap - total);
                    var read = await source.ReadAsync(buffer.AsMemory(0, want), ct);
                    if (read <= 0) break;
                    await target0.WriteAsync(buffer.AsMemory(0, read), ct);
                    total += read;
                }
            }

            var info = new FileInfo(path);
            var truncated = (declared.HasValue && info.Length < declared.Value) ||
                            (limit > 0 && declared is null && info.Length >= limit);
            TraceLine($"HTTP 直取完成：{info.Name}（{info.Length} B{(truncated ? "，已截断" : "")}）");
            return (info, truncated);
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or IOException
                                       or InvalidOperationException or UriFormatException or OpException)
        {
            TraceLine($"HTTP 直取失败：{ex.Message}");
            return (null, false);
        }
    }

    /// <summary>在目录里挑一个不撞名的路径：同名 0 字节占位先删，其余依次加 " (n)"。</summary>
    private static string UniquePath(string dir, string name)
    {
        var path = Path.Combine(dir, name);
        if (File.Exists(path) && new FileInfo(path).Length == 0) File.Delete(path);
        var stem = Path.GetFileNameWithoutExtension(name);
        var ext = Path.GetExtension(name);
        for (var n = 1; File.Exists(path) && n < 1000; n++) path = Path.Combine(dir, stem + $" ({n})" + ext);
        return path;
    }

    /// <summary>
    /// file:// 页面上的下载链接：浏览器同样可能不落盘，这里直接从磁盘复制——语义与 HTTP 兜底一致
    /// （limit 截断、truncated 标记），让"本地页面验证下载链路"不必先起一个 http 服务。
    /// </summary>
    private async Task<(FileInfo? File, bool Truncated)> CopyLocalAsync(Uri target, string dir, long limit, CancellationToken ct)
    {
        try
        {
            var source = new FileInfo(target.LocalPath);
            if (!source.Exists)
            {
                TraceLine($"本地下载源不存在：{source.FullName}");
                return (null, false);
            }

            var path = UniquePath(dir, source.Name);
            var cap = limit > 0 ? limit : long.MaxValue;
            long total = 0;
            await using (var src = new FileStream(source.FullName, FileMode.Open, FileAccess.Read, FileShare.Read))
            await using (var dst = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                var buffer = new byte[81920];
                while (total < cap)
                {
                    var want = (int)Math.Min(buffer.Length, cap - total);
                    var read = await src.ReadAsync(buffer.AsMemory(0, want), ct);
                    if (read <= 0) break;
                    await dst.WriteAsync(buffer.AsMemory(0, read), ct);
                    total += read;
                }
            }

            var info = new FileInfo(path);
            var truncated = limit > 0 && info.Length >= limit && info.Length < source.Length;
            TraceLine($"本地复制完成：{info.Name}（{info.Length} B{(truncated ? "，已截断" : "")}）");
            return (info, truncated);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            TraceLine($"本地复制失败：{ex.Message}");
            return (null, false);
        }
    }

    /// <summary>文件名优先取 Content-Disposition，其次取 URL 最后一段；非法字符替换掉。</summary>
    private static string NameFromResponse(HttpResponseMessage response, Uri target)
    {
        var disposition = response.Content.Headers.ContentDisposition;
        var name = disposition?.FileNameStar ?? disposition?.FileName;
        if (!string.IsNullOrWhiteSpace(name)) name = name.Trim('"', ' ');
        if (string.IsNullOrWhiteSpace(name))
            name = Uri.UnescapeDataString(Path.GetFileName(target.AbsolutePath));
        if (string.IsNullOrWhiteSpace(name)) name = "download";

        foreach (var bad in Path.GetInvalidFileNameChars()) name = name.Replace(bad, '_');
        return name;
    }

    private async Task<(string Id, string Ws)> OpenTargetAsync(string url, int timeoutMs, CancellationToken ct)
    {
        JsonElement? created = null;
        try
        {
            using var response = await Http.PutAsync(BaseUrl + "/json/new?" + Uri.EscapeDataString(url), null, ct);
            var text = await response.Content.ReadAsStringAsync(ct);
            using var doc = JsonDocument.Parse(text);
            created = doc.RootElement.Clone();
        }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException or JsonException)
        {
            try
            {
                var text = await Http.GetStringAsync(BaseUrl + "/json/new?" + Uri.EscapeDataString(url), ct);
                using var doc = JsonDocument.Parse(text);
                created = doc.RootElement.Clone();
            }
            catch (Exception ex2) when (ex2 is HttpRequestException or TaskCanceledException or JsonException)
            {
                throw new OpException($"browser：开新标签失败（{ex2.Message}）。浏览器可能已经关了。");
            }
        }

        var id = created!.Value.TryGetProperty("id", out var i) ? i.GetString() : null;
        var ws = created!.Value.TryGetProperty("webSocketDebuggerUrl", out var w) ? w.GetString() : null;
        if (!string.IsNullOrWhiteSpace(id) && !string.IsNullOrWhiteSpace(ws)) return (id!, ws!);

        // 有些版本 /json/new 不回 ws 地址：按 id 去 /json/list 里找。
        if (!string.IsNullOrWhiteSpace(id))
        {
            var deadline = DateTime.UtcNow.AddMilliseconds(Math.Max(2000, timeoutMs));
            while (DateTime.UtcNow < deadline)
            {
                var list = await TryGetJson($"/json/list");
                if (list is not null)
                {
                    var found = LookupWs(list.Value, id!);
                    if (found is not null) return (id!, found);
                }

                await Task.Delay(100, ct);
            }
        }

        throw new OpException("browser：新标签开出来了，但拿不到它的调试地址（/json/new 没回 webSocketDebuggerUrl）。");
    }

    private static (string? Text, string Kind) ValueOf(JsonElement result)
    {
        if (!result.TryGetProperty("result", out var res)) return (null, "undefined");
        var type = res.TryGetProperty("type", out var t) ? t.GetString() : null;

        if (res.TryGetProperty("value", out var value))
        {
            var text = value.ValueKind switch
            {
                JsonValueKind.String => value.GetString(),
                JsonValueKind.Null => "null",
                _ => value.GetRawText(),
            };
            return (text, type ?? value.ValueKind.ToString().ToLowerInvariant());
        }

        if (res.TryGetProperty("description", out var description)) return (description.GetString(), type ?? "object");
        if (res.TryGetProperty("unserializableValue", out var raw)) return (raw.GetString(), type ?? "number");
        return (null, type ?? "undefined");
    }

    private async Task TryGet(string path)
    {
        try { await Http.GetStringAsync(path); }
        catch (Exception ex) when (ex is HttpRequestException or TaskCanceledException) { }
    }
    public async Task<object> StatusAsync(CancellationToken ct)
    {
        object? page = null;
        if (Alive)
        {
            try
            {
                page = new
                {
                    url = await EvaluateString("location.href", ct) ?? "",
                    title = await EvaluateString("document.title", ct) ?? "",
                };
            }
            catch (OpException) { }
        }

        return new
        {
            running = Alive,
            attached = Attached,
            endpoint = Endpoint,
            exe = Exe,
            pid = Pid,
            port = Port,
            profile = Profile,
            headless = Headless,
            targetId = _targetId,
            // 浏览器能不能跑取决于这个：Low 下 Edge/Chrome 起得来但页面是死的。
            integrity = Integrity.Detail(),
            @refs = _refs.Count,
            page,
        };
    }

    public async Task<object> CloseAsync(CancellationToken ct)
    {
        // 附着模式：只断开调试连接。用户的浏览器不是我们起的，绝不替用户关窗口。
        if (Attached)
        {
            await DropCdpAsync();
            return new
            {
                closed = false,
                detached = true,
                endpoint = Endpoint,
                hint = "附着模式只断开调试连接，你自己的浏览器还开着；要关它请自己关那个窗口。",
            };
        }

        var pid = Pid;
        if (_cdp is not null)
        {
            try { await _cdp.SendAsync("Browser.close", null, 5000, ct); }
            catch (OpException) { Kill(); }
        }
        else
        {
            Kill();
        }

        if (_proc is { HasExited: false })
        {
            try { _proc.WaitForExit(5000); } catch { }
            if (!_proc.HasExited) Kill();
        }

        return new { closed = true, pid };
    }

    private void Kill()
    {
        try
        {
            if (_proc is { HasExited: false }) _proc.Kill(entireProcessTree: true);
        }
        catch
        {
            // 已经退了
        }
    }

    // ---- CDP 小工具 -------------------------------------------------------

    private SnapshotNode ResolveRef(string reference)
    {
        var key = reference.Trim();
        if (!key.StartsWith('e') && !key.StartsWith('E')) key = BrowserSpec.RefName(int.TryParse(key, out var n) ? n : -1);
        if (_refs.TryGetValue(key, out var node)) return node;

        var hint = _refs.Count == 0
            ? "现在还没有快照：先调 browser.snapshot 拿 ref。"
            : $"当前快照里只有 {_refs.Count} 个 ref（e1–e{BrowserSpec.RefName(_refs.Count)[1..]}），页面变了就重新拍一次。";
        throw new OpException($"browser：快照里没有 ref {reference}。{hint}");
    }

    private async Task<string> ResolveObjectId(int backendId, int timeoutMs, CancellationToken ct)
    {
        var result = await Cdp.SendAsync("DOM.resolveNode",
            new { backendNodeId = backendId, objectGroup = "hta" }, timeoutMs, ct);
        if (result.TryGetProperty("object", out var obj) && obj.TryGetProperty("objectId", out var id))
            return id.GetString() ?? throw new OpException("browser：DOM.resolveNode 没给出 objectId");

        throw new OpException("browser：这个 ref 对应的节点已经不在了（页面变了？重新拍快照）");
    }

    private async Task<object?> Call(string objectId, string function, int timeoutMs, CancellationToken ct,
        params string[] arguments)
    {
        var args = arguments.Select(a => JsonNode.Parse(JsonSerializer.Serialize(new { value = a }))).ToArray();
        var result = await Cdp.SendAsync("Runtime.callFunctionOn", new
        {
            objectId,
            functionDeclaration = function,
            arguments = args,
            returnByValue = true,
            awaitPromise = true,
        }, timeoutMs, ct);

        if (result.TryGetProperty("exceptionDetails", out var ex))
            throw new OpException($"browser：页面上执行脚本报错：{ex.GetRawText()}");

        if (!result.TryGetProperty("result", out var res) || !res.TryGetProperty("value", out var value))
            return null;

        return value.ValueKind switch
        {
            JsonValueKind.String => value.GetString(),
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.Number => value.GetDouble(),
            JsonValueKind.Null or JsonValueKind.Undefined => null,
            _ => value.GetRawText(),
        };
    }

    private async Task<string?> EvaluateString(string expression, CancellationToken ct, int timeoutMs = 15_000)
    {
        var result = await Cdp.SendAsync("Runtime.evaluate", new
        {
            expression,
            returnByValue = true,
            awaitPromise = true,
        }, timeoutMs, ct);

        if (!result.TryGetProperty("result", out var res)) return null;
        if (!res.TryGetProperty("value", out var value)) return null;
        return value.ValueKind == JsonValueKind.String ? value.GetString() : value.ToString();
    }

    public async ValueTask DisposeAsync()
    {
        try
        {
            if (_proc is { HasExited: false })
            {
                if (_cdp is not null && _cdp.Alive)
                {
                    try { await _cdp.SendAsync("Browser.close", null, 3000, CancellationToken.None); }
                    catch { Kill(); }
                }
                else
                {
                    Kill();
                }

                try { _proc.WaitForExit(3000); } catch { }
                if (!_proc.HasExited) Kill();
            }
        }
        finally
        {
            if (_cdp is not null) await _cdp.DisposeAsync();
            _cdp = null;
            _proc?.Dispose();
            _proc = null;
        }
    }
}