using System.Globalization;
using Hta.Core;

namespace Hta.Browser;

/// <summary>
/// 浏览器通道（<c>transport: "cdp"</c>）：用 Edge / Chrome 自带的 DevTools 协议驱动一个
/// **独立的 profile**。不碰用户正在用的浏览器窗口，也不需要任何桌面焦点——它能跑的前提是
/// 进程完整性至少是 Medium（Low 下 Chrome 自己的沙箱起不来）。
/// </summary>
public sealed class BrowserAdapter : IAppAdapter
{
    private readonly SemaphoreSlim _gate = new(1, 1);
    private BrowserSession? _session;
    private LaunchOptions _defaults = new();
    private Action<string>? _trace;

    public string Name => "browser";
    public CapabilityPack Pack { get; }
    public string Layer => "L0";

    /// <summary>HTA_TRACE=1 时宿主会把 stderr 接过来；连接问题基本只能靠它看清。</summary>
    public void SetTrace(Action<string>? sink)
    {
        _trace = sink;
        if (_session is not null) _session.Trace = sink;
    }

    public BrowserAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
        var defaults = new LaunchOptions
        {
            Profile = DefaultProfile,
            Url = "about:blank",
        };

        // 构造时就试着找出浏览器：这样只调 navigate（不先 launch）也能自动启动。
        // 找不到不在这里报错——status/help 不需要浏览器，真启动时才提示。
        try { _defaults = WithExe(defaults); }
        catch (OpException) { _defaults = defaults; }
    }

    /// <summary>补上没显式指定的浏览器可执行文件；一个都没找到时抛带指引的错。</summary>
    private static LaunchOptions WithExe(LaunchOptions options)
        => string.IsNullOrWhiteSpace(options.Exe)
            ? options with { Exe = BrowserSpec.ResolveExe(null, File.Exists) }
            : options;

    private static string DefaultProfile => Path.Combine(HtaPaths.Root, "browser", "profile");

    private static string LoadPackJson()
    {
        using var stream = typeof(BrowserAdapter).Assembly.GetManifestResourceStream("Hta.Browser.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Browser.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public async Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();

        await _gate.WaitAsync(ct);
        try
        {
            return op switch
            {
                "launch" => await LaunchAsync(args, ct),
                "status" => await StatusAsync(ct),
                "navigate" => await NavigateAsync(args, ct),
                "snapshot" => await SnapshotAsync(args, ct),
                "click" => await ClickAsync(args, ct),
                "fill" => await FillAsync(args, ct),
                "select" => await SelectAsync(args, ct),
                "text" => await TextAsync(args, ct),
                "close" => await CloseAsync(ct),
                "eval" => await EvalAsync(args, ct),
                "pages" => await PagesAsync(ct),
                "new_page" => await NewPageAsync(args, ct),
                "switch_page" => await SwitchPageAsync(args, ct),
                "close_page" => await ClosePageAsync(args, ct),
                "upload" => await UploadAsync(args, ct),
                "download" => await DownloadAsync(args, ct),
                "attach" => await AttachAsync(args, ct),
                _ => throw new OpException($"browser 适配器没有 op {op}"),
            };
        }
        finally
        {
            _gate.Release();
        }
    }

    private int TimeoutOf(Args args) => Math.Clamp(args.Int("timeout", 20_000), 1000, 120_000);


    private async Task<OpOutcome> LaunchAsync(Args args, CancellationToken ct)
    {
        var options = new LaunchOptions
        {
            Exe = BrowserSpec.ResolveExe(args.Str("exe"), File.Exists),
            Port = Math.Clamp(args.Int("port", 0), 0, 65535),
            Profile = string.IsNullOrWhiteSpace(args.Str("profile"))
                ? DefaultProfile
                : Path.GetFullPath(HtaPaths.Expand(args.Str("profile")!)),
            Headless = args.Bool("headless"),
            UserAgent = args.Str("ua") ?? "",
            Url = BrowserSpec.NormalizeUrl(args.Str("url") ?? "about:blank"),
            Width = Math.Clamp(args.Int("width", 1280), 320, 7680),
            Height = Math.Clamp(args.Int("height", 900), 240, 4320),
        };

        if (_session is { Alive: true } && string.Equals(_session.Profile, options.Profile, StringComparison.OrdinalIgnoreCase))
            return OpOutcome.Of(await _session.StatusAsync(ct), "浏览器已经在跑了，复用这个会话");

        if (_session is not null)
        {
            await _session.DisposeAsync();
            _session = null;
        }

        _defaults = options;
        _session = await BrowserSession.LaunchAsync(options, TimeoutOf(args), _trace, ct);
        _session.Trace = _trace;

        var status = await _session.StatusAsync(ct);
        return OpOutcome.Of(status, $"启动了 {Path.GetFileName(options.Exe)}（端口 {_session.Port}）");
    }

    private async Task<OpOutcome> StatusAsync(CancellationToken ct)
    {
        if (_session is null)
        {
            return OpOutcome.Of(new
            {
                running = false,
                profile = _defaults.Profile,
                exe = _defaults.Exe,
                hint = "还没有启动过浏览器：先调 browser.navigate（会自动启动）或 browser.launch",
            });
        }

        return OpOutcome.Of(await _session.StatusAsync(ct));
    }

    private async Task<BrowserSession> RequireAsync(Args args, CancellationToken ct)
    {
        if (_session is { Alive: true }) return _session;

        if (_session is not null)
        {
            await _session.DisposeAsync();
            _session = null;
        }

        var url = args.Str("url") is { Length: > 0 } raw ? BrowserSpec.NormalizeUrl(raw) : _defaults.Url;
        var options = WithExe(_defaults with { Url = url });
        _defaults = options;
        _session = await BrowserSession.LaunchAsync(options, TimeoutOf(args), _trace, ct);
        _session.Trace = _trace;
        return _session;
    }

    private async Task<OpOutcome> NavigateAsync(Args args, CancellationToken ct)
    {
        var url = BrowserSpec.NormalizeUrl(args.StrReq("url"));
        var session = await RequireAsync(args, ct);
        var data = await session.NavigateAsync(url, TimeoutOf(args), ct);
        return OpOutcome.Of(data, $"导航到 {url}");
    }

    private async Task<OpOutcome> SnapshotAsync(Args args, CancellationToken ct)
    {
        var session = await RequireAsync(args, ct);
        var max = Math.Clamp(args.Int("max", 200), 1, 2000);
        var data = await session.SnapshotAsync(max, args.Bool("all"), TimeoutOf(args), ct);
        return OpOutcome.Of(data);
    }

    private async Task<OpOutcome> ClickAsync(Args args, CancellationToken ct)
    {
        var reference = args.Str("ref");
        var selector = args.Str("selector");
        var session = await RequireAsync(args, ct);
        var data = await session.ClickAsync(reference, selector, TimeoutOf(args), ct);
        return OpOutcome.Of(data, $"点了 {reference ?? selector}");
    }

    private async Task<OpOutcome> FillAsync(Args args, CancellationToken ct)
    {
        var reference = args.Str("ref");
        var selector = args.Str("selector");
        var text = args.Str("text") ?? args.Str("value") ?? "";
        var session = await RequireAsync(args, ct);
        var data = await session.FillAsync(reference, selector, text, TimeoutOf(args), ct);
        return OpOutcome.Of(data, $"填了 {reference ?? selector}（{text.Length} 字）");
    }

    private async Task<OpOutcome> SelectAsync(Args args, CancellationToken ct)
    {
        var reference = args.Str("ref");
        var selector = args.Str("selector");
        var value = args.StrReq("value");
        var session = await RequireAsync(args, ct);
        var data = await session.SelectAsync(reference, selector, value, TimeoutOf(args), ct);
        return OpOutcome.Of(data, $"选了 {reference ?? selector} = {value}");
    }

    private async Task<OpOutcome> TextAsync(Args args, CancellationToken ct)
    {
        var session = await RequireAsync(args, ct);
        var max = Math.Clamp(args.Int("max", 20_000), 100, 200_000);
        var contains = args.Str("contains");
        return OpOutcome.Of(await session.TextAsync(max, contains, ct));
    }

    private async Task<OpOutcome> CloseAsync(CancellationToken ct)
    {
        if (_session is null) return OpOutcome.Of(new { closed = false, reason = "没有在跑的浏览器会话" });

        var data = await _session.CloseAsync(ct);
        await _session.DisposeAsync();
        _session = null;
        return OpOutcome.Of(data, "关掉了浏览器");
    }

    private async Task<OpOutcome> EvalAsync(Args args, CancellationToken ct)
    {
        var expression = args.StrReq("expression");
        var max = Math.Clamp(args.Int("max", 20_000), 100, 2_000_000);
        var session = await RequireAsync(args, ct);
        var data = await session.EvalAsync(expression, max, TimeoutOf(args), ct);
        return OpOutcome.Of(data, "页面里执行了脚本（返回值见 value）");
    }

    private Task<BrowserSession> LiveAsync(string op)
        => _session is { Alive: true } session
            ? Task.FromResult(session)
            : throw new OpException($"browser.{op}：现在没有在跑的浏览器会话。先 browser.launch，或用 browser.attach 附着到一个开着调试端口的浏览器。");

    private async Task<OpOutcome> PagesAsync(CancellationToken ct)
    {
        var session = await LiveAsync("pages");
        return OpOutcome.Of(await session.PagesAsync(ct));
    }

    private async Task<OpOutcome> NewPageAsync(Args args, CancellationToken ct)
    {
        var session = await RequireAsync(args, ct);
        var url = args.Str("url");
        var data = await session.NewPageAsync(url, TimeoutOf(args), ct);
        return OpOutcome.Of(data, "开了新标签，并切到它");
    }

    private async Task<OpOutcome> SwitchPageAsync(Args args, CancellationToken ct)
    {
        var session = await LiveAsync("switch_page");
        var page = args.Str("page");
        var data = await session.SwitchPageAsync(page, TimeoutOf(args), ct);
        return OpOutcome.Of(data, "切了标签");
    }

    private async Task<OpOutcome> ClosePageAsync(Args args, CancellationToken ct)
    {
        var session = await LiveAsync("close_page");
        var page = args.Str("page");
        var data = await session.ClosePageAsync(page, TimeoutOf(args), ct);
        return OpOutcome.Of(data, "关了一个标签");
    }

    private async Task<OpOutcome> UploadAsync(Args args, CancellationToken ct)
    {
        var reference = args.StrReq("ref");
        var files = BrowserSpec.FileList(args.Raw("files"));
        if (files.Count == 0 && args.Str("file") is { Length: > 0 } one) files = new[] { one };
        if (files.Count == 0)
            throw new OpException("browser.upload：files 要写成一个路径或路径数组（比如 [\"C:\\\\data\\\\a.csv\"]）");

        var session = await LiveAsync("upload");
        var data = await session.UploadAsync(reference, files, TimeoutOf(args), ct);
        return OpOutcome.Of(data, $"往 {reference} 填了 {files.Count} 个文件");
    }

    private async Task<OpOutcome> DownloadAsync(Args args, CancellationToken ct)
    {
        var session = await LiveAsync("download");
        var dir = args.Str("path");
        var reference = args.Str("ref");
        var selector = args.Str("selector");
        var url = args.Str("url") is { Length: > 0 } raw ? BrowserSpec.NormalizeUrl(raw) : null;
        var limit = (long)Math.Max(0, args.Int("limit", 0));
        var wait = Math.Clamp(args.Int("wait", 500), 200, 60_000);
        var data = await session.DownloadAsync(dir, reference, selector, url, TimeoutOf(args), limit, wait, ct);
        return OpOutcome.Of(data, "等到文件落盘了");
    }

    private async Task<OpOutcome> AttachAsync(Args args, CancellationToken ct)
    {
        var endpoint = args.Str("endpoint");
        if (string.IsNullOrWhiteSpace(endpoint))
        {
            var port = Math.Clamp(args.Int("port", 0), 0, 65535);
            endpoint = port > 0 ? port.ToString(CultureInfo.InvariantCulture) : null;
        }

        if (_session is { Alive: true }) await CloseAsync(ct);

        _session = await BrowserSession.AttachAsync(endpoint ?? "", TimeoutOf(args), _trace, ct);
        _session.Trace = _trace;
        return OpOutcome.Of(await _session.StatusAsync(ct), "附着到你自己的浏览器了（close 只断开，不关它）");
    }
    public async Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct)
    {
        if (_session is not { Alive: true }) throw new OpException("browser：还没有在跑的浏览器，先 navigate");

        return kind switch
        {
            "text" => await _session.TextAsync(Math.Clamp(args.Int("max", 20_000), 100, 200_000), null, ct),
            "url" => await _session.StatusAsync(ct),
            _ => throw new OpException($"browser 不支持 probe \"{kind}\"（支持 text / url）"),
        };
    }

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        if (_session is null) return Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>());
        return Task.FromResult<IReadOnlyList<string>>(new[] { $"{_session.Exe} :{_session.Port}" });
    }

    public async ValueTask DisposeAsync()
    {
        if (_session is not null)
        {
            await _session.DisposeAsync();
            _session = null;
        }

        _gate.Dispose();
    }
}