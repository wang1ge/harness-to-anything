using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>宿主发给应用包宿主进程的一行请求。</summary>
public sealed class WorkerRequest
{
    public string Cmd { get; set; } = "";
    public string? Op { get; set; }
    public string? Kind { get; set; }
    public JsonElement? Args { get; set; }

    /// <summary>cmd=endrun 用：调用方说了"别关"（--keep-open），适配器只清归属、不关窗口。</summary>
    public bool KeepOpen { get; set; }
}

/// <summary>应用包宿主进程回给宿主的一行应答。</summary>
public sealed class WorkerReply
{
    public bool Ok { get; set; }
    public string? Error { get; set; }
    public JsonElement? Data { get; set; }
    public string? Diff { get; set; }
    public string? Name { get; set; }
    public string? Layer { get; set; }
    public CapabilityPack? Pack { get; set; }
    public List<string>? Targets { get; set; }
}

/// <summary>
/// 把一个应用包放进独立进程：宿主只保留清单和 op 名，
/// 真正的 dll、COM 对象、UIA 树都只活在这个进程里。
/// 进程死掉只影响它自己；下次调用自动重启。
/// </summary>
public sealed class WorkerAdapter : IAppAdapter
{
    private readonly InstalledApp _app;
    private readonly string _appsDir;
    private readonly object _gate = new();
    private readonly Queue<string> _stderr = new();

    private Process? _proc;
    private StrictChild? _strict;
    private StreamWriter? _stdin;
    private StreamReader? _stdout;
    private CapabilityPack? _pack;
    private string _layer;

    public WorkerAdapter(InstalledApp app, string appsDir)
    {
        _app = app;
        _appsDir = appsDir;
        _layer = string.IsNullOrWhiteSpace(app.Manifest.Layer) ? "L0" : app.Manifest.Layer;

        var packFile = Path.Combine(app.Directory, string.IsNullOrWhiteSpace(app.Manifest.Pack) ? "pack.json" : app.Manifest.Pack!);
        if (File.Exists(packFile))
        {
            try { _pack = CapabilityPack.LoadFile(packFile); }
            catch (OpException) { /* 包里的能力包坏了不影响执行，运行时用宿主报回来的那份 */ }
        }
    }

    public string Name => _app.Id;

    public string Layer => _layer;

    public CapabilityPack Pack => _pack ??= new CapabilityPack
    {
        App = _app.Id,
        Title = _app.Manifest.Name,
        Transport = "package",
        Version = _app.Manifest.Version,
    };

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        var request = new WorkerRequest { Cmd = "op", Op = op, Args = args.Root };
        var retried = false;
        WorkerReply reply;
        try
        {
            reply = Call(request);
        }
        catch (OpException ex) when (IsTransportFailure(ex))
        {
            // 宿主进程断了（Excel/Word 崩了、被用户关了、stdio 断了）：Call 已经把管道收干净，
            // 这里重起一个宿主、把**同一个请求**原样再跑一次。只重放一次，业务错误不重试。
            TraceLine($"{_app.Id}.{op} 的宿主进程断了，重起宿主后重放一次：{ex.InnerException?.Message ?? ex.Message}");
            retried = true;
            reply = Call(request);
        }
        return Task.FromResult(new OpOutcome { Data = reply.Data, Diff = retried ? Combine(reply.Diff, "重连后重放") : reply.Diff, Recovered = retried });
    }

    private static string? Combine(string? diff, string note) =>
        string.IsNullOrWhiteSpace(diff) ? note : $"{diff}（{note}）";

    /// <summary>
    /// 只认"管道/进程断了"这类传输层失败：宿主已经回答过的业务失败（<c>reply.Ok=false</c>）不重试——
    /// 参数错、对象模型不认，重跑一次还是同样的错。
    /// </summary>
    public static bool IsTransportFailure(Exception ex)
    {
        for (var current = ex; current is not null; current = current.InnerException)
        {
            if (current is IOException or ObjectDisposedException or InvalidOperationException or System.ComponentModel.Win32Exception)
                return true;
        }
        return ex.Message.Contains("宿主进程调用失败", StringComparison.Ordinal)
               || ex.Message.Contains("宿主进程没有起来", StringComparison.Ordinal)
               || ex.Message.StartsWith("宿主没有回话", StringComparison.Ordinal);
    }

    private void TraceLine(string message)
    {
        if (TraceWanted) Console.Error.WriteLine($"[{_app.Id}] {message}");
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct)
    {
        var reply = Call(new WorkerRequest { Cmd = "probe", Kind = kind, Args = args.Root });
        return Task.FromResult<object?>(reply.Data);
    }

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var reply = Call(new WorkerRequest { Cmd = "targets" });
        return Task.FromResult<IReadOnlyList<string>>(reply.Targets ?? new List<string>());
    }

    public void Prewarm()
    {
        // 预热会拉起进程，但 `hta apps` 也会调这里；不主动起进程，等第一次真调用。
    }

    public Task WarmUpAsync()
    {
        Call(new WorkerRequest { Cmd = "warm" });
        return Task.CompletedTask;
    }

    public void SetTrace(Action<string>? sink)
    {
        // 诊断输出走子进程的 stderr，暂不转发给宿主回调。
    }

    /// <summary>
    /// 每个请求结束时把"收尾"送进子进程：关掉它自己拉起的窗口/文档。
    /// </summary>
    /// <remarks>
    /// 子进程是常驻的（复用一个实例才快），它的 DisposeAsync 只在 bye 时跑；不单独发这条命令，
    /// 每一次请求自己拉起的东西都会留在桌面上，直到守护进程被关掉。
    /// </remarks>
    public void EndOfRun(bool keepOpen)
    {
        lock (_gate)
        {
            if (_proc is not { HasExited: false }) return;   // 子进程已经没了：没有东西要收
        }

        try { Call(new WorkerRequest { Cmd = "endrun", KeepOpen = keepOpen }); }
        catch { /* 收尾失败不该让请求失败；下次真正拉开时窗口会按"已有的"复用 */ }
    }

    public ValueTask DisposeAsync()
    {
        lock (_gate)
        {
            try { _stdin?.WriteLine(Wire.Serialize(new WorkerRequest { Cmd = "bye" })); } catch { }
            try
            {
                if (_proc is { HasExited: false } && !_proc.WaitForExit(400)) _proc.Kill(entireProcessTree: true);
            }
            catch { }
            Close();
        }
        return ValueTask.CompletedTask;
    }

    private WorkerReply Call(WorkerRequest request)
    {
        lock (_gate)
        {
            try
            {
                if (!StartLocked()) throw new OpException(DeadHint());
                _stdin!.WriteLine(Wire.Serialize(request));
                var reply = ReadReply();
                if (!reply.Ok) throw new OpException(reply.Error ?? $"{_app.Id} 宿主返回了失败但没有错误信息");

                if (reply.Name is { Length: > 0 } name && !string.Equals(name, _app.Id, StringComparison.OrdinalIgnoreCase))
                    throw new OpException($"应用包 {_app.Id} 的宿主自称 {name}，清单和实现对不上");
                if (reply.Pack is not null) _pack = reply.Pack;
                if (reply.Layer is { Length: > 0 } layer) _layer = layer;
                return reply;
            }
            catch (OpException) { throw; }
            catch (Exception ex)
            {
                Close();
                throw new OpException($"{_app.Id} 的宿主进程调用失败：{ex.Message}", ex);
            }
        }
    }

    private bool StartLocked()
    {
        if (_proc is { HasExited: false }) return true;
        Close();

        var exe = Environment.ProcessPath;
        if (string.IsNullOrWhiteSpace(exe))
            throw new OpException($"找不到 hta 可执行文件，无法为 {_app.Id} 启动宿主进程");

        if (_app.Manifest.IsStrict)
        {
            StartStrictLocked(exe);
        }
        else
        {
            StartNormalLocked(exe);
        }

        var hello = ReadReply();
        if (!hello.Ok) throw new OpException(hello.Error ?? "宿主没有完成握手");
        if (hello.Pack is not null) _pack = hello.Pack;
        if (hello.Layer is { Length: > 0 } layer) _layer = layer;
        return true;
    }

    /// <summary>strict 档：Low IL + 去特权令牌 + Job Object；环境变量不能单独设，改用 --apps 参数。</summary>
    private void StartStrictLocked(string exe)
    {
        try
        {
            _strict = StrictProcess.Start(exe, new[] { "--app-host", _app.Id, "--apps", _appsDir });
        }
        catch (OpException ex)
        {
            throw new OpException($"应用包 {_app.Id} 声明了 sandbox=strict，但起不来：{ex.Message}", ex);
        }

        _proc = _strict.Process;
        _stdin = _strict.Stdin;
        _stdout = _strict.Stdout;
        if (_strict.Note.Length > 0)
        {
            lock (_gate) _stderr.Enqueue("[strict] " + _strict.Note);
        }
        var stderr = _strict.Stderr;
        _ = Task.Run(async () =>
        {
            try
            {
                while (await stderr.ReadLineAsync().ConfigureAwait(false) is { } line)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    lock (_gate)
                    {
                        _stderr.Enqueue(line);
                        while (_stderr.Count > 20) _stderr.Dequeue();
                    }
                }
            }
            catch
            {
                // 进程结束/流被关掉：忽略，错误信息由 DeadHint 汇总
            }
        });
    }

    private void StartNormalLocked(string exe)
    {
        var psi = new ProcessStartInfo(exe)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8,
            StandardInputEncoding = new UTF8Encoding(false),
        };
        psi.ArgumentList.Add("--app-host");
        psi.ArgumentList.Add(_app.Id);
        psi.Environment["HTA_APPS"] = _appsDir;
        psi.Environment["HTA_WORKER"] = "1";

        try
        {
            _proc = Process.Start(psi) ?? throw new OpException("进程没起来");
        }
        catch (Exception ex)
        {
            throw new OpException($"启动 {_app.Id} 宿主进程失败：{ex.Message}", ex);
        }

        _proc.ErrorDataReceived += (_, e) =>
        {
            if (string.IsNullOrWhiteSpace(e.Data)) return;
            lock (_gate)
            {
                _stderr.Enqueue(e.Data!);
                while (_stderr.Count > 20) _stderr.Dequeue();
            }

            // HTA_TRACE=1 时把子进程的 trace 转发到父进程：适配器是 out-of-proc 跑的，
            // 不转发的话基准（走 app 宿主）永远看不到 Excel 附着/受保护视图那些行，
            // 只有 HTA_APP_INPROC=1 才能看到——排查时就容易误判成"没发生"。
            // 行首的 "[包名] " 由工作进程自己加，这里原样转出去。
            if (TraceWanted) Console.Error.WriteLine(e.Data);
        };
        _proc.BeginErrorReadLine();

        _stdin = new StreamWriter(_proc.StandardInput.BaseStream, new UTF8Encoding(false)) { AutoFlush = true };
        _stdout = new StreamReader(_proc.StandardOutput.BaseStream, new UTF8Encoding(false));
    }

    private WorkerReply ReadReply()
    {
        while (true)
        {
            var line = _stdout!.ReadLine();
            if (line is null) throw new OpException(DeadHint());

            line = line.Trim();
            if (line.Length == 0) continue;

            try
            {
                var reply = JsonSerializer.Deserialize<WorkerReply>(line, Wire.Json);
                if (reply is not null) return reply;
            }
            catch (JsonException)
            {
                // 适配器自己往 stdout 打了东西：记下来，继续找下一行
                lock (_gate)
                {
                    _stderr.Enqueue("stdout: " + line);
                    while (_stderr.Count > 20) _stderr.Dequeue();
                }
            }
        }
    }

    /// <summary>父进程要不要把子进程的 trace 打出来（HTA_TRACE 非空即开，和 CLI 的判定一致）。</summary>
    private static bool TraceWanted =>
        Environment.GetEnvironmentVariable("HTA_TRACE") is { Length: > 0 };

    private string DeadHint()
    {
        var tail = string.Join(" | ", _stderr.TakeLast(3));
        var code = _proc is { HasExited: true } p ? $"（exit {p.ExitCode}）" : "";
        return $"{_app.Id} 的宿主进程已退出{code}，下次调用会自动重启。" +
               (tail.Length > 0 ? $" stderr：{tail}" : "");
    }

    private void Close()
    {
        try { _stdin?.Dispose(); } catch { }
        try { _stdout?.Dispose(); } catch { }
        try { _strict?.Dispose(); } catch { }
        try { _proc?.Dispose(); } catch { }
        _strict = null;
        _stdin = null;
        _stdout = null;
        _proc = null;
    }
}