using System.Diagnostics;
using System.Text;
using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 用户隔离跑 op 的传输层：宿主把请求写成队列文件，SYSTEM 守护进程以隔离用户执行，
/// 结果由守护进程写回同目录的应答文件。没有命名管道，MVP 只需要一个可写的交换目录。
/// </summary>
public static class IsolatedQueue
{
    public static string Dir
    {
        get
        {
            var custom = Environment.GetEnvironmentVariable("HTA_QUEUE");
            return !string.IsNullOrWhiteSpace(custom)
                ? custom
                : Path.Combine(Path.GetDirectoryName(UserIsolation.Root) ?? UserIsolation.Root, "queue");
        }
    }

    public static string Request(string token) => Path.Combine(Dir, token + ".req.json");

    public static string Reply(string token) => Path.Combine(Dir, token + ".res.json");
}

/// <summary>宿主侧：把一次 op 投进队列并等应答。</summary>
public static class IsolatedRunner
{
    private static readonly JsonSerializerOptions Json = new()
    {
        PropertyNamingPolicy = null,
        DefaultIgnoreCondition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull,
    };

    public static JsonElement Run(string appId, string op, JsonElement? args, int timeoutMs = 120000)
    {
        var payload = new Dictionary<string, object?>
        {
            ["app"] = appId,
            ["op"] = op,
            ["args"] = args,
        };
        return Send(appId, payload, timeoutMs, $"op={op}");
    }

    /// <summary>探针：让守护进程把目标程序以隔离账户放进交互会话（见 <see cref="SessionProbe"/>）。</summary>
    public static JsonElement ProbeSession(string appId, string exe, string arguments, int timeoutMs = 60000)
    {
        var payload = new Dictionary<string, object?>
        {
            ["probe"] = "session",
            ["app"] = appId,
            ["exe"] = exe,
            ["args"] = arguments,
        };
        return Send(appId, payload, timeoutMs, $"probe=session exe={exe}");
    }

    private static JsonElement Send(string appId, Dictionary<string, object?> payload, int timeoutMs, string describe)
    {
        Directory.CreateDirectory(IsolatedQueue.Dir);
        var token = $"{Sanitize(appId)}-{Guid.NewGuid():N}";
        var request = IsolatedQueue.Request(token);
        var reply = IsolatedQueue.Reply(token);
        File.WriteAllText(request, JsonSerializer.Serialize(payload, Json), new UTF8Encoding(false));

        var deadline = Environment.TickCount64 + timeoutMs;
        while (Environment.TickCount64 < deadline)
        {
            if (File.Exists(reply))
            {
                string text;
                try { text = File.ReadAllText(reply); }
                catch (IOException) { Thread.Sleep(50); continue; }
                try { File.Delete(reply); } catch { }
                try { File.Delete(request); } catch { }

                using var doc = JsonDocument.Parse(text);
                var root = doc.RootElement.Clone();
                if (root.TryGetProperty("ok", out var ok) && ok.ValueKind == JsonValueKind.True)
                    return root.TryGetProperty("data", out var data) ? data : default;
                var error = root.TryGetProperty("error", out var e) ? e.GetString() : "未知错误";
                throw new OpException(error ?? "未知错误");
            }

            Thread.Sleep(40);
        }

        try { File.Delete(request); } catch { }
        throw new OpException($"隔离工作进程 {timeoutMs} ms 没有应答（app={appId} {describe}）");
    }

    private static string Sanitize(string appId)
    {
        var chars = appId.Where(c => char.IsLetterOrDigit(c) || c is '-' or '_').ToArray();
        return chars.Length == 0 ? "app" : new string(chars);
    }
}

/// <summary>宿主侧的 IAppAdapter：isolation=user 时用它，每个 op 走一次队列文件。</summary>
public sealed class IsolatedFileAdapter : IAppAdapter
{
    private readonly AppManifest _manifest;

    public IsolatedFileAdapter(AppManifest manifest, CapabilityPack pack)
    {
        _manifest = manifest;
        Pack = pack;
    }

    public string Name => _manifest.Name;

    public string Layer => _manifest.Layer;

    public CapabilityPack Pack { get; }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken cancellationToken = default)
    {
        var result = IsolatedRunner.Run(_manifest.Id, op, args.Root);
        return Task.FromResult(OpOutcome.Of(result.ValueKind == JsonValueKind.Undefined ? null : (object)result));
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken cancellationToken = default)
    {
        var result = IsolatedRunner.Run(_manifest.Id, kind, args.Root);
        return Task.FromResult<object?>(result.ValueKind == JsonValueKind.Undefined ? null : result);
    }

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken cancellationToken = default)
        => Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>());

    public Task PrewarmAsync(CancellationToken cancellationToken = default) => Task.CompletedTask;

    public Task WarmUpAsync(CancellationToken cancellationToken = default) => Task.CompletedTask;

    public void SetTrace(Action<string>? trace) { }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;
}