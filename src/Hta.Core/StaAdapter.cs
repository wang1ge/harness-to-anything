namespace Hta.Core;

/// <summary>
/// 把每个 op 都排到同一条 STA 线程上执行的装饰器，只用于进程内调试模式（<c>HTA_APP_INPROC=1</c>）。
///
/// 默认架构是「一个应用一个宿主进程」（<see cref="WorkerAdapter"/>），COM 亲和天然成立：
/// 宿主进程的主线程从头到尾是同一条，op 之间不会换线程。但调试时把包加载进 CLI 进程，
/// 引擎跑在调用方线程（MTA）上，Excel/Word/PPT 的 RCW 在这种线程上创建或使用都不稳。
///
/// 为什么是「每个 op 各派发一次」而不是「整批派发一次」：op 内部如果有真正的 await
/// （现在只有 <c>export_pdf</c> 走 LibreOffice），续体会落到线程池（适配器里都是
/// <c>ConfigureAwait(false)</c>），整批派发就只能保证第一步在 STA 上。
/// 每个 op 重新排队一次，后面那些 COM op 就都回到同一条线程。
/// </summary>
public sealed class StaAdapter : IAppAdapter, IDiscoverable
{
    private readonly IAppAdapter _inner;
    private readonly StaDispatcher _sta;

    public StaAdapter(IAppAdapter inner, StaDispatcher sta)
    {
        _inner = inner;
        _sta = sta;
    }

    public string Name => _inner.Name;

    public CapabilityPack Pack => _inner.Pack;

    public string Layer => _inner.Layer;

    /// <summary>对象模型检索：包本身没目录就照实拒绝，和外面 <see cref="GatedAdapter"/> 的措辞保持一致。</summary>
    public DiscoverResult Discover(string query, int limit) =>
        _inner is IDiscoverable discoverable
            ? discoverable.Discover(query, limit)
            : throw new OpException($"{Name} 还没有对象模型目录");

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct) =>
        Task.FromResult(Hop(() => _inner.ExecuteAsync(op, args, ct).GetAwaiter().GetResult()));

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        Task.FromResult(Hop(() => _inner.ProbeAsync(kind, args, ct).GetAwaiter().GetResult()));

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
        Task.FromResult(Hop(() => _inner.ListTargetsAsync(ct).GetAwaiter().GetResult()));

    public void Prewarm() => Hop<object?>(() => { _inner.Prewarm(); return null; });

    public Task WarmUpAsync()
    {
        Hop<object?>(() => { _inner.WarmUpAsync().GetAwaiter().GetResult(); return null; });
        return Task.CompletedTask;
    }

    /// <summary>trace 只是回调注册，不碰 COM，不排队。</summary>
    public void SetTrace(Action<string>? sink) => _inner.SetTrace(sink);

    public void EndOfRun(bool keepOpen) => Hop<object?>(() => { _inner.EndOfRun(keepOpen); return null; });

    public ValueTask DisposeAsync()
    {
        Hop<object?>(() => { _inner.DisposeAsync().AsTask().GetAwaiter().GetResult(); return null; });
        return ValueTask.CompletedTask;
    }

    /// <summary>已经在这条 STA 线程上就直接跑：否则排队后自己等自己会死锁。</summary>
    private T Hop<T>(Func<T> work) =>
        Environment.CurrentManagedThreadId == _sta.ThreadId ? work() : _sta.Run(work);
}
