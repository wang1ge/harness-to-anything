using Hta.Core;

namespace Hta.Tests;

/// <summary>内存版适配器：让内核逻辑（授权、expect、批量语义）脱离 Excel 也能测。</summary>
internal sealed class FakeAdapter : IAppAdapter
{
    public FakeAdapter(string packJson = DefaultPack)
    {
        Pack = CapabilityPack.Parse(packJson);
    }

    public const string DefaultPack = """
    {
      // 测试用能力包
      "app": "fake",
      "title": "Fake App",
      "transport": "uia",
      "ops": {
        "read":   { "tier": "read",   "layer": "L0", "desc": "读" },
        "write":  { "tier": "mutate", "layer": "L0", "desc": "写" },
        "wipe":   { "tier": "destructive", "layer": "L0", "desc": "清空" },
        "visual": { "tier": "read",   "layer": "L1", "desc": "看" },
        "boom":   { "tier": "read",   "layer": "L0", "desc": "总是失败" },
        "matrix": { "tier": "read",   "layer": "L0", "desc": "返回矩阵，测变量下标引用" },
        "big":    { "tier": "read",   "layer": "L0", "desc": "返回一大坨文本，测大结果落盘" },
        "argfail": { "tier": "read",  "layer": "L0", "desc": "参数故意错",
                     "params": { "path": "目标路径", "range": "区域" } }
      }
    }
    """;

    public string Name => "fake";
    public string Layer => "L0";
    public CapabilityPack Pack { get; }

    public int Calls { get; private set; }
    public int Warms { get; private set; }
    public bool ThrowOnPrewarm { get; init; }
    public string? LastOp { get; private set; }
    public Args LastArgs { get; private set; }
    public object? Cell { get; set; }
    /// <summary>下一次执行假装是"宿主断了、重建后重放"拿到的结果。</summary>
    public bool RecoverNext { get; set; }

    /// <summary>最近一次 op / 收尾跑在哪条线程上（测进程内 STA 派发用）。</summary>
    public int LastThreadId { get; private set; }
    public int LastEndRunThreadId { get; private set; }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        Calls++;
        LastOp = op;
        LastArgs = args;
        LastThreadId = Environment.CurrentManagedThreadId;

        if (op == "boom") throw new OpException("故意失败");
        if (op == "argfail") throw new OpException("缺少参数 pth");
        if (op == "big")
            return Task.FromResult(OpOutcome.Of(new { text = new string('x', 8000) }, diff: "big"));
        if (op == "matrix")
            return Task.FromResult(OpOutcome.Of(new { name = "m", rows = new[] { new[] { 1, 2 }, new[] { 3, 4 } } }, diff: "matrix"));
        var recovered = RecoverNext;
        RecoverNext = false;
        return Task.FromResult(new OpOutcome { Data = new { op, echo = args.Str("v") }, Diff = $"{op} 完成", Recovered = recovered });
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        kind == "cell" ? Task.FromResult(Cell) : throw new OpException($"不支持 {kind}");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
        Task.FromResult<IReadOnlyList<string>>(new[] { "fake-window" });

    public void Prewarm()
    {
        Warms++;
        if (ThrowOnPrewarm) throw new InvalidOperationException("预热故意失败");
    }

    /// <summary>被回收的次数：--keep-open 应该不碰它。</summary>
    public int Disposals { get; private set; }

    public int EndRuns { get; private set; }

    public void EndOfRun(bool keepOpen)
    {
        EndRuns++;
        LastEndRunThreadId = Environment.CurrentManagedThreadId;
    }

    public ValueTask DisposeAsync()
    {
        Disposals++;
        return ValueTask.CompletedTask;
    }
}