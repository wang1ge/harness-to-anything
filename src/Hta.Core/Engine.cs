using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace Hta.Core;

/// <summary>本机状态目录。</summary>
public static class HtaPaths
{
    private static string? _root;

    /// <summary>状态目录。设置 HTA_HOME 可改到别处（测试或便携场景）。</summary>
    public static string Root => _root ??=
        Environment.GetEnvironmentVariable("HTA_HOME") is { Length: > 0 } home
            ? Path.GetFullPath(home)
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "hta");

    public static string TokenFile => Path.Combine(Root, "token");
    public static string AuditFile => Path.Combine(Root, "audit.jsonl");
    public static string PolicyFile => Path.Combine(Root, "policy.json");
    public const string PipeName = "hta-v1";

    public static void Ensure() => Directory.CreateDirectory(Root);

    /// <summary>测试用：改过 HTA_HOME 之后叫一下，把缓存的 Root 丢掉。生产路径不该调它。</summary>
    public static void Reset() => _root = null;

    public static string Expand(string path)
    {
        if (path.StartsWith("~")) path = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), path[1..].TrimStart('\\', '/'));
        return Environment.ExpandEnvironmentVariables(path);
    }
}

/// <summary>用户侧策略。模型无权修改，只能被 CLI 参数进一步收紧。</summary>
public sealed class Policy
{
    public string MaxTier { get; set; } = "mutate";
    public List<string> DenyOps { get; set; } = new();

    /// <summary>
    /// 命名管道要不要查调用方签名：off / warn / require（见 <see cref="CallerCheck"/>）。
    /// 放进策略文件是因为它属于"这台机器允许谁驱动桌面"的立场，不是某一次 serve 的参数；
    /// <c>hta serve --caller-check</c> 可以临时覆盖。
    /// </summary>
    public string CallerCheck { get; set; } = "off";

    /// <summary>
    /// 这台机器上不许出现的能力（"谁也别用摄像头/剪贴板"这种立场，属于用户侧策略，包清单改不动它）。
    /// 名字拼错不会静默失效：<see cref="OpEngine"/> 构造时校验，加载到不认识的名字直接报错。
    /// </summary>
    public List<string> DenyCapabilities { get; set; } = new();

    /// <summary>
    /// 把上限抬到至少 tier，只抬不降。
    /// 用在「操作者在命令行显式给了授权」的地方：<c>hta run --allow-destructive</c>、
    /// <c>hta serve --allow destructive</c>。不给就保持策略文件的保守默认。
    /// </summary>
    public Policy AtLeast(string? tier)
    {
        if (string.IsNullOrWhiteSpace(tier)) return this;
        var want = Tiers.Parse(tier);
        if ((int)want > (int)Tiers.Parse(MaxTier)) MaxTier = Tiers.Name(want);
        return this;
    }

    public static Policy Load()
    {
        try
        {
            if (!File.Exists(HtaPaths.PolicyFile)) return new Policy();
            return JsonSerializer.Deserialize<Policy>(File.ReadAllText(HtaPaths.PolicyFile), Wire.Json) ?? new Policy();
        }
        catch
        {
            // 策略文件坏了就回到最保守的默认，不阻断启动
            return new Policy();
        }
    }

    /// <summary>denyCapabilities 里不认识的名字（拼错的话要立刻说出来，不能静默放行）。</summary>
    public IReadOnlyList<string> UnknownCapabilities() =>
        DenyCapabilities.Where(raw => !Capabilities.IsKnown(raw)).ToList();

    /// <summary><paramref name="need"/> 里哪些被本机策略禁了（空 = 全放行）。</summary>
    public IReadOnlyList<string> Denied(IEnumerable<string> need)
    {
        if (DenyCapabilities.Count == 0) return Array.Empty<string>();
        var banned = DenyCapabilities
            .Select(c => Capabilities.Normalize(c))
            .Where(c => c.Length > 0)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);
        return need
            .Select(c => Capabilities.Normalize(c))
            .Where(banned.Contains)
            .Distinct()
            .ToList();
    }
}

/// <summary>批量 op 执行器：授权 → 执行 → 校验 → 记录。</summary>
public sealed class OpEngine
{
    private readonly AdapterRegistry _registry;
    private readonly Policy _policy;
    private int _depth;   // exec.script 内部会用 RunAsync 跑每一步，只有最外层才做收尾

    public OpEngine(AdapterRegistry registry, Policy policy)
    {
        _registry = registry;
        _policy = policy;

        // 策略文件是用户手写的，拼错一个能力名就静默失效比直接报错更危险。
        var unknown = policy.UnknownCapabilities();
        if (unknown.Count > 0)
            throw new OpException(
                $"policy.json 的 denyCapabilities 里有不认识的能力：{string.Join("、", unknown)}；" +
                $"可用：{string.Join(" / ", Capabilities.Known)}");
    }

    public async Task<OpResponse> RunAsync(OpRequest request, CancellationToken ct)
    {
        var outer = Interlocked.Increment(ref _depth) == 1;
        try
        {
            return await RunCoreAsync(request, ct).ConfigureAwait(false);
        }
        finally
        {
            Interlocked.Decrement(ref _depth);

            // 一次请求结束（成功、失败、取消都算）：本次用过的应用自己拉起的窗口/文档收掉。
            // 用户本来就开着的实例/窗口一律不动——归属判断在各适配器里，这里只负责通知。
            // 必须只认最外层：exec.script 的每一步都是一次嵌套 RunAsync，
            // 若每层都收尾，脚本第 1 步 excel.open 打开的簿子会被立刻关掉，第 2 步就报「没有打开的工作簿」。
            if (outer && !request.Opts.DryRun)
            {
                var apps = request.Ops.Select(o => o.Op.Split('.', 2)[0]).Distinct(StringComparer.OrdinalIgnoreCase);
                _registry.EndOfRun(apps, request.Opts.KeepOpen);
            }
        }
    }

    /// <summary>op 要用的能力若被本机策略禁了，直接拒；连 dry-run 也拒（"看会做什么"不该建在已禁能力上）。</summary>
    private void CheckCapabilities(string op, OpSpec spec)
    {
        var denied = _policy.Denied(spec.Caps);
        if (denied.Count == 0) return;

        throw new OpException(
            $"op {op} 需要能力 {Capabilities.Describe(denied)}，但本机策略 denyCapabilities 禁用了它。" +
            $"改了才放行：{HtaPaths.PolicyFile}");
    }

    private async Task<OpResponse> RunCoreAsync(OpRequest request, CancellationToken ct)
    {        var total = Stopwatch.StartNew();
        var response = new OpResponse();
        var diffs = new List<string>();

        var granted = Tiers.Parse(request.Opts.Consent);
        var capped = Tiers.Parse(_policy.MaxTier);
        var effective = (Tier)Math.Min((int)granted, (int)capped);
        var highestLayer = "L0";

        for (var i = 0; i < request.Ops.Count; i++)
        {
            var call = request.Ops[i];
            var result = new OpResult { I = i, Op = call.Op };
            var opWatch = Stopwatch.StartNew();

            OpSpec? spec = null;
            try
            {
                var (adapter, command) = Resolve(call.Op);

                var allowedApps = request.Opts.AllowedApps;
                if (allowedApps is { Count: > 0 } &&
                    !allowedApps.Contains(adapter.Name, StringComparer.OrdinalIgnoreCase))
                {
                    throw new OpException(
                        $"本服务未开放应用 {adapter.Name}（允许：{string.Join(", ", allowedApps)}）");
                }

                if (!adapter.Pack.Ops.TryGetValue(command, out spec))
                    throw new OpException($"{adapter.Name} 没有 op：{command}{Suggest.For(command, adapter.Pack.Ops.Keys)}。可用：{string.Join(", ", adapter.Pack.Ops.Keys)}");
                // panic 标记：人不在键盘前时兜底，AI 一旦跑飞可以立刻让后续 op 全部拒绝。
                // dry-run 不执行任何东西，放行——否则连"看看会做什么"都做不了。
                if (!request.Opts.DryRun && Panic.IsSet())
                    throw new OpException(
                        $"已按 panic 要求中止（{Panic.Describe() ?? "标记里没写原因"}）。处理完加 hta panic --clear 再继续");

                // 本机策略对能力的硬约束：包清单声明了什么不重要，这台机器不许用的能力一律拒。
                CheckCapabilities(call.Op, spec);

                // 宏：引擎自己展开成一步步的普通请求跑（变量引用要看前面步骤的结果，所以不能提前展开）。
                if (adapter.Name == "exec" && command == "script")
                {
                    var macroTier = Tiers.Parse(spec.Tier);
                    if (macroTier > effective)
                        throw new OpException($"op {call.Op} 需要 {Tiers.Name(macroTier)} 授权，当前仅 {Tiers.Name(effective)}。加 --allow-write 或 --force 重试");

                    highestLayer = HigherLayer(highestLayer, spec.Layer);

                    if (_policy.DenyOps.Contains(call.Op, StringComparer.OrdinalIgnoreCase))
                        throw new OpException($"op {call.Op} 被本机策略禁用");

                    result.Status = request.Opts.DryRun ? "dry" : "ok";
                    result.Data = await RunScriptAsync(call, request, ct).ConfigureAwait(false);
                    result.Data = Spill.Apply(result.Data, call.Op, request.Opts.DisableSpill);
                    result.Ms = opWatch.ElapsedMilliseconds;
                    response.Results.Add(result);
                    continue;
                }

                highestLayer = HigherLayer(highestLayer, spec.Layer);

                if (_policy.DenyOps.Contains(call.Op, StringComparer.OrdinalIgnoreCase))
                    throw new OpException($"op {call.Op} 被本机策略禁用");

                var opTier = Tiers.Parse(spec.Tier);
                if (opTier > effective)
                    throw new OpException($"op {call.Op} 需要 {Tiers.Name(opTier)} 授权，当前仅 {Tiers.Name(effective)}。加 --allow-write 或 --force 重试");

                var args = Args.From(call.Args);

                if (request.Opts.DryRun)
                {
                    result.Status = "dry";
                    result.Data = new { would = call.Op, tier = spec.Tier, args = call.Args };
                    result.Ms = opWatch.ElapsedMilliseconds;
                    response.Results.Add(result);
                    continue;
                }

                // 幂等：只有写操作才记账；read 带 key 也不缓存（否则会把"读到的最新值"冻住）。
                string? idemKey = null;
                string? idemSignature = null;
                var idempotent = opTier >= Tier.Mutate && !string.IsNullOrWhiteSpace(call.IdempotencyKey);

                if (idempotent && Idempotency.TryGet(Idempotency.Validate(call.IdempotencyKey!), out var prior))
                {
                    idemKey = Idempotency.Validate(call.IdempotencyKey!);
                    idemSignature = Idempotency.Signature(call.Op, call.Args);
                    if (!string.Equals(prior.Signature, idemSignature, StringComparison.Ordinal))
                        throw new OpException(
                            $"idempotencyKey {idemKey} 上次用于 {prior.Op}，但这次参数不同——同一个 key 只能对应同一个调用（要再执行就换一个 key）");

                    result.Status = "ok";
                    result.Replayed = true;
                    result.Data = prior.Data;
                    if (!string.IsNullOrWhiteSpace(prior.Diff)) diffs.Add(prior.Diff!);
                }
                else
                {
                    if (idempotent)
                    {
                        idemKey = Idempotency.Validate(call.IdempotencyKey!);
                        idemSignature = Idempotency.Signature(call.Op, call.Args);
                    }

                    var outcome = await adapter.ExecuteAsync(command, args, ct).ConfigureAwait(false);

                    result.Status = "ok";
                    result.Data = outcome.Data;
                    result.Recovered = outcome.Recovered;
                    if (!string.IsNullOrWhiteSpace(outcome.Diff)) diffs.Add(outcome.Diff!);

                    if (idemKey is not null)
                    {
                        Idempotency.Put(idemKey, new IdempotencyRecord
                        {
                            Signature = idemSignature!,
                            Op = call.Op,
                            At = DateTime.UtcNow.ToString("O"),
                            Diff = outcome.Diff,
                            Data = outcome.Data is null ? null : JsonSerializer.SerializeToElement(outcome.Data, Wire.Json),
                        });
                    }
                }

                if (call.Expect is { } expect)
                    result.Expect = await EvaluateExpectAsync(adapter, expect, result.Data, ct).ConfigureAwait(false);
            }
            catch (OpException ex)
            {
                result.Status = "error";
                // 参数名写错/漏填时，adapter 的报错只说"缺少参数 x"；把能力包声明过的参数一并附上，
                // 模型第一次用基本靠这段就能改对，不用再调 help 一次。
                result.Error = WithParamsHint(ex.Message, spec, call.Args);
            }
            catch (OperationCanceledException)
            {
                result.Status = "error";
                result.Error = "已取消";
            }
            catch (Exception ex)
            {
                result.Status = "error";
                result.Error = Describe(ex);
            }

            result.Ms = opWatch.ElapsedMilliseconds;
            // 大结果落盘放在最后一步：expect 已经拿原始 data 比过了，这里只决定「怎么交出去」。
            result.Data = Spill.Apply(result.Data, call.Op, request.Opts.DisableSpill);
            response.Results.Add(result);

            if (result.Status == "error" && !request.Opts.ContinueOnError) break;
        }

        response.Cost = new CostInfo
        {
            Ms = total.ElapsedMilliseconds,
            Ops = request.Ops.Count,
            Failed = response.Results.Count(r => r.Status == "error"),
            Layer = highestLayer,
        };
        response.Ok = response.Cost.Failed == 0;
        response.Diff = diffs.Count == 0 ? null : Truncate(string.Join("；", diffs), 400);
        response.Cost.EstTokens = (int)(Wire.Serialize(response).Length / 2.5);

        Audit.Write(request, response);
        return response;
    }

    private (IAppAdapter Adapter, string Command) Resolve(string opId)
    {
        var dot = opId.IndexOf('.');
        if (dot <= 0 || dot == opId.Length - 1)
            throw new OpException($"op 名必须是 app.command 形式：{opId}");
        var app = opId[..dot];
        var command = opId[(dot + 1)..];
        return (_registry.Get(app), command);
    }

    /// <summary>
    /// 断言比较用的文本：data 里如果是 JsonElement，它的原始 JSON 已经带转义——中文和 emoji 变成
    /// \uXXXX 代理对、换行制表符变成 \r\n\t。直接 Contains 匹配不上，这里还原成真字符。
    /// </summary>
    private static string Unescape(string text) =>
        Regex.Replace(text, @"\\(u[0-9a-fA-F]{4}|[trnbf""\\/])", m => m.Groups[1].Value switch
        {
            "t" => "\t",
            "r" => "\r",
            "n" => "\n",
            "b" => "\b",
            "f" => "\f",
            "\\" => "\\",
            "\"" => "\"",
            "/" => "/",
            var u => ((char)Convert.ToInt32(u[1..], 16)).ToString(),
        });

    private async Task<string> EvaluateExpectAsync(IAppAdapter adapter, JsonElement expect, object? data, CancellationToken ct)
    {
        var e = new Args(expect);
        try
        {
            if (e.Has("file_exists"))
            {
                var p = Path.GetFullPath(HtaPaths.Expand(e.StrReq("file_exists")));
                return File.Exists(p) ? "pass" : $"fail: 文件不存在 {p}";
            }

            // 通用断言：把这一步的 data 序列化后做包含 / 正则匹配。
            // 办公类 op 没有「单元格」这种探针，靠它能断言"读回来的正文里有这段文字"。
            if (e.Has("data_contains"))
            {
                var needle = HtaPaths.Expand(e.StrReq("data_contains"));
                var text = Unescape(data is null ? "" : Wire.Serialize(data));
                return text.Contains(needle, StringComparison.OrdinalIgnoreCase)
                    ? "pass"
                    : $"fail: 输出里没有「{needle}」";
            }

            if (e.Has("data_matches"))
            {
                var pattern = e.StrReq("data_matches");
                var text = Unescape(data is null ? "" : Wire.Serialize(data));
                return Regex.IsMatch(text, pattern)
                    ? "pass"
                    : $"fail: 输出不匹配 {pattern}";
            }

            if (e.Has("cell"))
            {
                var actual = await adapter.ProbeAsync("cell", e, ct).ConfigureAwait(false);
                if (e.Has("equals"))
                {
                    var expected = Args.ScalarOf(e.Raw("equals"));
                    return LooseEquals(actual, expected)
                        ? "pass"
                        : $"fail: 期望 {Fmt(expected)}，实际 {Fmt(actual)}";
                }
                if (e.Has("matches"))
                {
                    var pattern = e.StrReq("matches");
                    var text = Fmt(actual) ?? "";
                    return Regex.IsMatch(text, pattern)
                        ? "pass"
                        : $"fail: {text} 不匹配 {pattern}";
                }
            }

            return "skipped: 无法识别的 expect 形式";
        }
        catch (Exception ex)
        {
            return $"fail: 校验异常 {ex.Message}";
        }
    }

    private static bool LooseEquals(object? a, object? b)
    {
        if (a is null && b is null) return true;
        if (a is null || b is null) return false;
        if (double.TryParse(Fmt(a), out var da) && double.TryParse(Fmt(b), out var db))
            return Math.Abs(da - db) < 1e-9;
        return string.Equals(Fmt(a)?.Trim(), Fmt(b)?.Trim(), StringComparison.OrdinalIgnoreCase);
    }

    private static string? Fmt(object? v) => v switch
    {
        null => null,
        string s => s,
        double d => d.ToString("0.############", System.Globalization.CultureInfo.InvariantCulture),
        bool b => b ? "true" : "false",
        _ => Convert.ToString(v, System.Globalization.CultureInfo.InvariantCulture),
    };

    private static string HigherLayer(string current, string candidate)
    {
        static int Rank(string s) => s switch { "L0" => 0, "L1" => 1, _ => 2 };
        return Rank(candidate) > Rank(current) ? candidate : current;
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max] + "…";

    /// <summary>把 COM / 反射异常翻译成人能看懂的一句话。</summary>
    public static string Describe(Exception ex)
    {
        var e = ex;
        while (e is AggregateException { InnerException: not null } agg) e = agg.InnerException!;

        if (e is COMException com)
        {
            var baseText = $"COM 调用失败 (0x{com.HResult:X8})：{e.Message}";
            var hint = HintFor(com.HResult);
            return hint is null ? baseText : $"{baseText}\n提示：{hint}";
        }

        return e switch
        {
            UnauthorizedAccessException => $"没有权限：{e.Message}",
            FileNotFoundException => $"文件不存在：{e.Message}",
            DirectoryNotFoundException => $"目录不存在：{e.Message}",
            _ => e.Message,
        };
    }

    // ---------- 宏 ----------

    /// <summary>exec.script 最多嵌套几层（防自引用/递归把进程拖死）。</summary>
    private const int MaxScriptDepth = 3;

    /// <summary>
    /// 把 exec.script 展开成一步步的普通请求：按序执行、收集结果、按名字/下标解析变量引用。
    /// 失败策略：默认「出错即停」；<c>onError:"continue"</c> 或单步 <c>continueOnError:true</c>
    /// 时跳过错误步接着跑，最终结果的 <c>failed</c>/<c>ok</c> 会如实反映。
    /// </summary>
    private async Task<object?> RunScriptAsync(OpCall call, OpRequest request, CancellationToken ct)
    {
        if (call.Args is not { ValueKind: JsonValueKind.Object } args)
            throw new OpException("exec.script 需要对象参数 {\"steps\":[…]} 或 {\"recipe\":\"excel.…\"}");

        var (steps, recipe, declaredApps, recipeArgs) = BuildScriptSteps(args);
        if (steps.Count == 0) throw new OpException("exec.script 的 steps 是空的，没东西可跑");

        if (request.Opts.DryRun)
            return new { would = "exec.script", steps = steps.Count, recipe };

        if (request.Opts.ScriptDepth >= MaxScriptDepth)
            throw new OpException($"exec.script 最多嵌套 {MaxScriptDepth} 层");

        // per-app 授权：脚本可以说「我只会碰 excel 和 word」，说了就真的只允许这几个包
        var scriptOps = steps.Select(ScriptOpOf).Where(o => !string.IsNullOrWhiteSpace(o)).Select(o => o!).ToList();
        ScriptApps.Check(declaredApps, scriptOps, _registry, request.Opts.AllowedApps);

        var onError = args.TryGetProperty("onError", out var oe) && oe.ValueKind == JsonValueKind.String
            ? oe.GetString()
            : null;
        var keepGoingDefault = string.Equals(onError, "continue", StringComparison.OrdinalIgnoreCase);

        var rollbackEnabled = BoolArg(args, "rollback", true);

        // 断点：给了 checkpoint 才用。resume=false 表示「从头来」，把旧进度清掉。
        var checkpointName = StrArg(args, "checkpoint");
        ScriptCheckpoint? checkpoint = null;
        var resume = false;
        if (!string.IsNullOrWhiteSpace(checkpointName))
        {
            var fingerprint = ScriptCheckpoint.Fingerprint(JsonSerializer.SerializeToElement(steps, Wire.Json));
            checkpoint = ScriptCheckpoint.Open(checkpointName!, fingerprint);
            resume = BoolArg(args, "resume", true) && checkpoint.Done.Count > 0;
            if (!BoolArg(args, "resume", true)) checkpoint.Clear();
        }

        var vars = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        var outputs = new List<object>();
        var failed = 0;
        var completed = new List<(int Step, string Op, JsonElement? Undo)>();
        var skipped = 0;

        // 配方自带的默认参数垫底，调用方在 args 里给的覆盖它
        var injectedMap = MergeArgs(recipeArgs, args.TryGetProperty("args", out var userArgs) ? userArgs : null);

        for (var i = 0; i < steps.Count; i++)
        {
            var step = steps[i];
            if (step.ValueKind != JsonValueKind.Object)
                throw new OpException($"exec.script 第 {i + 1} 步不是对象");

            var op = ScriptOpOf(step);
            if (string.IsNullOrWhiteSpace(op))
                throw new OpException($"exec.script 第 {i + 1} 步缺少 op");

            var id = step.TryGetProperty("id", out var idEl) && idEl.ValueKind == JsonValueKind.String
                ? idEl.GetString()
                : null;

            // 断点续跑：这一步上次已经成功了，直接复用结果（连变量引用都能接着用）
            var prior = checkpoint?.Find(i + 1, op!);
            if (prior is not null)
            {
                JsonElement? priorData = string.IsNullOrWhiteSpace(prior.Data)
                    ? null
                    : JsonSerializer.Deserialize<JsonElement>(prior.Data!, Wire.Json);
                outputs.Add(new { step = i + 1, id, op, status = "skipped", data = priorData, resumed = true });
                if (priorData is not null) Remember(vars, i + 1, id, priorData.Value);
                skipped++;
                continue;
            }

            // 普通脚本：步骤自己的 args 最具体，压过脚本级 args。
            // 配方：配方里写的参数只是默认值，调用方给的 args 要能覆盖它（否则改不了预置路径）。
            var merged = recipe is null
                ? MergeArgs(InjectedArgs(injectedMap, i + 1, id, op), RawArgs(step))
                : MergeArgs(RawArgs(step), InjectedArgs(injectedMap, i + 1, id, op));
            var stepArgs = merged is null ? (JsonElement?)null : Substitute(merged.Value, vars, i + 1);

            var inner = new OpRequest
            {
                Ops = new List<OpCall>
                {
                    new()
                    {
                        Op = op!,
                        Args = stepArgs,
                        // 有断点就带幂等键：断点没写进磁盘那一步重跑也不会重复落一次
                        IdempotencyKey = checkpoint is null ? null : $"script:{checkpoint.Key}:{i + 1}",
                    },
                },
                Opts = new RequestOptions
                {
                    Consent = request.Opts.Consent,
                    KeepOpen = request.Opts.KeepOpen,
                    AllowedApps = request.Opts.AllowedApps,
                    ContinueOnError = false,
                    ScriptDepth = request.Opts.ScriptDepth + 1,
                },
            };

            // 这里必须走 RunCoreAsync：脚本的每一步只是整个请求里的一步，
            // 若每步都收尾，第 1 步 excel.open 打开的簿子会被立刻关掉，第 2 步就报「没有打开的工作簿」。
            var resp = await RunCoreAsync(inner, ct).ConfigureAwait(false);
            var r = resp.Results.Count > 0 ? resp.Results[0] : null;
            if (r is null || r.Status is not ("ok" or "dry"))
            {
                var err = r?.Error ?? "没有结果";
                outputs.Add(new { step = i + 1, id, op, status = "error", error = err });
                failed++;
                var keepGoing = keepGoingDefault ||
                    (step.TryGetProperty("continueOnError", out var cue) && cue.ValueKind == JsonValueKind.True);
                if (keepGoing) continue;

                // 出错即停：把已经做完、并且声明了 undo 的步骤按逆序退回去
                var (undoOk, undoErrors) = rollbackEnabled
                    ? await RollbackAsync(completed, request, ct).ConfigureAwait(false)
                    : (0, new List<string>());
                if (undoOk > 0 || undoErrors.Count > 0) checkpoint?.Clear();

                var tail = undoOk == 0 && undoErrors.Count == 0
                    ? ""
                    : $"；已回滚 {undoOk} 步" + (undoErrors.Count == 0
                        ? ""
                        : $"，回滚失败 {undoErrors.Count} 步（{string.Join("；", undoErrors)}）");
                throw new OpException($"exec.script 第 {i + 1} 步 {op} 失败（前 {i} 步已完成{tail}）：{err}");
            }

            outputs.Add(new { step = i + 1, id, op, status = r.Status, data = r.Data });
            if (r.Data is not null)
            {
                var element = r.Data is JsonElement de ? de : JsonSerializer.SerializeToElement(r.Data, Wire.Json);
                Remember(vars, i + 1, id, element);
            }

            checkpoint?.Mark(i + 1, id, op!, r.Data);
            completed.Add((i + 1, op!, step.TryGetProperty("undo", out var undoEl) ? undoEl.Clone() : null));
        }

        return new
        {
            steps = outputs,
            failed,
            ok = failed == 0,
            recipe,
            resumed = resume,
            skipped,
            checkpoint = checkpoint?.Path,
        };
    }

    private static void Remember(Dictionary<string, JsonElement> vars, int stepNo, string? id, JsonElement data)
    {
        vars[stepNo.ToString()] = data;
        vars["last"] = data;
        if (!string.IsNullOrWhiteSpace(id)) vars[id!] = data;
    }

    private static string? ScriptOpOf(JsonElement step) =>
        step.TryGetProperty("op", out var opEl) && opEl.ValueKind == JsonValueKind.String ? opEl.GetString() : null;

    private static JsonElement? RawArgs(JsonElement step) =>
        step.TryGetProperty("args", out var argEl) ? argEl.Clone() : null;

    /// <summary>
    /// 把 <c>recipe</c> 展开成步骤，或者取现成的 <c>steps</c>。
    /// 两个都给是用法错误——「按配方跑」和「照我写的跑」是互斥的两种意图。
    /// </summary>
    private (List<JsonElement> Steps, string? Recipe, List<string> Apps, JsonElement? RecipeArgs) BuildScriptSteps(JsonElement args)
    {
        var apps = new List<string>();
        if (args.TryGetProperty("apps", out var appsEl) && appsEl.ValueKind == JsonValueKind.Array)
        {
            apps.AddRange(appsEl.EnumerateArray()
                .Where(x => x.ValueKind == JsonValueKind.String)
                .Select(x => x.GetString()!)
                .Where(x => !string.IsNullOrWhiteSpace(x)));
        }

        var spec = RecipeSpec(args);
        if (spec is null)
        {
            if (!args.TryGetProperty("steps", out var stepsEl) || stepsEl.ValueKind != JsonValueKind.Array)
                throw new OpException("exec.script 需要 steps 数组，或者 recipe（配方）");

            return (stepsEl.EnumerateArray().Select(s => s.Clone()).ToList(), null, apps, null);
        }

        if (args.TryGetProperty("steps", out _))
            throw new OpException("exec.script 的 recipe 和 steps 只能给一个：要么按配方跑，要么自己写步骤");

        var resolved = Recipes.Resolve(spec, _registry);
        if (apps.Count == 0) apps.Add(resolved.App);

        // 配方带完整步骤（含参数）就直接用；只写了 op 名单的，靠调用方 args 补参数
        if (resolved.Steps is { Count: > 0 })
            return (resolved.Steps.Select(s => PrefixStep(s, resolved.App)).ToList(), $"{resolved.App}.{resolved.Task}", apps, resolved.Args);

        var expanded = resolved.Ops
            .Select(op => op.Contains('.') ? op : $"{resolved.App}.{op}")
            .Select(op => JsonSerializer.SerializeToElement(new { op }, Wire.Json))
            .ToList();

        if (resolved.Args is null && !args.TryGetProperty("args", out _))
        {
            var missing = string.Join("、", resolved.Ops);
            throw new OpException(
                $"配方「{resolved.App}.{resolved.Task}」只列了 op（{missing}），没有参数，跑不起来。" +
                "用 exec.script 的 args 按 op 名给参数，或者照它自己写 steps。");
        }

        return (expanded, $"{resolved.App}.{resolved.Task}", apps, resolved.Args);
    }

    private static string? RecipeSpec(JsonElement args)
    {
        if (!args.TryGetProperty("recipe", out var el)) return null;

        if (el.ValueKind == JsonValueKind.String) return el.GetString();

        if (el.ValueKind == JsonValueKind.Object)
        {
            var app = el.TryGetProperty("app", out var a) && a.ValueKind == JsonValueKind.String ? a.GetString() : null;
            var task = el.TryGetProperty("task", out var t) && t.ValueKind == JsonValueKind.String ? t.GetString() : null;
            if (string.IsNullOrWhiteSpace(task)) return app;
            return string.IsNullOrWhiteSpace(app) ? task : $"{app}.{task}";
        }

        throw new OpException("exec.script 的 recipe 要么是字符串（excel.透视表），要么是 {app,task}");
    }

    /// <summary>
    /// 每一步的参数：脚本级 <c>args</c> 可以按步号、"id"、op 名给，越具体越优先；
    /// 步骤自己的 <c>args</c> 最后合并、优先级最高。
    /// </summary>
    private static JsonElement? InjectedArgs(JsonElement? scriptArgs, int stepNo, string? id, string? op)
    {
        if (scriptArgs is not { ValueKind: JsonValueKind.Object } map) return null;

        JsonElement? merged = null;
        var shortOp = op is not null && op.Contains('.') ? op[(op.IndexOf('.') + 1)..] : op;
        foreach (var key in new[] { "*", "default", op, shortOp, id, stepNo.ToString() })
        {
            if (string.IsNullOrWhiteSpace(key)) continue;
            if (!map.TryGetProperty(key!, out var slice) || slice.ValueKind != JsonValueKind.Object) continue;
            merged = MergeArgs(merged, slice);
        }

        return merged;
    }

    /// <summary>配方里的步骤只写 op 名（read/save），跑之前补上包前缀（clipboard.read）。</summary>
    private static JsonElement PrefixStep(JsonElement step, string app)
    {
        if (step.ValueKind != JsonValueKind.Object) return step.Clone();
        if (!step.TryGetProperty("op", out var opEl) || opEl.ValueKind != JsonValueKind.String) return step.Clone();

        var op = opEl.GetString() ?? "";
        if (op.Contains('.')) return step.Clone();

        var copy = new JsonObject();
        foreach (var p in step.EnumerateObject())
            copy[p.Name] = JsonNode.Parse(p.Value.GetRawText());
        copy["op"] = $"{app}.{op}";
        return JsonSerializer.SerializeToElement(copy, Wire.Json);
    }

    private static JsonElement? MergeArgs(JsonElement? baseArgs, JsonElement? overlay)    {
        if (baseArgs is null) return overlay;
        if (overlay is null) return baseArgs;
        if (baseArgs.Value.ValueKind != JsonValueKind.Object) return overlay;
        if (overlay.Value.ValueKind != JsonValueKind.Object) return baseArgs;

        var merged = new JsonObject();
        foreach (var p in baseArgs.Value.EnumerateObject()) merged[p.Name] = JsonNode.Parse(p.Value.GetRawText());
        foreach (var p in overlay.Value.EnumerateObject()) merged[p.Name] = JsonNode.Parse(p.Value.GetRawText());
        return JsonSerializer.SerializeToElement(merged, Wire.Json);
    }

    private static string? StrArg(JsonElement args, string name) =>
        args.TryGetProperty(name, out var el) && el.ValueKind == JsonValueKind.String ? el.GetString() : null;

    private static bool BoolArg(JsonElement args, string name, bool fallback) =>
        args.TryGetProperty(name, out var el)
            ? el.ValueKind switch
            {
                JsonValueKind.True => true,
                JsonValueKind.False => false,
                _ => fallback,
            }
            : fallback;

    /// <summary>
    /// 逆序执行各步声明的 <c>undo</c>。只退「声明了怎么退」的步骤——没写的没法猜，
    /// 猜错了比不退还糟；consent 不在这里偷偷升级，用户没授权写操作回滚就会如实失败。
    /// </summary>
    private async Task<(int Ok, List<string> Errors)> RollbackAsync(
        List<(int Step, string Op, JsonElement? Undo)> completed, OpRequest request, CancellationToken ct)
    {
        var ok = 0;
        var errors = new List<string>();

        for (var k = completed.Count - 1; k >= 0; k--)
        {
            var (stepNo, op, undo) = completed[k];
            if (undo is not { ValueKind: JsonValueKind.Object } u) continue;

            var undoOp = u.TryGetProperty("op", out var uo) && uo.ValueKind == JsonValueKind.String ? uo.GetString() : null;
            if (string.IsNullOrWhiteSpace(undoOp)) continue;

            var undoArgs = u.TryGetProperty("args", out var ua) ? ua.Clone() : (JsonElement?)null;
            var inner = new OpRequest
            {
                Ops = new List<OpCall> { new() { Op = undoOp!, Args = undoArgs } },
                Opts = new RequestOptions
                {
                    Consent = request.Opts.Consent,
                    KeepOpen = request.Opts.KeepOpen,
                    AllowedApps = request.Opts.AllowedApps,
                    ContinueOnError = false,
                    ScriptDepth = request.Opts.ScriptDepth + 1,
                },
            };

            try
            {
                // 回滚也是同一个请求里的事，不能中途收尾（否则回滚步骤自己的文档会被关掉）。
                var resp = await RunCoreAsync(inner, ct).ConfigureAwait(false);
                var r = resp.Results.Count > 0 ? resp.Results[0] : null;
                if (r is not null && r.Status is "ok" or "dry")
                {
                    ok++;
                }
                else
                {
                    errors.Add($"第 {stepNo} 步的 undo {undoOp} 失败：{r?.Error ?? "没有结果"}");
                }
            }
            catch (Exception ex)
            {
                errors.Add($"第 {stepNo} 步的 undo {undoOp} 失败：{ex.Message}");
            }
        }

        return (ok, errors);
    }

    /// <summary>
    /// 把 args 里的 <c>${1.range}</c> / <c>${id}</c> / <c>${id.rows[0][1]}</c> 换成前面步骤的 data：
    /// 整串占位保留原类型，混在字符串里按文本替换。
    /// </summary>
    private static JsonElement Substitute(JsonElement value, IReadOnlyDictionary<string, JsonElement> vars, int stepNo)
    {
        var node = JsonSerializer.SerializeToNode(value, Wire.Json);
        return JsonSerializer.SerializeToElement(ReplaceNode(node, vars, stepNo), Wire.Json);
    }

    private static JsonNode? ReplaceNode(JsonNode? node, IReadOnlyDictionary<string, JsonElement> vars, int stepNo)
    {
        switch (node)
        {
            case JsonObject obj:
                // 只换真正变了的子节点：把 obj[key] 原样塞回去，JsonNode 会报「节点已有父节点」。
                foreach (var key in obj.Select(kv => kv.Key).ToList())
                {
                    var child = obj[key];
                    var replaced = ReplaceNode(child, vars, stepNo);
                    if (!ReferenceEquals(replaced, child)) obj[key] = replaced;
                }
                return obj;
            case JsonArray arr:
                for (var i = 0; i < arr.Count; i++)
                {
                    var child = arr[i];
                    var replaced = ReplaceNode(child, vars, stepNo);
                    if (!ReferenceEquals(replaced, child)) arr[i] = replaced;
                }
                return arr;
            case JsonValue val when val.GetValueKind() == JsonValueKind.String:
                var text = val.GetValue<string>();
                var whole = Regex.Match(text, @"^\$\{([A-Za-z0-9_\-]+)((?:\.[A-Za-z0-9_\-\u4e00-\u9fa5]+|\[\d+\])*)\}$");
                if (whole.Success)
                {
                    var hit = Lookup(whole.Groups[1].Value, whole.Groups[2].Value, vars)
                        ?? throw new OpException($"exec.script 第 {stepNo} 步引用了不存在的变量 {text}");
                    return JsonSerializer.SerializeToNode(hit, Wire.Json);
                }
                if (!text.Contains("${", StringComparison.Ordinal)) return node;
                return JsonValue.Create(Regex.Replace(text,
                    @"\$\{([A-Za-z0-9_\-]+)((?:\.[A-Za-z0-9_\-\u4e00-\u9fa5]+|\[\d+\])*)\}", m =>
                    {
                        var hit = Lookup(m.Groups[1].Value, m.Groups[2].Value, vars)
                            ?? throw new OpException($"exec.script 第 {stepNo} 步引用了不存在的变量 {m.Value}");
                        return hit.ValueKind == JsonValueKind.String ? hit.GetString()! : hit.GetRawText();
                    }));
            default:
                return node;
        }
    }

    /// <summary>解析 <c>.字段</c> 与 <c>[下标]</c> 两种路径段；下标只对数组生效。</summary>
    private static JsonElement? Lookup(string key, string path, IReadOnlyDictionary<string, JsonElement> vars)
    {
        if (!vars.TryGetValue(key, out var current)) return null;
        foreach (Match seg in Regex.Matches(path, @"\.([A-Za-z0-9_\-\u4e00-\u9fa5]+)|\[(\d+)\]"))
        {
            if (seg.Groups[1].Success)
            {
                var part = seg.Groups[1].Value;
                if (current.ValueKind == JsonValueKind.Object && current.TryGetProperty(part, out var next))
                    current = next;
                else if (current.ValueKind == JsonValueKind.Array && int.TryParse(part, out var pi) &&
                         pi >= 0 && pi < current.GetArrayLength())
                    current = current[pi];   // 兼容老的 `${src.rows.0.1}` 写法
                else
                    return null;
            }
            else
            {
                var idx = int.Parse(seg.Groups[2].Value);
                if (current.ValueKind != JsonValueKind.Array || idx < 0 || idx >= current.GetArrayLength())
                    return null;
                current = current[idx];
            }
        }
        return current;
    }

    /// <summary>错误信息里补一段「可用参数」，并给参数名做最近邻提示。</summary>
    private static string WithParamsHint(string error, OpSpec? spec, JsonElement? sent)
    {
        if (spec?.Params is not { Count: > 0 } declared) return error;
        if (error.Contains("可用参数", StringComparison.Ordinal)) return error;
        // 只给"参数类"错误补：授权/环境错误附参数清单是噪音，反而干扰判断。
        if (!error.Contains("参数", StringComparison.Ordinal) &&
            !error.Contains("未知", StringComparison.Ordinal) &&
            !error.Contains("不认识", StringComparison.Ordinal))
            return error;

        var keys = declared.Keys.ToList();
        var typo = Suggest.ForWrongArg(error, keys);
        if (typo.Length == 0 && sent is { ValueKind: JsonValueKind.Object } obj)
        {
            foreach (var prop in obj.EnumerateObject())
            {
                if (declared.ContainsKey(prop.Name) ||
                    string.Equals(prop.Name, "idempotencyKey", StringComparison.OrdinalIgnoreCase)) continue;
                var near = Suggest.For(prop.Name, keys);
                if (near.Length > 0) { typo = near; break; }
            }
        }

        var list = string.Join("、", declared.Select(kv =>
            string.IsNullOrWhiteSpace(kv.Value) ? kv.Key : $"{kv.Key}（{kv.Value}）"));
        return typo.Length == 0
            ? $"{error}。可用参数：{list}"
            : $"{error}。{typo}。可用参数：{list}";
    }

    /// <summary>几个高频 HRESULT 的可操作提示 —— 省掉用户去搜错误码那一轮。</summary>
    private static string? HintFor(int hresult) => hresult switch
    {
        unchecked((int)0x800A03EC) =>
            "Excel 报这个错常常是环境问题而不是参数问题：Office 未激活 / 首次运行没走完 / 默认文件位置不可写 / 该版本不允许自动新建工作簿。先跑一次 hta doctor 看看。",
        unchecked((int)0x8001010A) => "目标应用正忙（多半弹了对话框），先把窗口上的对话框处理掉再重试。",
        unchecked((int)0x80010001) => "目标应用拒绝了调用，通常也是模态对话框挡着。",
        unchecked((int)0x800401E3) => "目标应用当前不可用（没在运行，或还在启动中）。",
        _ => null,
    };
}

/// <summary>追加式审计日志，一行一个动作批次。</summary>
public static class Audit
{
    private static readonly object Gate = new();

    /// <summary>单条 op 的参数最多记这么多个字符，再长就截断并标记（截断的参数没法重放）。</summary>
    private const int MaxArgsChars = 8000;

    /// <summary>出现这些词的参数键，值一律记成 ***。宁可多抹，也别把 token 写进日志。</summary>
    private static readonly string[] SensitiveHints =
    {
        "token", "password", "passwd", "secret", "apikey", "api_key", "api-key",
        "authorization", "cookie", "credential", "private_key", "access_key",
    };

    public static void Write(OpRequest request, OpResponse response)
    {
        try
        {
            HtaPaths.Ensure();

            var ops = new List<Dictionary<string, object?>>();
            for (var i = 0; i < response.Results.Count; i++)
            {
                var result = response.Results[i];
                var call = i < request.Ops.Count ? request.Ops[i] : null;
                var recorded = call is null ? null : Redact(call.Args);

                ops.Add(new Dictionary<string, object?>
                {
                    ["op"] = result.Op,
                    ["status"] = result.Status,
                    ["ms"] = result.Ms,
                    ["error"] = result.Error,
                    ["args"] = recorded?.Args,
                    ["redacted"] = recorded?.Redacted ?? false,
                    ["truncated"] = recorded?.Truncated ?? false,
                });
            }

            var entry = new Dictionary<string, object?>
            {
                ["ts"] = DateTimeOffset.Now.ToString("O"),
                ["consent"] = request.Opts.Consent,
                ["dry"] = request.Opts.DryRun,
                ["stopOnError"] = !request.Opts.ContinueOnError,
                ["ms"] = response.Cost.Ms,
                ["layer"] = response.Cost.Layer,
                ["ok"] = response.Ok,
                ["ops"] = ops,
            };

            lock (Gate)
                File.AppendAllText(HtaPaths.AuditFile, Wire.Serialize(entry) + Environment.NewLine);
        }
        catch (Exception ex)
        {
            // 审计失败不能影响主流程，但开着 trace 时要说一声——不然「为什么没有审计记录」无从查起。
            if (Environment.GetEnvironmentVariable("HTA_TRACE") == "1")
                Console.Error.WriteLine("[audit] 这条没记上：" + ex.Message);
        }
    }

    /// <summary>
    /// 取倒数第 <paramref name="fromEnd"/> 条记录，还原成能重新执行的请求。
    /// 参数被脱敏或截断的记录拒绝重放——否则等于拿 *** 去调接口。
    /// </summary>
    public static AuditReplay? ReadReplay(int fromEnd)
    {
        if (!File.Exists(HtaPaths.AuditFile)) return null;

        var lines = File.ReadAllLines(HtaPaths.AuditFile)
            .Where(line => !string.IsNullOrWhiteSpace(line))
            .ToList();
        if (fromEnd < 1 || fromEnd > lines.Count) return null;

        using var document = JsonDocument.Parse(lines[^fromEnd]);
        var root = document.RootElement;

        var ops = new List<OpCall>();
        if (root.TryGetProperty("ops", out var array) && array.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in array.EnumerateArray())
            {
                var op = item.TryGetProperty("op", out var o) ? o.GetString() : null;
                if (string.IsNullOrEmpty(op)) continue;

                if (item.TryGetProperty("truncated", out var truncated) && truncated.ValueKind == JsonValueKind.True)
                    throw new OpException($"这条记录里 {op} 的参数太长被截断了（超过 {MaxArgsChars} 字符），没法原样重放");

                if (item.TryGetProperty("redacted", out var redacted) && redacted.ValueKind == JsonValueKind.True)
                    throw new OpException($"这条记录里 {op} 的参数含敏感字段，已脱敏，不能重放；请用原始命令再跑一次");

                JsonElement? args = null;
                if (item.TryGetProperty("args", out var a) && a.ValueKind == JsonValueKind.Object)
                    args = a.Clone();

                ops.Add(new OpCall { Op = op, Args = args });
            }
        }

        var options = new RequestOptions();
        if (root.TryGetProperty("consent", out var consent) && consent.ValueKind == JsonValueKind.String)
            options.Consent = consent.GetString() ?? "read";
        if (root.TryGetProperty("stopOnError", out var stop) && stop.ValueKind == JsonValueKind.True)
            options.ContinueOnError = false;

        var ts = root.TryGetProperty("ts", out var t) && t.ValueKind == JsonValueKind.String
            ? t.GetString() ?? ""
            : "";

        return new AuditReplay(ops, options, ts);
    }

    private sealed record RecordedArgs(JsonElement? Args, bool Redacted, bool Truncated);

    private static RecordedArgs Redact(JsonElement? args)
    {
        if (args is null || args.Value.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null)
            return new RecordedArgs(null, false, false);

        try
        {
            var redacted = false;
            using var document = JsonDocument.Parse(args.Value.GetRawText());
            using var buffer = new MemoryStream();
            using (var writer = new Utf8JsonWriter(buffer))
                WriteRedacted(writer, document.RootElement, ref redacted);

            var text = Encoding.UTF8.GetString(buffer.ToArray());
            if (text.Length <= MaxArgsChars)
                return new RecordedArgs(JsonDocument.Parse(text).RootElement.Clone(), redacted, false);

            // 截断时存成一个 JSON 字符串而不是半个对象：读的人一眼知道它不全，也不会被当成合法参数。
            using var truncatedDoc = JsonDocument.Parse(Wire.Serialize(text.Substring(0, MaxArgsChars) + "…（已截断）"));
            return new RecordedArgs(truncatedDoc.RootElement.Clone(), redacted, true);
        }
        catch
        {
            return new RecordedArgs(null, false, false);
        }
    }

    private static void WriteRedacted(Utf8JsonWriter writer, JsonElement element, ref bool redacted)
    {
        switch (element.ValueKind)
        {
            case JsonValueKind.Object:
                writer.WriteStartObject();
                foreach (var property in element.EnumerateObject())
                {
                    writer.WritePropertyName(property.Name);
                    if (IsSensitive(property.Name))
                    {
                        writer.WriteStringValue("***");
                        redacted = true;
                    }
                    else
                    {
                        WriteRedacted(writer, property.Value, ref redacted);
                    }
                }
                writer.WriteEndObject();
                break;

            case JsonValueKind.Array:
                writer.WriteStartArray();
                foreach (var item in element.EnumerateArray())
                    WriteRedacted(writer, item, ref redacted);
                writer.WriteEndArray();
                break;

            default:
                element.WriteTo(writer);
                break;
        }
    }

    private static bool IsSensitive(string name) =>
        SensitiveHints.Any(hint => name.Contains(hint, StringComparison.OrdinalIgnoreCase));
}

/// <summary>一条审计记录还原出的可执行请求。</summary>
public sealed record AuditReplay(List<OpCall> Ops, RequestOptions Opts, string Ts);
