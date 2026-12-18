using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Net.Http;
using System.Runtime.InteropServices;
using System.Text;
using System.IO.Compression;
using System.Text.Json;
using System.Text.Json.Nodes;
using Hta.Core;

namespace Hta.Cli;

internal static class Program
{
    private const int ExitOk = 0;
    private const int ExitUsage = 1;
    private const int ExitOpFailed = 2;

    [STAThread]
    private static int Main(string[] argv)
    {
        try { Console.OutputEncoding = new UTF8Encoding(false); } catch { /* 重定向时可能不支持 */ }

        // 沙箱终端里跑，后面的一切（写文件、拉 Office）都会失败，且失败信息长得像 Office 的毛病。
        // 先在这里说一句，省掉用户 2 分钟的误判。
        if (Integrity.IsLow() && argv.Length > 0)
            Console.Error.WriteLine("[hta] 警告：当前进程是低完整性，Office 应用都无法被正常驱动；请用 scripts\\hta.cmd 在普通 PowerShell 里运行。");

        try
        {
            return Dispatch(argv);
        }
        catch (OpException ex)
        {
            Console.Error.WriteLine("错误: " + ex.Message);
            return ExitUsage;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("异常: " + OpEngine.Describe(ex));
            return ExitUsage;
        }
    }

    private static int Dispatch(string[] argv)
    {
        if (argv.Length == 0)
        {
            Console.Out.WriteLine(HelpText);
            return ExitUsage;
        }

        var command = argv[0].ToLowerInvariant();
        var rest = argv[1..];

        return command switch
        {
            "run" => CmdRun(rest),
            "call" => CmdCall(rest),
            "apps" => CmdApps(rest),
            "discover" => CmdDiscover(rest),
            "help" or "-h" or "--help" => CmdHelp(rest),
            "version" or "--version" or "-v" => CmdVersion(),
            "audit" => CmdAudit(rest),
            "panic" => CmdPanic(rest),
            "policy" => CmdPolicy(rest),
            "install" => CmdInstall(rest),
            "uninstall" => CmdUninstall(rest),
            "autostart" => CmdAutostart(rest),
            "upgrade" => CmdUpgrade(rest),
            "templates" or "template" => CmdTemplates(rest),
            "pdf" => CmdPdf(rest),
            "warm" => CmdWarm(rest),
            "doctor" => CmdDoctor(rest),
            "ping" => CmdPing(rest),
            "serve" => CmdServe(rest),
            "client" => CmdClient(rest),
            "token" => CmdToken(rest),
            "pack" => CmdPack(rest),
            "mcp" => CmdMcp(rest),
            "--app-host" or "app-host" => CmdAppHost(rest),
            "--worker-daemon" or "worker-daemon" => CmdWorkerDaemon(rest),
            "--app-once" or "app-once" => CmdAppOnce(rest),
            "--grant-and-launch" or "grant-and-launch" => CmdGrantAndLaunch(rest),
            "--session-probe" or "session-probe" => CmdSessionProbe(rest),
            "--provision-user" or "provision-user" => CmdProvisionUser(rest),
            "--purge-user" or "purge-user" => CmdPurgeUser(rest),
            _ => Unknown(command),
        };
    }

    private static int Unknown(string command)
    {
        Console.Error.WriteLine($"未知命令: {command}");
        Console.Out.WriteLine(HelpText);
        return ExitUsage;
    }

    // ---------- run ----------

    private static int CmdRun(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var source = flags.Positional.FirstOrDefault();

        string json;
        if (string.IsNullOrEmpty(source) || source == "-")
        {
            json = Console.In.ReadToEnd();
        }
        else
        {
            if (!File.Exists(source)) throw new OpException($"找不到文件: {source}");
            json = File.ReadAllText(source);
        }

        if (string.IsNullOrWhiteSpace(json)) throw new OpException("没有输入。用 hta run ops.json，或把 JSON 从 stdin 传进来");

        var request = ParseRequest(json);
        // 0 个 op 多半是调用方把「单个 op」序列化成了对象而不是数组（PowerShell 5.1 的经典坑），
        // 静默返回 ok:true 会让人以为跑过了，直接报错更诚实。
        if (request.Ops.Count == 0) throw new OpException("ops 是空的：run 需要 [{op,args}, ...] 这样的数组；单个 op 也要包在 [ ] 里");
        request.Opts.Consent = Consent(flags);
        if (flags.Has("dry-run")) request.Opts.DryRun = true;
        if (flags.Has("stop-on-error")) request.Opts.ContinueOnError = false;
        if (flags.Has("keep-open")) request.Opts.KeepOpen = true;
        if (flags.Has("no-spill")) request.Opts.DisableSpill = true;

        return Emit(Execute(request, flags), flags);
    }

    private static OpRequest ParseRequest(string json)
    {
        var read = new JsonDocumentOptions
        {
            AllowTrailingCommas = true,
            CommentHandling = JsonCommentHandling.Skip,
        };

        JsonDocument document;
        try
        {
            document = JsonDocument.Parse(json, read);
        }
        catch (JsonException ex)
        {
            throw new OpException($"输入不是合法 JSON：{ex.Message}");
        }

        using (document)
        {
            var root = document.RootElement;
            if (root.ValueKind == JsonValueKind.Array)
                return new OpRequest { Ops = root.Deserialize<List<OpCall>>(Wire.Json) ?? new List<OpCall>() };

            if (root.ValueKind == JsonValueKind.Object)
                return root.Deserialize<OpRequest>(Wire.Json) ?? throw new OpException("请求为空");

            throw new OpException("输入必须是 ops 数组，或 {\"ops\":[...]} 对象");
        }
    }

    // ---------- call ----------

    private static int CmdCall(string[] argv)
    {
        var flags = Flags.Parse(argv);
        if (flags.Positional.Count == 0) throw new OpException("用法: hta call <app.op> [argsJson]");

        var op = flags.Positional[0];
        JsonElement? args = null;

        if (flags.Positional.Count > 1)
        {
            var raw = flags.Positional[1];
            try
            {
                using var document = JsonDocument.Parse(raw, new JsonDocumentOptions { AllowTrailingCommas = true });
                args = document.RootElement.Clone();
            }
            catch (JsonException ex)
            {
                throw new OpException($"参数不是合法 JSON：{ex.Message}");
            }
        }

        var request = new OpRequest { Ops = { new OpCall { Op = op, Args = args } } };
        request.Opts.Consent = Consent(flags);
        if (flags.Has("dry-run")) request.Opts.DryRun = true;
        if (flags.Has("keep-open")) request.Opts.KeepOpen = true;
        if (flags.Has("no-spill")) request.Opts.DisableSpill = true;

        return Emit(Execute(request, flags), flags);
    }

    // ---------- apps / help ----------

    private static int CmdApps(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var rich = flags.Has("ops") || flags.Has("verbose");
        var registry = BuildRegistry();
        try
        {
            var payload = Wire.Serialize(BuildAppsPayload(registry, rich));
            Console.Out.WriteLine(payload);
            return ExitOk;
        }
        finally
        {
            registry.DisposeAsync().AsTask().GetAwaiter().GetResult();
        }
    }

    // ---------- discover ----------

    /// <summary>
    /// 在一个包里查对象模型的词：中文别名、类型名、成员名都认。
    /// 这是在「写 op」之前回答「这个东西在 Excel 里到底叫什么」的入口。
    /// </summary>
    private static int CmdDiscover(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var app = (flags.Positional.FirstOrDefault() ?? "").ToLowerInvariant();
        var query = string.Join(' ', flags.Positional.Skip(1)).Trim();

        if (app.Length == 0 || query.Length == 0)
        {
            Console.Out.WriteLine("用法: hta discover <app> <关键词> [--limit N] [--json]");
            Console.Out.WriteLine("      例: hta discover excel 数据标签");
            return ExitUsage;
        }

        var limit = int.TryParse(flags.Get("limit") ?? "", out var n) && n > 0 ? Math.Min(n, 200) : 20;

        var result = DiscoverPayload(app, query, limit);

        if (flags.Has("json"))
        {
            var options = flags.Has("pretty")
                ? new JsonSerializerOptions(Wire.Json) { WriteIndented = true }
                : Wire.Json;
            Console.Out.WriteLine(JsonSerializer.Serialize(result, options));
        }
        else
        {
            Console.Out.WriteLine(RenderDiscover(result));
        }

        return result.Hits.Count == 0 ? ExitOpFailed : ExitOk;
    }

    /// <summary>
    /// 对象模型检索：只查元数据，不碰应用——故意绕开工作进程/隔离进程，在当前进程里实例化适配器。
    /// 命令行（hta discover）与 MCP 工具共用这一份。
    /// </summary>
    private static DiscoverResult DiscoverPayload(string app, string query, int limit)
    {
        var catalog = new AppCatalog();
        var installed = catalog.Find(app)
            ?? throw new OpException($"没有应用 {app}。可用：{string.Join(", ", catalog.Discover().Select(x => x.Id))}");

        var adapter = AppFactory.Create(installed)();
        if (adapter is not IDiscoverable discoverable)
        {
            throw new OpException($"{app} 还没有对象模型目录（目前只有 excel）。可用 op 见 hta help {app}");
        }

        return discoverable.Discover(query, Math.Clamp(limit, 1, 200));
    }

    private static string RenderDiscover(DiscoverResult result)
    {
        var lines = new List<string>();
        var terms = result.Terms.Count > 0 ? string.Join("、", result.Terms) : "（无）";
        lines.Add($"「{result.Query}」→ 检索词：{terms}");

        if (result.Hits.Count == 0)
        {
            lines.Add("");
            lines.Add("没有命中。可以试 hta discover excel Chart / Range / 图表，或 hta apps 看有哪些包。");
            return string.Join("\n", lines);
        }

        // 同一个类型的成员排在一起：先按该类型的最好得分排，再按类型名。
        foreach (var group in ObjectModel.Grouped(result.Hits))
        {
            var count = group.Max(hit => hit.MemberCount);
            lines.Add("");
            lines.Add($"{group[0].TypeName}（{count} 个成员）");

            foreach (var hit in group)
            {
                if (hit.Member is null) { continue; }
                // 枚举常量：值已经在签名里（xlColumnClustered = 51），不再重复「→ 51」。
                if (hit.Kind == "const")
                {
                    lines.Add($"  {hit.Signature}  [常量]");
                    continue;
                }

                var returns = string.IsNullOrEmpty(hit.Returns) ? "" : $" → {hit.Returns}";
                lines.Add($"  {hit.Signature}  [{DescribeKind(hit.Kind)}]{returns}");
            }
        }

        return string.Join("\n", lines);
    }

    private static string DescribeKind(string kind) => kind switch
    {
        "m" => "方法",
        "get" => "只读",
        "put" => "只写",
        "get/put" => "读写",
        _ => kind,
    };

    // 只报版本，不碰注册表：CI 的 smoke 测试、安装后自检、bug 报告都要这一条。
    private static int CmdVersion()
    {
        var version = typeof(Program).Assembly.GetName().Version?.ToString(3) ?? "0.0.0";
        Console.Out.WriteLine($"hta {version}");
        return ExitOk;
    }

    private static int CmdHelp(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var topic = flags.Positional.FirstOrDefault();

        var registry = BuildRegistry();
        try
        {
            if (string.IsNullOrWhiteSpace(topic))
            {
                Console.Out.WriteLine(HelpText);
                Console.Out.WriteLine(Wire.Serialize(BuildAppsPayload(registry)));
                return ExitOk;
            }

            Console.Out.WriteLine(Wire.Serialize(HelpPayload(registry, topic)));
            return ExitOk;
        }
        finally
        {
            registry.DisposeAsync().AsTask().GetAwaiter().GetResult();
        }
    }

    private static object HelpPayload(AdapterRegistry registry, string topic)
    {
        var parts = topic.Split('.', 2);
        var app = parts[0].ToLowerInvariant();

        if (!registry.Has(app)) throw new OpException($"没有应用 {app}{Suggest.For(app, registry.Names)}。可用：{string.Join(", ", registry.Names)}");

        var adapter = registry.Get(app);
        var pack = adapter.Pack;

        if (parts.Length == 1)
        {
            return new
            {
                app = pack.App,
                title = pack.Title,
                transport = pack.Transport,
                version = pack.Version,
                ops = pack.Ops.Select(kv => new { op = $"{pack.App}.{kv.Key}", kv.Value.Tier, kv.Value.Layer, kv.Value.Desc, kv.Value.Example }),
            };
        }

        var opName = parts[1].ToLowerInvariant();
        if (!pack.Ops.TryGetValue(opName, out var spec))
            throw new OpException($"{app} 没有 op {opName}{Suggest.For(opName, pack.Ops.Keys)}。可用：{string.Join(", ", pack.Ops.Keys)}");

        return new { op = $"{pack.App}.{opName}", spec.Tier, spec.Layer, spec.Desc, spec.Example, spec.Params };
    }

    /// <summary>给安装提示用的授权列表文本。</summary>
    private static string GrantsText(IReadOnlyList<string> items) =>
        items.Count == 0 ? "（一个都不允许）" : string.Join("、", items);

    /// <summary>从装饰器里取清单，供 hta apps 展示授权范围。</summary>
    private static Dictionary<string, List<string>>? GatedGrants(GatedAdapter gated)
    {
        var manifest = gated.Manifest;
        var result = new Dictionary<string, List<string>>();
        var fs = manifest.Grant("fs");
        if (fs is not null) result["fs"] = fs.ToList();
        var net = manifest.Grant("net");
        if (net is not null) result["net"] = net.ToList();
        return result.Count == 0 ? null : result;
    }

    private static object BuildAppsPayload(AdapterRegistry registry, bool withOps = false)
    {
        var rows = new List<object>();
        foreach (var adapter in registry.Materialize())
        {
            IReadOnlyList<string> targets;
            string? error = null;
            try
            {
                targets = adapter.ListTargetsAsync(CancellationToken.None).GetAwaiter().GetResult();
            }
            catch (Exception ex)
            {
                targets = Array.Empty<string>();
                error = OpEngine.Describe(ex);
            }

            rows.Add(new
            {
                app = adapter.Name,
                title = adapter.Pack.Title,
                transport = adapter.Pack.Transport,
                layer = adapter.Layer,
                version = adapter.Pack.Version,
                running = targets.Count > 0,
                targets,
                error,
                ops = adapter.Pack.Ops.Select(kv => $"{adapter.Name}.{kv.Key}:{kv.Value.Tier}").ToList(),
                // `hta apps --ops`：把每条 op 的说明/示例/参数一并给出，AI 一次调用即可拿到完整目录。
                opsRich = withOps
                    ? adapter.Pack.Ops.Select(kv => (object)new
                    {
                        op = $"{adapter.Name}.{kv.Key}",
                        tier = kv.Value.Tier,
                        layer = kv.Value.Layer,
                        desc = kv.Value.Desc,
                        example = kv.Value.Example,
                        @params = kv.Value.Params,
                    }).ToList()
                    : null,
                grants = adapter is GatedAdapter gated ? GatedGrants(gated) : null,
                // op → 需要的能力；没有 key 的 op 是纯计算。op 列表保持字符串格式，避免破坏已有调用方
                caps = adapter.Pack.Ops.Where(kv => kv.Value.Caps.Count > 0)
                                       .ToDictionary(kv => $"{adapter.Name}.{kv.Key}", kv => kv.Value.Caps),
                // 任务级做法与边界：AI 选路时先看这里，再挑 op
                recipes = adapter.Pack.Recipes.Select(r => new { task = r.Task, ops = r.Ops, r.Note }),
                gotchas = adapter.Pack.Gotchas.Count == 0 ? null : adapter.Pack.Gotchas,
                limits = adapter.Pack.Limits.Count == 0 ? null : adapter.Pack.Limits,
            });
        }

        return new { apps = rows };
    }

    // ---------- pdf ----------

    /// <summary>任意文档转 PDF（不经过 Office 进程）。docx / xlsx / pptx 都行。</summary>
    private static int CmdPdf(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var input = flags.Positional.FirstOrDefault();
        if (string.IsNullOrWhiteSpace(input))
            throw new OpException("用法: hta pdf <文件> [--out 输出.pdf]");

        var output = flags.Get("out") ?? flags.Get("o");
        var sw = Stopwatch.StartNew();
        var produced = PdfConverter.ConvertAsync(input, output, CancellationToken.None).GetAwaiter().GetResult();

        var payload = new Dictionary<string, object?>
        {
            ["ok"] = true,
            ["pdf"] = produced,
            ["bytes"] = new FileInfo(produced).Length,
            ["ms"] = sw.ElapsedMilliseconds,
        };
        Console.Out.WriteLine(JsonSerializer.Serialize(payload,
            new JsonSerializerOptions(Wire.Json) { WriteIndented = flags.Has("pretty") }));
        return ExitOk;
    }

    // ---------- audit ----------

    /// <summary>hta templates：列出模板目录，方便用户把模板放进去（--open 直接开资源管理器）。</summary>
    private static int CmdTemplates(string[] argv)
    {
        var open = argv.Any(a => a is "--open" or "-o");
        var dir = Templates.Dir;
        Console.Out.WriteLine($"模板目录：{dir}");
        if (!Directory.Exists(dir)) Console.Out.WriteLine("（目录还不存在——把模板文件放进去就会被认到，或者加 --open 让资源管理器建出来）");

        foreach (var kind in new[] { "word", "ppt", "excel" })
        {
            var list = Templates.List(kind);
            var label = kind switch { "word" => "Word", "ppt" => "PowerPoint", _ => "Excel" };
            Console.Out.WriteLine($"{label}（{list.Count}）：{(list.Count == 0 ? "—" : string.Join("、", list))}");
        }

        Console.Out.WriteLine("用法：{\"op\":\"word.open\",\"args\":{\"path\":\"artifacts/out.docx\",\"template\":\"月报\"}}");
        if (open)
        {
            Directory.CreateDirectory(dir);
            Process.Start(new ProcessStartInfo("explorer.exe", $"\"{dir}\"") { UseShellExecute = true });
        }

        return ExitOk;
    }
    private static int CmdAudit(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var limit = flags.GetInt("limit", 20);

        if (!File.Exists(HtaPaths.AuditFile))
        {
            Console.Out.WriteLine("(还没有审计记录)");
            return ExitOk;
        }

        // --request N：只把第 N 条（倒数）还原成请求看看，不执行。
        if (flags.Has("request"))
        {
            var index = flags.GetInt("request", 1);
            var entry = Audit.ReadReplay(index)
                        ?? throw new OpException($"没有第 {index} 条审计记录（hta audit --limit 20 看看有哪些）");
            Console.Error.WriteLine($"#{index} {entry.Ts}");
            Console.Out.WriteLine(Wire.Serialize(new { ts = entry.Ts, ops = entry.Ops, opts = entry.Opts }));
            return ExitOk;
        }

        // --replay N：重放第 N 条（倒数）。参数被脱敏/截断的记录会在 ReadReplay 里被拒。
        if (flags.Has("replay"))
        {
            var index = flags.GetInt("replay", 1);
            var entry = Audit.ReadReplay(index)
                        ?? throw new OpException($"没有第 {index} 条审计记录（hta audit --limit 20 看看有哪些）");

            var request = new OpRequest { Ops = entry.Ops, Opts = entry.Opts };
            if (flags.Has("dry-run")) request.Opts.DryRun = true;
            if (flags.Has("stop-on-error")) request.Opts.ContinueOnError = false;
            if (flags.Has("keep-open")) request.Opts.KeepOpen = true;
            if (flags.Has("no-spill")) request.Opts.DisableSpill = true;

            Console.Error.WriteLine($"重放第 {index} 条（{entry.Ts}，{entry.Ops.Count} 个 op，consent={request.Opts.Consent}）");
            return Emit(Execute(request, flags), flags);
        }

        var lines = File.ReadAllLines(HtaPaths.AuditFile);
        foreach (var line in lines.TakeLast(Math.Max(1, limit)))
            Console.Out.WriteLine(line);

        return ExitOk;
    }

    /// <summary>
    /// panic 标记：人不在键盘前时，AI 一旦跑飞，置上这个文件后续 op 全部拒绝。
    /// 不是热键（全局热键要占 Win32 注册表钩子，沙箱里也注册不上），走命令行最稳。
    /// </summary>
    private static int CmdPanic(string[] argv)
    {
        var flags = Flags.Parse(argv);

        if (flags.Has("clear"))
        {
            var removed = Panic.Clear();
            Console.Out.WriteLine(removed ? "panic 标记已清除，op 可以继续执行" : "本来就没有 panic 标记");
            return ExitOk;
        }

        var reason = flags.Get("reason");
        Panic.Raise(reason);
        Console.Out.WriteLine("已置 panic 标记：" + Panic.FilePath);
        Console.Out.WriteLine("后续 op 会被拒绝（dry-run 例外）；解除：hta panic --clear");
        return ExitOk;
    }

    /// <summary>
    /// 看本机策略（只读）：文件在哪、生效的是哪几档、禁了哪些 op / 能力。
    /// 写策略文件仍然要用户自己编辑——模型不该能给自己放权。
    /// </summary>
    private static int CmdPolicy(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var policy = Policy.Load();
        var exists = File.Exists(HtaPaths.PolicyFile);
        var unknown = policy.UnknownCapabilities();

        if (flags.Has("json"))
        {
            Console.Out.WriteLine(Wire.Serialize(new
            {
                file = HtaPaths.PolicyFile,
                exists,
                maxTier = policy.MaxTier,
                denyOps = policy.DenyOps,
                denyCapabilities = policy.DenyCapabilities,
                callerCheck = policy.CallerCheck,
                unknownCapabilities = unknown,
            }));
            return unknown.Count == 0 ? ExitOk : ExitOpFailed;
        }

        Console.Out.WriteLine(exists
            ? $"策略文件：{HtaPaths.PolicyFile}"
            : $"策略文件：{HtaPaths.PolicyFile}（还没写，现在全是默认值）");
        Console.Out.WriteLine($"  最大授权档：{policy.MaxTier}");
        Console.Out.WriteLine($"  禁用 op：{(policy.DenyOps.Count == 0 ? "（没有）" : string.Join("、", policy.DenyOps))}");
        Console.Out.WriteLine($"  禁用能力：{(policy.DenyCapabilities.Count == 0 ? "（没有）" : string.Join("、", policy.DenyCapabilities))}");
        Console.Out.WriteLine($"  调用方签名：{policy.CallerCheck}");

        if (unknown.Count > 0)
        {
            Console.Error.WriteLine(
                $"错误: denyCapabilities 里有不认识的能力：{string.Join("、", unknown)}；可用：{string.Join(" / ", Capabilities.Known)}");
            return ExitOpFailed;
        }

        Console.Out.WriteLine(
            "写法：{\"maxTier\":\"read\",\"denyOps\":[\"browser.eval\"],\"denyCapabilities\":[\"screen\",\"input\"],\"callerCheck\":\"warn\"}");
        return ExitOk;
    }

    // ---------- install ----------

    /// <summary>
    /// 把发布目录装到 %LOCALAPPDATA%\hta\app 并写安装清单；<c>--verify</c> 只核对，<c>--no-path</c> 不动 PATH。
    /// 安装位置固定、不读 HTA_HOME：状态可以搬，程序本身不该跟着 HTA_HOME 漂。
    /// </summary>
    private static int CmdInstall(string[] argv)
    {
        var flags = Flags.Parse(argv);

        if (flags.Has("verify"))
        {
            var manifest = InstallManifest.Load(Distribution.ManifestPath);
            var result = Distribution.Verify(manifest);
            var inPath = Distribution.PathContains(
                Environment.GetEnvironmentVariable("Path", EnvironmentVariableTarget.User), Distribution.BinDir);
            Console.Out.WriteLine($"安装位置：{manifest.BinDir}");
            Console.Out.WriteLine($"版本：{manifest.Version}（装于 {manifest.InstalledAt}，来源 {manifest.Source}）");
            Console.Out.WriteLine($"PATH：{(inPath ? "在用户 PATH 里" : "不在用户 PATH 里（装的时候用了 --no-path，或者后来被删了）")}");
            if (result.Missing.Count > 0 || result.Modified.Count > 0)
            {
                foreach (var rel in result.Missing) Console.Error.WriteLine($"缺失：{rel}");
                foreach (var rel in result.Modified) Console.Error.WriteLine($"被改过：{rel}");
                Console.Error.WriteLine("这套安装已经不完整。重装：hta install --source <发布目录>");
                return ExitOpFailed;
            }

            Console.Out.WriteLine($"安装完好：{manifest.Files.Count} 个文件都对得上"
                + (result.Extra.Count == 0
                    ? ""
                    : $"；另外有 {result.Extra.Count} 个清单外的文件（不算问题）：{string.Join("、", result.Extra.Take(5))}"));
            return ExitOk;
        }

        var source = flags.Get("source") ?? AppContext.BaseDirectory;
        var version = typeof(Program).Assembly.GetName().Version?.ToString(3) ?? "0.0.0";
        var installed = Distribution.Install(source, version, !flags.Has("no-path"), m => Console.Out.WriteLine("[hta] " + m));
        Console.Out.WriteLine($"[hta] 版本 {installed.Version}；清单：{Distribution.ManifestPath}");
        Console.Out.WriteLine("下一步：新开一个终端跑 hta doctor；装远端包用 hta pack remote add <名字> <目录或 URL>，再 hta pack install-remote <id>");
        return ExitOk;
    }

    private static int CmdUninstall(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var purge = flags.Has("purge");
        if (purge)
            Console.Out.WriteLine($"--purge：连状态一起删（{Distribution.RootDir}：apps、keys、token、audit、policy、clients 全没了）");

        var (pathChanged, removed) = Distribution.Uninstall(purge, m => Console.Error.WriteLine("[hta] " + m));
        Console.Out.WriteLine($"已卸载：{removed}" + (pathChanged ? "（顺手从用户 PATH 里删掉了）" : ""));
        if (!purge) Console.Out.WriteLine($"状态还留着：{Distribution.RootDir}（要连状态一起删加 --purge）");
        return ExitOk;
    }

    // ---------- autostart ----------

    /// <summary>
    /// 登录自启：<c>hta autostart on|off|status</c>。
    /// 往当前用户的 Run 键写一项，登录后拉起 <c>hta serve --hidden</c>；不需要管理员，也不弹控制台窗口。
    /// <c>--exe</c> 可以指定别的 hta.exe（默认用当前这个可执行文件）。
    /// </summary>
    private static int CmdAutostart(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var what = flags.Positional.Count > 0 ? flags.Positional[0].ToLowerInvariant() : "status";
        switch (what)
        {
            case "on":
            case "enable":
            case "true":
            case "1":
            {
                var exe = flags.Get("exe") ?? Environment.ProcessPath ?? Path.Combine(Distribution.BinDir, "hta.exe");
                Console.Out.WriteLine("[hta] " + Autostart.Enable(Path.GetFullPath(exe)));
                Console.Out.WriteLine("      登录后守护进程在后台起（窗口是藏起来的）；关掉用 hta autostart off，查状态用 hta autostart status");
                return ExitOk;
            }
            case "off":
            case "disable":
            case "false":
            case "0":
                Console.Out.WriteLine("[hta] " + Autostart.Disable());
                return ExitOk;
            case "status":
            {
                var enabled = Autostart.IsEnabled(out var detail);
                Console.Out.WriteLine((enabled ? "已打开" : "未打开") + "：" + detail);
                return ExitOk;
            }
            default:
                throw new OpException($"autostart 的用法是 on / off / status，不认识「{what}」");
        }
    }

    // ---------- upgrade ----------

    /// <summary>
    /// 在线升级：<c>hta upgrade [--check] [--from &lt;目录|URL&gt;]</c>。
    /// 不给 <c>--from</c> 就读环境变量 <c>HTA_UPDATE_FEED</c>；发布目录里要有 <c>release.json</c> 和升级包。
    /// 默认验签；<c>--allow-unsigned</c> 只给本地试装用，<c>--force</c> 允许重装同版本。
    /// </summary>
    private static int CmdUpgrade(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var feed = Upgrade.ResolveFeed(flags.Get("from"));

        if (flags.Has("check"))
        {
            var check = Upgrade.Check(feed, flags.Has("allow-unsigned"));
            if (flags.Has("json"))
            {
                Console.Out.WriteLine(Wire.Serialize(new
                {
                    installed = check.CurrentVersion,
                    available = check.Release.Version,
                    newer = check.Newer,
                    size = check.Release.Size,
                    releasedAt = check.Release.ReleasedAt,
                    notes = check.Release.Notes,
                }));
                return ExitOk;
            }
            Console.Out.WriteLine($"当前版本：{check.CurrentVersion}");
            Console.Out.WriteLine($"源上版本：{check.Release.Version}（{check.Release.ReleasedAt}）");
            Console.Out.WriteLine(check.Newer
                ? $"可以升级，包大小 {check.Release.Size} 字节。执行：hta upgrade{(flags.Get("from") is { } f ? $" --from {f}" : "")}"
                : "已经是最新版本（要重装当前版本加 --force）");
            return ExitOk;
        }

        if (!flags.Has("yes"))
            Console.Out.WriteLine("[hta] 未加 --yes：这次只检查，不动磁盘。确认要装就加 --yes");

        var check2 = Upgrade.Check(feed, flags.Has("allow-unsigned"));
        if (!check2.Newer && !flags.Has("force"))
            throw new OpException($"已经是最新版本（{check2.CurrentVersion} ≥ {check2.Release.Version}）；要重装当前版本加 --force");
        if (!flags.Has("yes"))
        {
            Console.Out.WriteLine($"[hta] 将升级 {check2.CurrentVersion} → {check2.Release.Version}（{check2.Release.Size} 字节）");
            return ExitOk;
        }

        var (from, to, manifest) = Upgrade.Apply(
            feed,
            flags.Has("allow-unsigned"),
            flags.Has("force"),
            log: m => Console.Out.WriteLine("[hta] " + m));
        Console.Out.WriteLine($"[hta] 已升级：{from} → {to}；{manifest.Files.Count} 个文件，装在 {manifest.BinDir}");
        Console.Out.WriteLine("提示：正在运行的旧守护进程不会自动换，重启它（hta panic 或关掉后重新 hta serve）才用上新版本");
        return ExitOk;
    }

    // ---------- serve ----------
    private static int CmdServe(string[] argv)
    {
        var flags = Flags.Parse(argv);
        HtaPaths.Ensure();
        var token = EnsureToken();

        // 登录自启用它：控制台窗口藏起来，日志照旧写 stderr / 日志文件。
        if (flags.Has("hidden"))
            ConsoleWindow.Hide();

        var withHttp = flags.Has("http");
        var port = flags.GetInt("port", 9325);
        var maxConsent = flags.Get("allow");
        var serveApps = (flags.Get("apps") ?? "")
            .Split(",", StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

        // 管道用共享 token：同一用户下任何进程都能拿到它，token 回答不了"是谁在驱动桌面"。
        // callerCheck 拿管道对端的 pid → 映像路径 → Authenticode 签名，是 token 之外的第二层。
        // 默认 off：本机脚本、dotnet 直接跑的 dll 多数没签名，一上来就 require 会把正常用法打死。
        var policy = Policy.Load();
        var callerCheck = CallerCheck.Normalize(flags.Get("caller-check") ?? policy.CallerCheck);
        if (callerCheck != "off")
        {
            Console.Error.WriteLine(callerCheck == "require"
                ? "调用方签名：require（管道调用方没有可验证的 Authenticode 签名就拒绝）"
                : "调用方签名：warn（没有签名的调用方只记日志，仍然放行）");
            LogServe($"callerCheck={callerCheck}：管道调用方要验 Authenticode 签名");
        }

        Console.Error.WriteLine($"hta 守护进程已启动（管道 {HtaPaths.PipeName}{(withHttp ? $"，HTTP 127.0.0.1:{port}" : "")}）。Ctrl+C 退出。");
        Console.Error.WriteLine($"token 文件：{HtaPaths.TokenFile}");
        Console.Error.WriteLine($"日志：{ServeLogFile}");
        if (maxConsent is not null) Console.Error.WriteLine($"授权上限：{maxConsent}（客户端写更高也会被降到这里）");
        LogServe($"serve 启动 pid={Environment.ProcessId}" + (withHttp ? $"，HTTP 端口 {port}" : ""));

        var registry = BuildRegistry();
        // --keep-open：守护进程退出时也留着 Excel/Chrome，让下次 serve/mcp 直接 attach 复用。
        // 在跑的过程中本来就常驻复用，这个开关只管"退出时收不收拾"。
        registry.KeepOpen = flags.Has("keep-open");
        Environment.SetEnvironmentVariable("HTA_KEEP_OPEN", registry.KeepOpen ? "1" : null);
        if (registry.KeepOpen) LogServe("--keep-open：退出时保留应用进程");
        // --allow 既是路由器的上限，也是引擎自己的上限；少了后半段，destructive op 会被引擎拒掉。
        var engine = new OpEngine(registry, policy.AtLeast(maxConsent));

        // COM 对象属于创建它的 apartment，线程一退出 apartment 就被拆掉，
        // 之后再用那个 RCW 就是 "COM object that has been separated from its underlying RCW cannot be used."。
        // 所以：预热、每次执行、退出时回收，全部排到同一个活到进程结束的 STA 线程上。
        var com = new StaDispatcher();

        // 守护进程是常驻的，"这次是新起 Excel 还是附着到已有的"是排查冷启动的唯一线索
        ApplyTrace(registry, message => LogServe("[excel] " + message));

        var router = new WireRouter(token, registry, engine, com,
            () => BuildAppsPayload(registry),
            topic => string.IsNullOrWhiteSpace(topic) ? new { usage = HelpText } : HelpPayload(registry, topic),
            maxConsent,
            LogServe,
            Clients.Load(),
            serveApps);

        StartPrewarm(registry, com, flags.Has("prewarm"));

        HttpBroker? broker = null;
        if (withHttp)
        {
            try
            {
                broker = new HttpBroker(router, port, LogServe);
                broker.Start();
            }
            catch (Exception ex)
            {
                broker = null;
                Console.Error.WriteLine($"HTTP 通道没起来（端口 {port}）：{ex.Message}");
                LogServe("HTTP 启动失败：" + ex.Message);
            }
        }

        var pipeLoop = Task.Run(() => PipeLoop(router, registry, com, callerCheck));

        router.Stopped.Wait();
        LogServe("serve 退出");

        broker?.Dispose();

        // 管道循环还卡在 WaitForConnection 上：连一次自己，把它叫醒后它会看到 Stopped 退出
        try
        {
            using var wake = new NamedPipeClientStream(".", HtaPaths.PipeName, PipeDirection.InOut);
            wake.Connect(300);
        }
        catch
        {
            // 已经退了，或管道不在了
        }

        try { pipeLoop.Wait(3000); } catch { }

        try
        {
            com.Run(() =>
            {
                registry.DisposeAsync().AsTask().GetAwaiter().GetResult();
                return true;
            });
        }
        catch (Exception ex)
        {
            LogServe("回收实例时出错：" + ex.Message);
        }

        return ExitOk;
    }

    /// <summary>把冷启动的等待挪到用户还没发请求的时候。失败只记日志，不影响请求。</summary>
    /// <summary>
    /// 预热：进程一起来就把 Excel/Word/PowerPoint 全拉起来并等它们能接活，省掉第一条任务的冷启动。
    /// </summary>
    /// <remarks>
    /// 默认**不开**：它会让 `hta serve` 刚起来就把机器上三个 Office 全启动一遍——用户明明只想跑剪贴板
    /// 也要等它们占内存；能用多少应用不确定时还容易把内存吃满。要这份速度就在命令里显式写
    /// <c>--prewarm</c>（或设 HTA_PREWARM=1），并且可以用 <c>--apps excel,word</c> 只预热要用到的。
    /// </remarks>
    private static void StartPrewarm(AdapterRegistry registry, StaDispatcher com, bool enabled)
    {
        if (!enabled) return;
        if (Environment.GetEnvironmentVariable("HTA_NO_PREWARM") is not null) return;

        _ = Task.Run(() =>
        {
            try
            {
                com.Run(() =>
                {
                    registry.PrewarmAll();
                    return true;
                });
                LogServe("预热：已拉起宿主应用，接着等它真能接活（Excel 可能要几十秒）");

                var watch = Stopwatch.StartNew();
                var results = com.Run(() => registry.WarmAllAsync().GetAwaiter().GetResult());
                LogServe($"预热完成 {watch.ElapsedMilliseconds}ms：" +
                         string.Join(", ", results.Select(kv => $"{kv.Key}={(kv.Value ? "就绪" : "失败")}")));
            }
            catch (Exception ex)
            {
                LogServe("预热失败：" + ex.Message);
            }
        });
    }

    /// <summary>管道接受循环：一条连接一行 JSON，跑完继续等下一轮。</summary>
    /// <param name="callerCheck">off / warn / require：对端签名检查（见 <see cref="CallerIdentity"/>）。</param>
    private static void PipeLoop(WireRouter router, AdapterRegistry registry, StaDispatcher com, string callerCheck)
    {
        while (!router.Stopped.IsSet)
        {
            try
            {
                using var server = new NamedPipeServerStream(
                    HtaPaths.PipeName,
                    PipeDirection.InOut,
                    1,
                    PipeTransmissionMode.Byte,
                    PipeOptions.CurrentUserOnly);

                server.WaitForConnection();
                if (router.Stopped.IsSet) return;

                using var reader = new StreamReader(server, Encoding.UTF8, detectEncodingFromByteOrderMarks: false,
                    bufferSize: 1024, leaveOpen: true);
                using var writer = new StreamWriter(server, new UTF8Encoding(false), 1024, leaveOpen: true) { AutoFlush = true };

                var line = reader.ReadLine();
                if (!string.IsNullOrWhiteSpace(line))
                {
                    // 先把请求读干净再拒绝：客户端是写完再读回包的，留半截数据在管道里它会看不到错误。
                    if (callerCheck != "off")
                    {
                        var caller = CallerIdentity.ForPipe(server.SafePipeHandle);
                        var reject = CallerCheck.Reject(callerCheck, caller);
                        LogServe($"管道调用方：{caller.Describe()}" + (reject is null ? "" : "（按 callerCheck 拒绝）"));
                        if (reject is not null)
                        {
                            writer.WriteLine(Wire.Serialize(new { ok = false, error = reject }));
                            continue;
                        }
                    }

                    var reply = router.Handle(line);
                    if (!string.IsNullOrEmpty(reply)) writer.WriteLine(reply);
                }

                // 一轮跑完 Excel 可能已经崩了（这台机器是 OFFICE_MODULE_VERSION_MISMATCH），
                // 在这里补一次预热，让下一条命令仍然是热的。应用还活着时这里是空操作。
                if (!router.Stopped.IsSet)
                {
                    com.Run(() =>
                    {
                        registry.PrewarmAll();
                        return true;
                    });
                }
            }
            catch (IOException ex)
            {
                // 客户端半路跑掉是常态，不能让一条坏连接把整个守护进程带走
                LogServe("连接异常：" + ex.Message);
            }
            catch (ObjectDisposedException)
            {
                // 管道已经关了，重开一个
            }
            catch (Exception ex)
            {
                LogServe("处理请求时出错：" + ex);
                Console.Error.WriteLine($"处理请求时出错（已记录到 {ServeLogFile}）：{ex.Message}");
            }
        }
    }
    private static string ServeLogFile => Path.Combine(HtaPaths.Root, "serve.log");

    private static void LogServe(string message)
    {
        try
        {
            var path = ServeLogFile;
            // 别让日志无限长；超过 1MB 就重开一份
            var info = new FileInfo(path);
            if (info.Exists && info.Length > 1 << 20) File.Delete(path);
            File.AppendAllText(path, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} {message}{Environment.NewLine}");
        }
        catch
        {
            // 日志写不进去也不能影响服务
        }
    }

    private static string EnsureToken()
    {
        if (File.Exists(HtaPaths.TokenFile))
        {
            var existing = File.ReadAllText(HtaPaths.TokenFile).Trim();
            if (existing.Length > 0) return existing;
        }

        var token = Convert.ToBase64String(System.Security.Cryptography.RandomNumberGenerator.GetBytes(24))
            .Replace("+", "-").Replace("/", "_").TrimEnd('=');
        File.WriteAllText(HtaPaths.TokenFile, token);
        return token;
    }

    /// <summary>
    /// 这个调用方自己的 token：--token 显式给 > HTA_TOKEN 环境变量 > 本机 token 文件（单 token 全权模式）。
    /// 登记过客户端（clients.json）后，每个 harness 应该用它自己被发的 token，而不是读服务端那份。
    /// </summary>
    private static string ClientToken(Flags flags) =>
        flags.Get("token")
        ?? Environment.GetEnvironmentVariable("HTA_TOKEN")
        ?? ReadToken();
    private static string ReadToken()
    {
        if (!File.Exists(HtaPaths.TokenFile))
            throw new OpException($"找不到 token 文件 {HtaPaths.TokenFile}，守护进程可能没启动");
        return File.ReadAllText(HtaPaths.TokenFile).Trim();
    }

    // ---------- 执行 ----------

    private static OpResponse Execute(OpRequest request, Flags flags)
    {
        if (flags.Has("via-pipe") || flags.Has("via-http")) return ExecuteViaWire(request, flags);

        var registry = BuildRegistry();
        registry.KeepOpen = request.Opts.KeepOpen;
        // 应用包实际跑在 --app-host 子进程里：开关得往下传，否则子进程退出时照样 Quit Excel。
        // 环境变量是最短的路——子进程由本进程拉起，天然继承。
        Environment.SetEnvironmentVariable("HTA_KEEP_OPEN", request.Opts.KeepOpen ? "1" : null);
        try
        {
            // 命令行显式授权（--allow-write / --allow-destructive）要一起抬引擎上限；
            // 只认策略文件、不认操作者的旗标，就会出现「写了 --allow-destructive 还卡在 mutate」。
            var engine = new OpEngine(registry, Policy.Load().AtLeast(Consent(flags)));
            var response = engine.RunAsync(request, CancellationToken.None).GetAwaiter().GetResult();

            if (request.Opts.KeepOpen)
            {
                // 收尾行为变了必须让人看得见，否则下次跑会以为是"没关干净"。
                var apps = AppsIn(request);
                Console.Error.WriteLine(apps.Length == 0
                    ? "[hta] --keep-open：不回收本次拉起的应用进程（下次 attach 复用）"
                    : $"[hta] --keep-open：{string.Join("、", apps)} 的进程保留运行，下次跑会 attach 复用；要结束就手动关掉它们");
            }

            return response;
        }
        finally
        {
            registry.DisposeAsync().AsTask().GetAwaiter().GetResult();
        }
    }

    private static string[] AppsIn(OpRequest request) =>
        request.Ops.Select(o => o.Op.Split('.', 2)[0].ToLowerInvariant()).Distinct().ToArray();

    private static OpResponse ExecuteViaWire(OpRequest request, Flags flags)
    {
        var envelope = new WireRequest
        {
            Command = "run",
            Token = ClientToken(flags),
            Ops = request.Ops,
            Opts = request.Opts,
        };

        var line = Wire.Serialize(envelope);
        var reply = flags.Has("via-http") ? SendHttp(line, flags) : SendLine(line);

        return JsonSerializer.Deserialize<OpResponse>(reply, Wire.Json)
               ?? throw new OpException("守护进程返回了空响应");
    }

    /// <summary>
    /// 走 HTTP。HTTP 通道存在的理由只有一个：沙箱里的 harness 进程碰不到用户的命名管道，
    /// 但能连 127.0.0.1。默认端口和 serve 的 --port 一致，也可用 --url 或 HTA_HTTP_URL 覆盖。
    /// </summary>
    private static string SendHttp(string line, Flags flags)
    {
        var baseUrl = (flags.Get("url")
                       ?? Environment.GetEnvironmentVariable("HTA_HTTP_URL")
                       ?? "http://127.0.0.1:9325").TrimEnd('/');

        using var client = new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
        using var message = new HttpRequestMessage(HttpMethod.Post, baseUrl + "/rpc");
        message.Headers.Add("X-HTA-Token", ClientToken(flags));
        message.Content = new StringContent(line, new UTF8Encoding(false), "application/json");

        try
        {
            using var response = client.Send(message);
            var body = new StreamReader(response.Content.ReadAsStream()).ReadToEnd();
            if (!response.IsSuccessStatusCode)
                throw new OpException($"守护进程返回 HTTP {(int)response.StatusCode}：{body}");
            return body;
        }
        catch (HttpRequestException ex)
        {
            throw new OpException($"连不上 {baseUrl} 的守护进程（先 hta serve --http）：{ex.Message}");
        }
    }

    private static string SendLine(string line)
    {
        using var client = Connect();

        // 包装器不能关底层管道：reader 先 dispose 会把 client 的句柄关掉，
        // 轮到 writer dispose 时就抛「Cannot access a closed pipe」。
        using var writer = new StreamWriter(client, new UTF8Encoding(false), 1024, leaveOpen: true) { AutoFlush = true };
        using var reader = new StreamReader(client, Encoding.UTF8, detectEncodingFromByteOrderMarks: false,
            bufferSize: 1024, leaveOpen: true);

        writer.WriteLine(line);

        var reply = reader.ReadLine();
        if (reply is null)
            throw new OpException($"守护进程断开连接，没有返回结果（看 {ServeLogFile}）");
        return reply;
    }

    /// <summary>
    /// 连守护进程。管道同一时刻只服务一个客户端，所以「守护进程正跑着上一条请求」
    /// 和「守护进程压根没启动」在客户端看起来一模一样（都是连不上）。
    /// 既然 token 文件存在就说明它至少启动过，这里就耐心排队等，而不是 1.5 秒就判死。
    /// </summary>
    private static NamedPipeClientStream Connect()
    {
        var budgetMs = int.TryParse(Environment.GetEnvironmentVariable("HTA_PIPE_WAIT_MS"), out var custom) && custom > 0
            ? custom
            : 180_000;

        var waited = 0;
        var hinted = false;

        while (true)
        {
            var client = new NamedPipeClientStream(".", HtaPaths.PipeName, PipeDirection.InOut);
            try
            {
                client.Connect(1000);
                return client;
            }
            catch (TimeoutException)
            {
                client.Dispose();
                waited += 1000;

                if (!hinted && waited >= 5000)
                {
                    Console.Error.WriteLine(
                        $"守护进程暂时没响应，继续等（同一时刻只处理一条请求，最多等 {budgetMs / 1000} 秒；" +
                        "想立刻放弃就设 HTA_PIPE_WAIT_MS=3000）…");
                    hinted = true;
                }

                if (waited >= budgetMs)
                    throw new OpException(
                        $"连不上守护进程（管道 {HtaPaths.PipeName}，等了 {budgetMs / 1000} 秒）。" +
                        $"可能是没启动 hta serve、它正忙着、或者它崩了 —— 看 serve 窗口或 {ServeLogFile}。");
            }
            catch
            {
                client.Dispose();
                throw;
            }
        }
    }

    // ---------- doctor ----------

    /// <summary>
    /// 体检：把"这台机器为什么跑不动"里最常见、最容易被误判成程序 bug 的几件事一次列清楚。
    /// </summary>
    private static int CmdDoctor(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var (payload, failed) = BuildDoctorPayload();

        var options = flags.Has("pretty")
            ? new JsonSerializerOptions(Wire.Json) { WriteIndented = true }
            : Wire.Json;

        Console.Out.WriteLine(JsonSerializer.Serialize(payload, options));
        return failed ? ExitOpFailed : ExitOk;
    }

    /// <summary>体检：事实 + 问题清单。命令行与 MCP 工具共用同一份。</summary>
    private static (object Payload, bool Failed) BuildDoctorPayload()
    {
        var facts = new List<string>();
        var problems = new List<string>();

        // 沙箱里跑（Low）是"Excel 起不来、写不进文件"的第一嫌疑，而且重试不会好。
        facts.Add($"integrity={Integrity.Current()}");
        if (Integrity.IsLow())
            problems.Add("当前进程是低完整性：Excel 会被降权、几十秒不出窗口，普通目录也写不进去。多半是 hta.exe 在沙箱里编译出来、带了 Low 完整性标签——scripts\\hta.cmd 会先复制到 %LOCALAPPDATA%\\hta\\bin 再运行（副本是 Medium）；直接跑 exe 才会踩到这个坑");

        var serving = false;
        try
        {
            using var probe = new NamedPipeClientStream(".", HtaPaths.PipeName, PipeDirection.InOut);
            probe.Connect(800);
            serving = true;
        }
        catch
        {
            serving = false;
        }
        facts.Add($"serve={(serving ? "在（--via-pipe 可用）" : "没在跑（现在只能进程内执行）")}");

        var exe = OfficeLocator.FindExcelExe();
        string? exeVersion = null;
        string? intlVersion = null;

        if (exe is null)
        {
            problems.Add("找不到 EXCEL.EXE：Excel 适配器不可用");
        }
        else
        {
            exeVersion = FileVersion(exe);
            facts.Add($"excel={exe}");
            facts.Add($"excel.version={exeVersion}");

            var intl = Path.Combine(Path.GetDirectoryName(exe)!, "XLINTL32.COMMON.DLL");
            if (File.Exists(intl))
            {
                intlVersion = FileVersion(intl);
                facts.Add($"xlintl.version={intlVersion}");
            }

            if (exeVersion is not null && intlVersion is not null && exeVersion != intlVersion)
                problems.Add($"Office 模块版本不一致：EXCEL.EXE {exeVersion} / XLINTL32.COMMON.DLL {intlVersion}" +
                             "——会让 Excel 启动慢到几十秒，并且每次跑完就崩");
        }

        var running = Process.GetProcessesByName("EXCEL");
        facts.Add(running.Length == 0
            ? "excel.processes=0"
            : $"excel.processes={running.Length}（{string.Join(", ", running.Select(p => "pid=" + p.Id))}）");

        var soffice = PdfConverter.Find();
        facts.Add($"soffice={soffice ?? "(没找到)"}");
        if (soffice is null)
            problems.Add("没找到 LibreOffice：export_pdf / hta pdf 不可用（装一个或设 HTA_SOFFICE）");

        facts.Add($"htaHome={HtaPaths.Root}");
        facts.Add($"audit={(File.Exists(HtaPaths.AuditFile) ? File.ReadLines(HtaPaths.AuditFile).Count() + " 条" : "(还没有记录)")}");

        // 策略是"为什么这个 op 被拒"的另一个常见原因，和档位无关时最容易被漏看。
        var policy = Policy.Load();
        facts.Add(File.Exists(HtaPaths.PolicyFile)
            ? $"policy={HtaPaths.PolicyFile}"
            : "policy=(没写，用默认 maxTier=mutate)");
        try { Tiers.Parse(policy.MaxTier); }
        catch (OpException ex) { problems.Add($"policy.json 的 maxTier 不认识：{ex.Message}"); }
        facts.Add($"policy.maxTier={policy.MaxTier}");
        if (policy.DenyOps.Count > 0) facts.Add($"policy.denyOps={string.Join(",", policy.DenyOps)}");
        if (policy.DenyCapabilities.Count > 0)
            facts.Add($"policy.denyCapabilities={string.Join(",", policy.DenyCapabilities)}");
        if (!string.Equals(policy.CallerCheck, "off", StringComparison.OrdinalIgnoreCase) && policy.CallerCheck.Length > 0)
            facts.Add($"policy.callerCheck={policy.CallerCheck}");
        var unknownCaps = policy.UnknownCapabilities();
        if (unknownCaps.Count > 0)
            problems.Add($"policy.json 的 denyCapabilities 里有不认识的能力：{string.Join("、", unknownCaps)}" +
                         $"（可用：{string.Join(" / ", Capabilities.Known)}）——拼错的名字不会生效，等于没禁");

        // 已装的包、档位、授权范围与隔离队列——「为什么这个 op 被拒 / 一直等」基本都能在这几行看出来。
        var (packFacts, packProblems) = DoctorPacks.Collect();
        facts.AddRange(packFacts);
        problems.AddRange(packProblems);

        var payload = new { ok = problems.Count == 0, facts, problems };
        return (payload, problems.Count > 0);
    }

    private static string? FileVersion(string path)
    {
        try { return System.Diagnostics.FileVersionInfo.GetVersionInfo(path).FileVersion; }
        catch { return null; }
    }

    // ---------- client（登记调用方身份） ----------

    private static int CmdClient(string[] argv)
    {
        var sub = argv.Length > 0 ? argv[0].ToLowerInvariant() : "list";
        var rest = argv.Length > 0 ? argv[1..] : argv;

        switch (sub)
        {
            case "list":
            {
                var clients = Clients.Load();
                if (clients.Count == 0)
                {
                    Console.Out.WriteLine("(还没有登记客户端，当前是单 token 全权模式；用 hta client add <名字> --apps excel --allow read 收紧)");
                    return ExitOk;
                }

                Console.Out.WriteLine(Wire.Serialize(new
                {
                    clients = clients.Select(c => new { name = c.Name, apps = c.Apps, allow = c.Allow }),
                }));
                return ExitOk;
            }

            case "add":
            {
                var flags = Flags.Parse(rest);
                var name = flags.Positional.FirstOrDefault();
                if (name is null)
                {
                    Console.Error.WriteLine("用法：hta client add <名字> [--apps excel,word] [--allow read|mutate|destructive]");
                    return ExitUsage;
                }

                var apps = (flags.Get("apps") ?? "")
                    .Split(",", StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);

                var profile = Clients.Add(name, apps, flags.Get("allow"));

                Console.Error.WriteLine($"客户端 {profile.Name} 已登记（apps={(profile.Apps.Count == 0 ? "不限制" : string.Join(",", profile.Apps))}，allow={profile.Allow ?? "跟随服务端"}）。");
                Console.Error.WriteLine("token 只显示这一次，交给对应客户端：");
                Console.Out.WriteLine(profile.Token);
                return ExitOk;
            }

            case "rotate":
            {
                var flags = Flags.Parse(rest);
                var name = flags.Positional.FirstOrDefault();
                if (name is null)
                {
                    Console.Error.WriteLine("用法：hta client rotate <名字>");
                    return ExitUsage;
                }

                ClientProfile profile;
                try { profile = Clients.Rotate(name); }
                catch (OpException ex) { Console.Error.WriteLine(ex.Message); return ExitUsage; }

                Console.Error.WriteLine($"客户端 {profile.Name} 换了新 token，旧 token 立刻失效（正在跑的 serve 每次请求都会重读 clients.json，不用重启）。");
                Console.Error.WriteLine("新 token 只显示这一次：");
                Console.Out.WriteLine(profile.Token);
                return ExitOk;
            }

            case "rm":
            case "remove":
            {
                var flags = Flags.Parse(rest);
                var name = flags.Positional.FirstOrDefault();
                if (name is null)
                {
                    Console.Error.WriteLine("用法：hta client rm <名字>");
                    return ExitUsage;
                }

                if (!Clients.Remove(name))
                {
                    Console.Error.WriteLine($"没有叫 {name} 的客户端");
                    return ExitUsage;
                }

                Console.Out.WriteLine($"已删除 {name}");
                return ExitOk;
            }

            default:
                Console.Error.WriteLine("用法：hta client list | add <名字> [--apps ...] [--allow ...] | rotate <名字> | rm <名字>");
                return ExitUsage;
        }
    }
    private static int CmdToken(string[] argv)
    {
        var sub = argv.Length > 0 ? argv[0].ToLowerInvariant() : "show";
        switch (sub)
        {
            case "show":
            case "get":
            {
                if (!File.Exists(HtaPaths.TokenFile))
                {
                    Console.Error.WriteLine($"还没有 token 文件（{HtaPaths.TokenFile}）。跑一次 serve 会自动生成。");
                    return ExitUsage;
                }

                Console.Out.WriteLine(File.ReadAllText(HtaPaths.TokenFile).Trim());
                return ExitOk;
            }

            case "rotate":
            case "new":
            {
                var token = Clients.RotateServerToken();
                Console.Error.WriteLine("服务端 token 已换新。没有 clients.json 时所有调用方都用这一枚；正在跑的 serve 手里还是旧的，要重跑一次 serve 才生效。");
                Console.Out.WriteLine(token);
                return ExitOk;
            }

            default:
                Console.Error.WriteLine("用法：hta token show | rotate");
                return ExitUsage;
        }
    }

    private static int CmdPing(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var line = Wire.Serialize(new WireRequest { Command = "ping", Token = ClientToken(flags) });
        var reply = flags.Has("via-http") ? SendHttp(line, flags) : SendLine(line);
        Console.Out.WriteLine(reply);
        return ExitOk;
    }

    /// <summary>预热：先把宿主应用拉起来，把冷启动的等待挪到用户还没发请求的时候。</summary>
    private static int CmdWarm(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var registry = BuildRegistry();
        registry.PrewarmAll();

        if (!flags.Has("wait"))
        {
            Console.Out.WriteLine("{\"ok\":true,\"warmed\":true,\"waited\":false,\"hint\":\"只起了进程；要等到能接活请加 --wait\"}");
            return ExitOk;
        }

        var watch = Stopwatch.StartNew();
        var results = registry.WarmAllAsync().GetAwaiter().GetResult();
        var payload = new
        {
            ok = results.Values.All(v => v),
            waited = true,
            ms = watch.ElapsedMilliseconds,
            apps = results,
        };
        Console.Out.WriteLine(JsonSerializer.Serialize(payload, Wire.Json));
        return payload.ok ? ExitOk : ExitOpFailed;
    }

    // ---------- mcp（给 AI harness 用的 stdio 服务端） ----------

    private const string McpInstructions = """
        你是通过 HTA 操作桌面软件的助手。工作方式：
        1. 先调 hta_apps：看装了什么包、每个包有哪些 op（字符串形如 excel.read:read，冒号后是档位 read/mutate/destructive）、配方（recipes）与注意事项（gotchas/limits）。
        2. 参数拿不准就调 hta_help（如 excel.chart），它给出说明、示例与参数表；只查 Excel 对象模型用 hta_discover。
        3. 用 hta_run 执行：ops 是数组，每项 {"op":"excel.open","args":{...}}，按顺序执行，后一步能看到前一步的结果。
        4. 写文件/改文档要 allowWrite=true；删除、覆盖、关闭未保存的文件要 allowDestructive=true。只读业务用默认值，档位不够时 HTA 会明确拒绝，别猜。
        5. 返回里 ok 表示整批是否都成功；results[] 逐条给 status（ok/dry/error）、data 与 error。出错先读 error 原文。
        6. 桌面应用是共享资源：打开的工作簿/文档记得在同一批里关掉；别对同一个文件同时开两个会话。
        """;

    private const string McpUsage = """
        hta mcp serve —— 给 AI harness 用的 MCP 服务端（stdio，一行一条 JSON-RPC 2.0 消息）

        工具：hta_apps / hta_help / hta_discover / hta_run / hta_doctor
        --keep-open：MCP 会话结束时保留本次拉起的 Excel/Chrome（默认关掉）。
        接法（Claude Code / Claude Desktop / Codex 的 mcpServers）：
          {"mcpServers":{"hta":{"command":"hta","args":["mcp","serve"]}}}
        用仓库里的包装器时：
          {"mcpServers":{"hta":{"command":"powershell","args":["-NoProfile","-ExecutionPolicy","Bypass","-File","<repo>\\scripts\\hta.cmd","mcp","serve"]}}}
        """;

    private static int CmdMcp(string[] argv)
    {
        var flags = Flags.Parse(argv);
        var sub = flags.Positional.FirstOrDefault()?.ToLowerInvariant();

        if (sub is "--help" or "-h" or "help")
        {
            Console.Out.WriteLine(McpUsage);
            return ExitOk;
        }

        if (sub is not null and not "" and not "serve")
            throw new OpException($"mcp 不认识 {sub}。用法: hta mcp serve [--keep-open]");

        return McpServe(flags.Has("keep-open"));
    }

    private static int McpServe(bool keepOpen = false)
    {
        var stdin = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false));
        var stdout = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true, NewLine = "\n" };

        AdapterRegistry? registry = null;
        try
        {
            var server = new McpServer(BuildMcpTools(() => registry ??= BuildRegistry()), "hta", "0.1.0", McpInstructions);
            Console.Error.WriteLine($"[hta] MCP 就绪（stdio；{server.Tools.Count} 个工具：{string.Join("、", server.Tools.Select(t => t.Name))}）");

            string? line;
            while ((line = stdin.ReadLine()) is not null)
            {
                var reply = server.HandleLine(line);
                if (reply is not null) stdout.WriteLine(reply);
            }

            return ExitOk;
        }
        finally
        {
            if (registry is not null)
            {
                // 会话结束：默认把本次拉起的 Excel/Chrome 一并关掉；--keep-open 则留着给下次 attach。
                registry.KeepOpen = keepOpen;
                Environment.SetEnvironmentVariable("HTA_KEEP_OPEN", keepOpen ? "1" : null);
                registry.DisposeAsync().AsTask().GetAwaiter().GetResult();
            }
        }
    }

    private static McpTool[] BuildMcpTools(Func<AdapterRegistry> registry) => new[]
    {
        new McpTool(
            "hta_apps",
            "列出已安装的应用包：每个包有哪些 op（含档位）、配方、注意事项与授权范围。ops=true 时每个 op 还带 desc/example/params，一次调用即得完整目录。选 op 之前先调这个。",
            ObjectSchema(new[] { ("ops", "boolean", "可选：true 时每个 op 附带说明、示例与参数声明（目录更全，也更大）") }),
            Safe(args => McpToolResult.Json(BuildAppsPayload(registry(), Flag(args, "ops"))))),

        new McpTool(
            "hta_help",
            "查一个 op 或一个包的说明：参数、示例、档位。topic 写 excel.chart 查 op，写 excel 查整包。",
            ObjectSchema(new[] { ("topic", "string", "op 名（如 excel.chart）或包名（如 excel）") }, "topic"),
            Safe(args => McpToolResult.Json(HelpPayload(registry(), Str(args, "topic"))))),

        new McpTool(
            "hta_discover",
            "在 Excel 对象模型目录里按中文/英文关键词检索类型与成员（只 Excel 有目录），返回签名、读写属性与常量值。",
            ObjectSchema(new[]
            {
                ("app", "string", "包名，目前只有 excel"),
                ("query", "string", "关键词，如 柱状图 / ChartType / 数据标签"),
                ("limit", "number", "可选：最多返回多少个类型，默认 20"),
            }, "app", "query"),
            Safe(args => McpToolResult.Json(DiscoverPayload(
                Str(args, "app").ToLowerInvariant(),
                Str(args, "query"),
                Int(args, "limit", 20))))),

        new McpTool(
            "hta_run",
            "执行一批 op（按顺序）。默认只读；改文件要 allowWrite=true，删除/覆盖要 allowDestructive=true。返回 {ok,results,cost}。",
            RunToolSchema(),
            Safe(args => RunFromTool(args, registry))),

        new McpTool(
            "hta_doctor",
            "体检：完整性级别、守护进程、Excel/LibreOffice 路径与版本、已装包与授权、审计条数。跑不动时先调这个。",
            ObjectSchema(Array.Empty<(string Name, string Type, string Desc)>()),
            Safe(_ => McpToolResult.Json(BuildDoctorPayload().Payload))),
    };

    private static McpToolResult RunFromTool(JsonElement args, Func<AdapterRegistry> registry)
    {
        if (!args.TryGetProperty("ops", out var opsElement) || opsElement.ValueKind != JsonValueKind.Array)
            throw new OpException("ops 必须是数组：[{\"op\":\"excel.open\",\"args\":{...}}]");

        var ops = opsElement.Deserialize<List<OpCall>>(Wire.Json) ?? new List<OpCall>();
        if (ops.Count == 0) throw new OpException("ops 是空的：至少要有一个 op");

        var consent = Flag(args, "allowDestructive") ? "destructive"
            : Flag(args, "allowWrite") ? "mutate"
            : "read";

        var request = new OpRequest { Ops = ops };
        request.Opts.Consent = consent;
        if (Flag(args, "dryRun")) request.Opts.DryRun = true;
        if (Flag(args, "stopOnError")) request.Opts.ContinueOnError = false;

        var engine = new OpEngine(registry(), Policy.Load().AtLeast(consent));
        var response = engine.RunAsync(request, CancellationToken.None).GetAwaiter().GetResult();
        return McpToolResult.Json(response);
    }

    /// <summary>工具里抛错别让连接断掉：转成 isError 的文本结果，模型可以改参数重试。</summary>
    private static Func<JsonElement, McpToolResult> Safe(Func<JsonElement, McpToolResult> body) => args =>
    {
        try
        {
            return body(args);
        }
        catch (OpException ex)
        {
            return McpToolResult.Fail(ex.Message);
        }
        catch (Exception ex)
        {
            return McpToolResult.Fail(OpEngine.Describe(ex));
        }
    };

    private static string Str(JsonElement args, string name)
    {
        if (args.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String)
        {
            var text = value.GetString() ?? "";
            if (text.Length > 0) return text;
        }

        throw new OpException($"缺少参数 {name}");
    }

    private static int Int(JsonElement args, string name, int fallback)
    {
        if (!args.TryGetProperty(name, out var value)) return fallback;
        if (value.ValueKind == JsonValueKind.Number && value.TryGetInt32(out var number)) return number;
        if (value.ValueKind == JsonValueKind.String && int.TryParse(value.GetString(), out number)) return number;
        return fallback;
    }

    private static bool Flag(JsonElement args, string name) =>
        args.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.True;

    private static JsonObject ObjectSchema(IEnumerable<(string Name, string Type, string Desc)> properties, params string[] required)
    {
        var props = new JsonObject();
        foreach (var (name, type, desc) in properties)
            props[name] = new JsonObject { ["type"] = type, ["description"] = desc };

        var schema = new JsonObject
        {
            ["type"] = "object",
            ["properties"] = props,
            ["additionalProperties"] = false,
        };

        if (required.Length > 0)
            schema["required"] = new JsonArray(required.Select(r => (JsonNode)JsonValue.Create(r)!).ToArray());

        return schema;
    }

    private static JsonObject RunToolSchema() => new()
    {
        ["type"] = "object",
        ["properties"] = new JsonObject
        {
            ["ops"] = new JsonObject
            {
                ["type"] = "array",
                ["description"] = "按顺序执行的 op 列表",
                ["items"] = new JsonObject
                {
                    ["type"] = "object",
                    ["properties"] = new JsonObject
                    {
                        ["op"] = new JsonObject { ["type"] = "string", ["description"] = "app.op，如 excel.open" },
                        ["args"] = new JsonObject { ["type"] = "object", ["description"] = "该 op 的参数；没有就省略" },
                    },
                    ["required"] = new JsonArray("op"),
                    ["additionalProperties"] = false,
                },
            },
            ["allowWrite"] = new JsonObject { ["type"] = "boolean", ["description"] = "允许改文件/文档（mutate）" },
            ["allowDestructive"] = new JsonObject { ["type"] = "boolean", ["description"] = "允许删除/覆盖/危险操作（destructive）" },
            ["dryRun"] = new JsonObject { ["type"] = "boolean", ["description"] = "只演练，不真的执行" },
            ["stopOnError"] = new JsonObject { ["type"] = "boolean", ["description"] = "第一条失败就停（默认继续并逐条报错）" },
        },
        ["required"] = new JsonArray("ops"),
        ["additionalProperties"] = false,
    };

    private static int Emit(OpResponse response, Flags flags)
    {
        var options = flags.Has("pretty")
            ? new JsonSerializerOptions(Wire.Json) { WriteIndented = true }
            : Wire.Json;

        Console.Out.WriteLine(JsonSerializer.Serialize(response, options));
        return response.Ok ? ExitOk : ExitOpFailed;
    }

    private static int CmdPack(string[] argv)
    {
        if (argv.Length == 0)
        {
            Console.Out.WriteLine("用法: hta pack list | install <包|目录> [--force] [--allow-unsigned] | remove <id> --yes | dir");
            Console.Out.WriteLine("      hta pack keygen [--name dev] [--plain] | protect [--name dev] | sign <目录> [--key dev] | trust <公钥文件|base64> | untrust <keyId>");
            Console.Out.WriteLine("      hta pack verify <包|目录> | keys | revoke <keyId> [--reason 说明] | unrevoke <keyId>");
            Console.Out.WriteLine("      hta pack index <目录> [--key dev] | remote add <名字> <目录|地址> | remote list | search [词] | install-remote <id>");
            return ExitUsage;
        }

        var sub = argv[0].ToLowerInvariant();
        var flags = Flags.Parse(argv[1..]);
        var catalog = new AppCatalog();

        switch (sub)
        {
            case "dir":
                Console.Out.WriteLine(AppCatalog.Dir);
                return ExitOk;

            case "list":
            {
                var apps = catalog.Discover();
                foreach (var app in apps)
                {
                    Console.Out.WriteLine(
                        $"{app.Id,-12} {app.Manifest.Version,-8} {app.Manifest.Layer,-3} {app.Manifest.Describe(),-46} {app.Manifest.Name}");

                    // 包里的任务配方与边界：装完就知道能干什么，而不是只有 op 清单
                    var docs = TryPackDocs(app);
                    if (docs is not null)
                    {
                        foreach (var recipe in docs.Recipes)
                            Console.Out.WriteLine($"            配方：{recipe.Task} → {string.Join(" → ", recipe.Ops)}");
                        foreach (var gotcha in docs.Gotchas) Console.Out.WriteLine($"            注意：{gotcha}");
                        foreach (var limit in docs.Limits) Console.Out.WriteLine($"            边界：{limit}");
                    }
                }
                if (apps.Count == 0) Console.Out.WriteLine($"（没有安装任何应用包，目录：{AppCatalog.Dir}）");
                foreach (var warning in catalog.Warnings) Console.Error.WriteLine("[hta] " + warning);
                return ExitOk;
            }

            case "install":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack install 需要包路径（.htapkg 或目录）");
                var source = Path.GetFullPath(HtaPaths.Expand(flags.Positional[0]));
                var name = Install(source, flags.Has("force"), flags.Has("allow-unsigned"),
                    flags.Has("allow-sandbox-change"));
                Console.Out.WriteLine($"已安装 {name} → {AppCatalog.Dir}");
                if (flags.Has("user-isolation"))
                {
                    var id = name.Split(' ')[0];
                    EnsureUserIsolation(id);
                    // 隔离账户读不到用户目录：grants.fs 里的目录要在安装时补 ACE，
                    // 否则包在隔离模式下会报「拒绝执行——把目录加进 grants.fs」之后照样打不开。
                    var installed = catalog.Find(id);
                    var roots = installed?.Manifest.Grant("fs");
                    if (roots is { Count: > 0 }) UserIsolation.GrantFs(id, roots);
                }
                return ExitOk;
            }

            case "keygen":
            {
                var name = flags.Get("name") ?? "dev";
                var plain = flags.Has("plain");
                var id = Keygen(name, plain);
                Console.Out.WriteLine($"私钥：{Path.Combine(AppCatalog.KeyDir, name + ".pk8")}"
                    + (plain ? "（明文！--plain 让这份私钥可被任何人读走）" : "（DPAPI 加密，只有当前用户能解；别外传）"));
                Console.Out.WriteLine($"公钥：{Path.Combine(AppCatalog.KeyDir, name + ".pub")}");
                Console.Out.WriteLine($"keyId：{id}");
                Console.Out.WriteLine($"信任自己签的包：hta pack trust \"{Path.Combine(AppCatalog.KeyDir, name + ".pub")}\"");
                return ExitOk;
            }

            case "sign":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack sign 需要目录");
                var dir = Path.GetFullPath(HtaPaths.Expand(flags.Positional[0]));
                if (!Directory.Exists(dir)) throw new OpException($"目录不存在：{dir}");
                var keyFile = Path.Combine(AppCatalog.KeyDir, (flags.Get("key") ?? "dev") + ".pk8");
                if (!File.Exists(keyFile)) throw new OpException($"找不到私钥 {keyFile}。先跑 hta pack keygen");
                var id = PackSignature.Sign(dir, PackSignature.ImportPrivate(KeyVault.Load(keyFile)));
                Console.Out.WriteLine($"已签名 {dir}（keyId {id}，{PackSignature.Load(dir).Files.Count} 个文件）");
                return ExitOk;
            }

            case "trust":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack trust 需要公钥文件或 base64");
                var arg = flags.Positional[0];
                var pub = File.Exists(arg) ? File.ReadAllText(arg) : arg;
                var id = PackSignature.Trust(pub);
                Console.Out.WriteLine($"已信任 {id} → {PackSignature.TrustedDir}");
                return ExitOk;
            }

            case "verify":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack verify 需要 .htapkg 或目录");
                var source = Path.GetFullPath(HtaPaths.Expand(flags.Positional[0]));
                var id = VerifyPackage(source, out var fileCount);
                Console.Out.WriteLine($"签名有效：{id}，{fileCount} 个文件");
                return ExitOk;
            }

            case "keys":
            {
                var trusted = PackSignature.LoadTrusted(out var warnings);
                foreach (var warning in warnings) Console.Error.WriteLine("[hta] " + warning);
                var privateFiles = Directory.Exists(AppCatalog.KeyDir)
                    ? Directory.GetFiles(AppCatalog.KeyDir, "*.pk8")
                    : Array.Empty<string>();
                foreach (var privateFile in privateFiles.OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
                {
                    var text = File.ReadAllText(privateFile, Encoding.UTF8);
                    Console.Out.WriteLine(KeyVault.IsProtected(text)
                        ? $"{Path.GetFileName(privateFile)}  （DPAPI 加密，只有当前用户能解）  {privateFile}"
                        : $"{Path.GetFileName(privateFile)}  （明文！跑 hta pack protect 加密）  {privateFile}");
                }
                if (privateFiles.Length > 0) Console.Out.WriteLine("---- 信任的签名者 ----");
                foreach (var key in trusted)
                {
                    var id = PackSignature.Fingerprint(key);
                    var file = Path.Combine(PackSignature.TrustedDir, id + ".pub");
                    var revoked = PackSignature.Revoked(id);
                    Console.Out.WriteLine(revoked is null
                        ? $"{id}  {file}"
                        : $"{id}  已被吊销（{revoked.When} {revoked.Reason}）  {file}");
                }
                if (trusted.Count == 0) Console.Out.WriteLine($"（信任列表是空的：{PackSignature.TrustedDir}）");
                foreach (var entry in PackSignature.LoadRevoked().Where(r => trusted.All(k => PackSignature.Fingerprint(k) != r.KeyId)))
                    Console.Out.WriteLine($"{entry.KeyId}  已被吊销（{entry.When} {entry.Reason}）  （不在信任列表里）");
                return ExitOk;
            }

            case "untrust":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack untrust 需要 keyId");
                var id = flags.Positional[0].Trim();
                var file = Path.Combine(PackSignature.TrustedDir, id + ".pub");
                if (!File.Exists(file)) throw new OpException($"信任列表里没有 {id}（{file}）");
                File.Delete(file);
                Console.Out.WriteLine($"已从信任列表移除 {id}");
                var revoked = PackSignature.Revoked(id);
                if (revoked is null)
                    Console.Out.WriteLine($"提示：只移除信任不会拦住已经装上的包；要拦住旧签名，再跑 hta pack revoke {id} --reason \"私钥停用\"");
                return ExitOk;
            }

            case "protect":
            {
                // 把历史上明文落盘的私钥原地换成 DPAPI 加密；已经加密的跳过。
                var name = flags.Get("name");
                var files = name is null
                    ? Directory.Exists(AppCatalog.KeyDir)
                        ? Directory.GetFiles(AppCatalog.KeyDir, "*.pk8")
                        : Array.Empty<string>()
                    : new[] { Path.Combine(AppCatalog.KeyDir, name + ".pk8") };
                var changed = 0;
                foreach (var file in files)
                {
                    if (!File.Exists(file)) throw new OpException($"找不到私钥 {file}");
                    var text = File.ReadAllText(file, Encoding.UTF8);
                    if (KeyVault.IsProtected(text))
                    {
                        Console.Out.WriteLine($"已加密，跳过：{file}");
                        continue;
                    }
                    var pkcs8 = KeyVault.Unprotect(text);
                    KeyVault.Save(file, pkcs8, protect: true, warn: message => Console.Error.WriteLine("[hta] " + message));
                    Console.Out.WriteLine($"已加密：{file}");
                    changed++;
                }
                if (changed == 0) Console.Out.WriteLine("没有需要处理的明文私钥。");
                return ExitOk;
            }

            case "revoke":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack revoke 需要 keyId（hta pack keys 里那串 16 位 hex）");
                var entry = PackSignature.Revoke(flags.Positional[0], flags.Get("reason") ?? "手工吊销");
                Console.Out.WriteLine($"已吊销 {entry.KeyId}（{entry.When} {entry.Reason}）→ {PackSignature.RevokedFile}");
                Console.Out.WriteLine("已经装上的包不受影响；之后安装/更新这个 keyId 签的包会直接报「已被吊销」。");
                return ExitOk;
            }

            case "unrevoke":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack unrevoke 需要 keyId");
                var id = flags.Positional[0];
                Console.Out.WriteLine(PackSignature.Unrevoke(id)
                    ? $"已撤销 {id} 的吊销"
                    : $"吊销名单里没有 {id}（{PackSignature.RevokedFile}）");
                return ExitOk;
            }

            case "index":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack index 需要目录（里面放 *.htapkg）");
                var dir = Path.GetFullPath(HtaPaths.Expand(flags.Positional[0]));
                var index = PackIndex.Build(dir);
                var keyName = flags.Get("key");
                if (keyName is not null)
                {
                    var keyFile = Path.Combine(AppCatalog.KeyDir, keyName + ".pk8");
                    if (!File.Exists(keyFile)) throw new OpException($"找不到私钥 {keyFile}。先跑 hta pack keygen");
                    var keyId = index.Sign(PackSignature.ImportPrivate(KeyVault.Load(keyFile)));
                    Console.Out.WriteLine($"已签名索引（keyId {keyId}）");
                }
                var outFile = flags.Get("out") is { } outArg ? Path.GetFullPath(HtaPaths.Expand(outArg)) : Path.Combine(dir, PackIndex.FileName);
                index.Save(outFile);
                Console.Out.WriteLine($"索引：{outFile}（{index.Entries.Count} 个包）");
                foreach (var entry in index.Entries) Console.Out.WriteLine("  " + entry.Describe());
                if (keyName is null)
                    Console.Out.WriteLine("提示：没加 --key，索引没有签名；远端安装会拒收，本地自用可以先这样。");
                return ExitOk;
            }

            case "remote":
            {
                var action = flags.Positional.Count > 0 ? flags.Positional[0] : "list";
                switch (action)
                {
                    case "add":
                    {
                        if (flags.Positional.Count < 3) throw new OpException("pack remote add 需要 <名字> <目录或 http 地址>");
                        var remote = Remote.Add(flags.Positional[1], flags.Positional[2]);
                        Console.Out.WriteLine($"已登记远端 {remote.Name} → {remote.Url}（{Remote.FileName}）");
                        return ExitOk;
                    }
            case "remove":
                    {
                        if (flags.Positional.Count < 2) throw new OpException("pack remote remove 需要 <名字>");
                        Console.Out.WriteLine(Remote.Remove(flags.Positional[1])
                            ? $"已移除远端 {flags.Positional[1]}"
                            : $"没有名为 {flags.Positional[1]} 的远端");
                        return ExitOk;
                    }
                    case "list":
                    {
                        var remotes = Remote.Load();
                        if (remotes.Count == 0) Console.Out.WriteLine($"（还没登记远端。用 hta pack remote add dev <目录或 http 地址>，记录在 {Remote.FileName}）");
                        foreach (var remote in remotes) Console.Out.WriteLine($"{remote.Name}  {remote.Url}");
                        return ExitOk;
                    }
                    default:
                        throw new OpException($"pack remote 不认识 {action}。可用：add / list / remove");
                }
            }

            case "search":
            {
                var query = flags.Positional.Count > 0 ? flags.Positional[0] : "";
                var selected = SelectRemotes(flags.Get("remote"));
                var trusted = PackSignature.LoadTrusted(out var warnings);
                foreach (var warning in warnings) Console.Error.WriteLine("[hta] " + warning);

                var hits = 0;
                foreach (var remote in selected)
                {
                    PackIndex index;
                    try { index = PackIndex.Fetch(remote.Url, out var baseDir); _ = baseDir; }
                    catch (OpException ex) { Console.Error.WriteLine($"[hta] 远端 {remote.Name} 打不开：{ex.Message}"); continue; }

                    try { index.Verify(trusted); }
                    catch (OpException ex) { Console.Error.WriteLine($"[hta] 远端 {remote.Name} 的索引被拒：{ex.Message}"); continue; }

                    foreach (var entry in index.Entries)
                    {
                        if (query.Length > 0 &&
                            !entry.Id.Contains(query, StringComparison.OrdinalIgnoreCase) &&
                            !entry.Description.Contains(query, StringComparison.OrdinalIgnoreCase) &&
                            !entry.Version.Contains(query, StringComparison.OrdinalIgnoreCase)) continue;
                        var installed = catalog.Find(entry.Id) is { } app ? $"（已安装 {app.Manifest.Version}）" : "";
                        Console.Out.WriteLine($"[{remote.Name}] {entry.Describe()}{installed}");
                        hits++;
                    }
                }
                if (hits == 0) Console.Out.WriteLine(query.Length > 0 ? $"（没有匹配「{query}」的包）" : "（远端索引里没有包）");
                return ExitOk;
            }

            case "install-remote":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack install-remote 需要应用 id");
                var id = flags.Positional[0];
                var version = flags.Get("version");
                var trusted = PackSignature.LoadTrusted(out var warnings);
                foreach (var warning in warnings) Console.Error.WriteLine("[hta] " + warning);

                PackIndexEntry? chosen = null;
                PackIndex? source = null;
                var chosenRemote = "";
                var baseDirOf = "";
                foreach (var remote in SelectRemotes(flags.Get("remote")))
                {
                    PackIndex index;
                    var baseDir = "";
                    try { index = PackIndex.Fetch(remote.Url, out baseDir); }
                    catch (OpException ex) { Console.Error.WriteLine($"[hta] 远端 {remote.Name} 打不开：{ex.Message}"); continue; }

                    try { index.Verify(trusted); }
                    catch (OpException ex) { Console.Error.WriteLine($"[hta] 远端 {remote.Name} 的索引被拒：{ex.Message}"); continue; }

                    var candidates = index.Entries
                        .Where(e => string.Equals(e.Id, id, StringComparison.OrdinalIgnoreCase) &&
                                    (version is null || string.Equals(e.Version, version, StringComparison.Ordinal)))
                        .OrderByDescending(e => e.Version, StringComparer.Ordinal)
                        .ToList();
                    if (candidates.Count == 0) continue;
                    chosen = candidates[0];
                    source = index;
                    chosenRemote = remote.Name;
                    baseDirOf = baseDir;
                    break;
                }

                if (chosen is null || source is null)
                    throw new OpException(version is null
                        ? $"远端索引里没有 {id}（先用 hta pack search 看看）"
                        : $"远端索引里没有 {id} {version}");

                var temp = Path.Combine(Path.GetTempPath(), "hta-remote-" + Guid.NewGuid().ToString("N")[..8]);
                Directory.CreateDirectory(temp);
                try
                {
                    var file = Path.Combine(temp, chosen.File);
                    Console.Out.WriteLine($"从 [{chosenRemote}] 下载 {chosen.File}（{chosen.Size / 1024.0:0.#} KB）…");
                    source.Download(chosen, baseDirOf, file);

                    var name = Install(file, flags.Has("force"), allowUnsigned: false, allowSandboxChange: false);
                    Console.Out.WriteLine($"已安装 {name}（来自 {chosenRemote}）→ {AppCatalog.Dir}");
                    return ExitOk;
                }
                finally
                {
                    try { Directory.Delete(temp, true); } catch { }
                }
            }

            case "remove":
            {
                if (flags.Positional.Count == 0) throw new OpException("pack remove 需要应用 id");
                var id = flags.Positional[0];
                var app = catalog.Find(id) ?? throw new OpException($"没有安装 {id}。已安装：{string.Join(", ", catalog.Discover().Select(x => x.Id))}");
                if (!flags.Has("yes")) throw new OpException($"删除 {app.Directory} 需要加 --yes");
                Directory.Delete(app.Directory, recursive: true);
                Console.Out.WriteLine($"已卸载 {id}");
                if (flags.Has("purge-user")) EnsurePurgeUser(id);
                return ExitOk;
            }

            default:
                throw new OpException($"pack 不认识 {sub}。可用：list / install / remove / dir / keygen / protect / sign / trust / untrust / verify / keys / revoke / unrevoke / index / remote / search / install-remote");
        }
    }

    /// <summary>选远端：给了名字就只要那一个，没给就全部。</summary>
    private static List<Remote> SelectRemotes(string? name)
    {
        var remotes = Remote.Load();
        if (name is null)
        {
            if (remotes.Count == 0)
                throw new OpException($"还没登记远端。用 hta pack remote add dev <目录或 http 地址>，记录在 {Remote.FileName}");
            return remotes;
        }

        var match = remotes.Where(r => string.Equals(r.Name, name, StringComparison.OrdinalIgnoreCase)).ToList();
        if (match.Count == 0)
            throw new OpException($"没有名为 {name} 的远端。已登记：{string.Join(", ", remotes.Select(r => r.Name))}");
        return match;
    }

    private static string Install(string source, bool force, bool allowUnsigned, bool allowSandboxChange)
    {
        string temp = "";
        try
        {
            var root = ResolvePackageRoot(source, out temp, out var fromArchive);
            var manifest = AppManifest.Load(Path.Combine(root, "hta.app.json"));

            // 验签：归档包必须带签名（除非 --allow-unsigned）；目录安装有签名就验，没有只警告。
            var signFile = Path.Combine(root, PackSignature.FileName);
            if (File.Exists(signFile))
            {
                var signature = PackSignature.Load(root);
                var trusted = PackSignature.LoadTrusted(out var warnings);
                foreach (var warning in warnings) Console.Error.WriteLine("[hta] " + warning);
                PackSignature.VerifyDirectory(root, signature, trusted);
                Console.Out.WriteLine($"签名有效（keyId {signature.KeyId}，{signature.Files.Count} 个文件）");
            }
            else if (fromArchive && !allowUnsigned)
            {
                throw new OpException($"包没有签名（{PackSignature.FileName}）。开发期可以加 --allow-unsigned 放行");
            }
            else
            {
                Console.Error.WriteLine("[hta] 警告：包没有签名，开发期放行");
            }

            // 能力清单要在安装前完整打印：用户是在批准"这个包能干什么"，不是批准一个 exe
            Console.Out.WriteLine($"{manifest.Id} {manifest.Version}：{manifest.Describe()}");
            var packPath = Path.Combine(root, manifest.Pack ?? "pack.json");
            if (File.Exists(packPath))
            {
                try
                {
                    var docsPack = CapabilityPack.LoadFile(packPath);
                    foreach (var recipe in docsPack.Recipes)
                        Console.Out.WriteLine($"  配方：{recipe.Task} → {string.Join(" → ", recipe.Ops)}");
                    foreach (var gotcha in docsPack.Gotchas) Console.Out.WriteLine($"  注意：{gotcha}");
                    foreach (var limit in docsPack.Limits) Console.Out.WriteLine($"  边界：{limit}");
                }
                catch (OpException ex)
                {
                    Console.Error.WriteLine($"[hta] 警告：pack.json 自描述读不了（{ex.Message}），安装继续");
                }
            }
            var fsGrant = manifest.Grant("fs");
            if (fsGrant is not null)
                Console.Out.WriteLine($"  fs 允许目录：{GrantsText(fsGrant)}");
            var netGrant = manifest.Grant("net");
            if (netGrant is not null)
                Console.Out.WriteLine($"  net 允许地址：{GrantsText(netGrant)}");
            if (manifest.Capabilities.Count == 0)
                Console.Error.WriteLine("[hta] 提示：包没有声明任何 capabilities，安装后仍会以普通权限运行");
            if (manifest.IsStrict)
                Console.Error.WriteLine("[hta] 提示：包声明 sandbox=strict，将以 Low 完整性 + 去特权令牌 + 独立 Job 启动");

            var target = Path.Combine(AppCatalog.Dir, manifest.Id);
            var previous = LoadInstalledManifest(target);
            var loosenings = SandboxGuard.Loosenings(previous, manifest);
            if (loosenings.Count > 0)
            {
                var detail = string.Join("，", loosenings);
                if (!allowSandboxChange)
                    throw new OpException(
                        $"{manifest.Id} 的这次升级会扩权（{detail}），已拒绝。确认要放宽就加 --allow-sandbox-change");
                Console.Error.WriteLine($"[hta] 注意：已确认扩权（{detail}）");
            }

            if (Directory.Exists(target))
            {
                if (!force) throw new OpException($"{manifest.Id} 已经装过了（{target}）。加 --force 覆盖");
                Directory.Delete(target, recursive: true);
            }

            Directory.CreateDirectory(AppCatalog.Dir);
            CopyDirectory(root, target);
            return $"{manifest.Id} {manifest.Version}";
        }
        finally
        {
            if (temp.Length > 0 && Directory.Exists(temp)) Directory.Delete(temp, recursive: true);
        }
    }

    /// <summary>已安装的旧清单（用于比较权限变化）；没装过或旧清单坏了都返回 null。</summary>
    private static AppManifest? LoadInstalledManifest(string dir)
    {
        var file = Path.Combine(dir, "hta.app.json");
        if (!File.Exists(file)) return null;
        try
        {
            return AppManifest.Load(file);
        }
        catch (OpException)
        {
            return null;
        }
    }

    /// <summary>把「.htapkg 或目录」还原成含 hta.app.json 的根目录；临时目录由调用方清理。</summary>
    private static string ResolvePackageRoot(string source, out string temp, out bool fromArchive)
    {
        temp = "";
        fromArchive = false;
        if (Directory.Exists(source)) return source;

        if (File.Exists(source) && source.EndsWith(".htapkg", StringComparison.OrdinalIgnoreCase))
        {
            fromArchive = true;
            temp = Path.Combine(Path.GetTempPath(), "hta-pack-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(temp);
            ZipFile.ExtractToDirectory(source, temp, overwriteFiles: true);
            return File.Exists(Path.Combine(temp, "hta.app.json"))
                ? temp
                : Directory.GetDirectories(temp).FirstOrDefault(d => File.Exists(Path.Combine(d, "hta.app.json")))
                  ?? throw new OpException("包里找不到 hta.app.json");
        }

        throw new OpException($"包不存在或用不了：{source}");
    }

    private static string VerifyPackage(string source, out int fileCount)
    {
        var root = ResolvePackageRoot(source, out var temp, out _);
        try
        {
            var signature = PackSignature.Load(root);
            var trusted = PackSignature.LoadTrusted(out var warnings);
            foreach (var warning in warnings) Console.Error.WriteLine("[hta] " + warning);
            PackSignature.VerifyDirectory(root, signature, trusted);
            fileCount = signature.Files.Count;
            return signature.KeyId;
        }
        finally
        {
            if (temp.Length > 0 && Directory.Exists(temp)) Directory.Delete(temp, recursive: true);
        }
    }

    private static string Keygen(string name, bool plain = false)
    {
        Directory.CreateDirectory(AppCatalog.KeyDir);
        using var key = PackSignature.GenerateKey();
        var privateFile = Path.Combine(AppCatalog.KeyDir, name + ".pk8");
        var publicFile = Path.Combine(AppCatalog.KeyDir, name + ".pub");
        if (File.Exists(privateFile)) throw new OpException($"{privateFile} 已存在，换个 --name 或先删掉");
        KeyVault.Save(privateFile, PackSignature.ExportPrivate(key), protect: !plain,
            warn: message => Console.Error.WriteLine("[hta] " + message));
        File.WriteAllText(publicFile, PackSignature.ExportPublic(key), new UTF8Encoding(false));
        return PackSignature.Fingerprint(key);
    }

    private static void CopyDirectory(string from, string to)
    {
        Directory.CreateDirectory(to);
        foreach (var file in Directory.GetFiles(from)) File.Copy(file, Path.Combine(to, Path.GetFileName(file)), overwrite: true);
        foreach (var dir in Directory.GetDirectories(from)) CopyDirectory(dir, Path.Combine(to, Path.GetFileName(dir)));
    }

    private static void ApplyTrace(AdapterRegistry registry, Action<string> sink)
    {
        foreach (var adapter in registry.Materialize()) adapter.SetTrace(sink);
    }

    // ---------- 应用包宿主（每包一个进程） ----------

    /// <summary>SYSTEM 守护进程入口：以隔离用户跑一次自检（后续在这里托管命名管道工作进程）。</summary>
    private static int CmdWorkerDaemon(string[] argv)
    {
        var appId = argv.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal));
        var appsDir = argv.SkipWhile(a => a != "--apps").Skip(1).FirstOrDefault();
        if (string.IsNullOrWhiteSpace(appId))
        {
            Console.Error.WriteLine("用法：hta --worker-daemon <appId> [--apps <目录>]");
            return ExitUsage;
        }
        if (!string.IsNullOrWhiteSpace(appsDir)) Environment.SetEnvironmentVariable("HTA_APPS", appsDir);
        var check = UserIsolation.DaemonSelfCheck(appId);
        Console.WriteLine(check == 0 ? "自检通过，开始服务隔离队列" : $"自检失败（exit={check}），仍然开始服务队列");
        return ServeIsolatedQueue(appId);
    }

    /// <summary>以 SYSTEM 身份轮询队列：每条请求拉一个隔离用户进程去执行。</summary>
    private static int ServeIsolatedQueue(string appId)
    {
        var record = UserIsolation.Load(appId);
        if (record is null)
        {
            Console.Error.WriteLine($"找不到隔离账户记录：{UserIsolation.RecordPath(appId)}");
            return ExitUsage;
        }

        var dir = IsolatedQueue.Dir;
        Directory.CreateDirectory(dir);
        try
        {
            var acl = new ProcessStartInfo("icacls", $"\"{dir}\" /grant *S-1-5-32-545:(OI)(CI)M")
            {
                UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
            };
            using var icacls = Process.Start(acl);
            icacls?.WaitForExit(15000);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("队列目录授权失败：" + ex.Message);
        }
        // 用守护进程自己的 exe：记录里的路径可能是旧安装留下的。
        var exe = Environment.ProcessPath ?? record.HtaExe ?? "hta.exe";
        Console.WriteLine($"队列目录 {dir}；工作进程 {exe}");

        while (true)
        {
            try
            {
                foreach (var request in Directory.EnumerateFiles(dir, "*.req.json"))
                {
                    var token = Path.GetFileName(request);
                    token = token[..^".req.json".Length];
                    var reply = IsolatedQueue.Reply(token);
                    try
                    {
                        if (TryReadProbe(request, out var probeExe, out var probeArgs))
                        {
                            // 探针请求：守护进程自己（SYSTEM，session 0）把助手送进交互会话。
                            var log = SessionProbe.ProbeLogPath(appId);
                            try { File.Delete(log); } catch { }
                            var (ok, message) = SessionProbe.LaunchInSession(appId, probeExe, probeArgs);
                            // 助手在别的会话里写结论；这里等它落地再回报，退出码本身不可靠
                            // （助手已退出时 Process.GetProcessById 拿不到进程，只能当「未知」）。
                            for (var i = 0; i < 60 && !File.Exists(log); i++) Thread.Sleep(100);
                            var detail = File.Exists(log) ? File.ReadAllText(log) : "（助手没有写结论文件）";
                            File.WriteAllText(reply, JsonSerializer.Serialize(new
                            {
                                ok = true,
                                data = new { message = new[] { message, detail } },
                            }), new UTF8Encoding(false));
                            File.Delete(request);
                            continue;
                        }
                        var args = $"--app-once --request \"{request}\" --reply \"{reply}\" --apps \"{record.AppsDir}\"";
                        var code = UserIsolation.RunAsUser(record, exe, args, null, 120000);
                        if (code != 0 && !File.Exists(reply))
                            File.WriteAllText(reply, JsonSerializer.Serialize(new { ok = false, error = $"隔离工作进程 exit={code}" }));
                    }
                    catch (Exception ex)
                    {
                        try { File.WriteAllText(reply, JsonSerializer.Serialize(new { ok = false, error = ex.Message })); } catch { }
                    }
                    try { File.Delete(request); } catch { }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("队列循环异常：" + ex.Message);
            }
            Thread.Sleep(60);
        }
    }

    /// <summary>隔离用户进程入口：读一条请求、执行、写应答。</summary>
    private static int CmdAppOnce(string[] argv)
    {
        var request = ArgValue(argv, "--request");
        var reply = ArgValue(argv, "--reply");
        var appsDir = ArgValue(argv, "--apps");
        if (request is null || reply is null)
        {
            Console.Error.WriteLine("用法：hta --app-once --request <请求.json> --reply <应答.json> [--apps <目录>]");
            return ExitUsage;
        }
        if (!string.IsNullOrWhiteSpace(appsDir)) Environment.SetEnvironmentVariable("HTA_APPS", appsDir);

        string appId = "";
        try
        {
            using var doc = JsonDocument.Parse(File.ReadAllText(request));
            var root = doc.RootElement;
            appId = root.GetProperty("app").GetString() ?? "";
            var op = root.GetProperty("op").GetString() ?? "";
            var args = root.TryGetProperty("args", out var a) ? a.Clone() : default;

            var app = new AppCatalog().Find(appId) ?? throw new OpException($"没有安装应用包 {appId}");
            var adapter = AppFactory.Create(app)();
            var result = adapter.ExecuteAsync(op, Args.From(args), CancellationToken.None).GetAwaiter().GetResult();
            File.WriteAllText(reply, JsonSerializer.Serialize(new { ok = true, data = result }), new UTF8Encoding(false));
            return ExitOk;
        }
        catch (Exception ex)
        {
            try { File.WriteAllText(reply, JsonSerializer.Serialize(new { ok = false, error = ex.Message }), new UTF8Encoding(false)); } catch { }
            Console.Error.WriteLine($"app-once 失败（{appId}）：{ex.Message}");
            return ExitUsage;
        }
    }

    /// <summary>请求文件里带 <c>"probe": "session"</c> 时返回目标程序，交给 <see cref="SessionProbe"/>。</summary>
    private static bool TryReadProbe(string requestPath, out string exe, out string arguments)
    {
        exe = "notepad.exe";
        arguments = "";
        try
        {
            using var doc = JsonDocument.Parse(File.ReadAllText(requestPath));
            var root = doc.RootElement;
            if (!root.TryGetProperty("probe", out var probe) || probe.GetString() != "session") return false;
            if (root.TryGetProperty("exe", out var e) && e.GetString() is { Length: > 0 } s) exe = s;
            if (root.TryGetProperty("args", out var a) && a.GetString() is { } argText) arguments = argText;
            return true;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>助手入口：跑在交互会话里，补桌面权限后以隔离账户起目标程序。</summary>
    private static int CmdGrantAndLaunch(string[] argv)
    {
        if (argv.Length < 2)
        {
            Console.Error.WriteLine("用法：hta --grant-and-launch <appId> <exe> [参数…]");
            return ExitUsage;
        }
        var appId = argv[0];
        var exe = argv[1];
        var arguments = string.Join(' ', argv.Skip(2));
        try
        {
            return SessionProbe.GrantAndLaunch(appId, exe, arguments);
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("grant-and-launch 失败：" + ex.Message);
            UserIsolation.Log(appId, "grant-and-launch 失败：" + ex);
            return ExitUsage;
        }
    }

    /// <summary>宿主入口：让 SYSTEM 守护进程跑一次会话化探针。</summary>
    private static int CmdSessionProbe(string[] argv)
    {
        var appId = argv.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal));
        var exe = ArgValue(argv, "--exe") ?? "notepad.exe";
        var arguments = ArgValue(argv, "--args") ?? "";
        if (string.IsNullOrWhiteSpace(appId))
        {
            Console.Error.WriteLine("用法：hta --session-probe <appId> [--exe notepad.exe] [--args \"…\"]");
            return ExitUsage;
        }
        try
        {
            var data = IsolatedRunner.ProbeSession(appId, exe, arguments);
            Console.WriteLine(data.ValueKind == JsonValueKind.Undefined ? "（无数据）" : data.ToString());
            return ExitOk;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("探针失败：" + ex.Message);
            return ExitUsage;
        }
    }

    private static string? ArgValue(string[] argv, string name)
    {
        var i = Array.IndexOf(argv, name);
        return i >= 0 && i + 1 < argv.Length ? argv[i + 1] : null;
    }

    /// <summary>提权安装步骤：建隔离账户 + 计划任务 + 自检。由 pack install --user-isolation 以管理员拉起。</summary>
    private static int CmdProvisionUser(string[] argv)
    {
        var appId = argv.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal));
        var appsDir = argv.SkipWhile(a => a != "--apps").Skip(1).FirstOrDefault() ?? AppCatalog.Dir;
        if (string.IsNullOrWhiteSpace(appId))
        {
            Console.Error.WriteLine("用法：hta --provision-user <appId> [--apps <目录>]");
            return ExitUsage;
        }
        try
        {
            return UserIsolation.Provision(appId, appsDir, Environment.ProcessPath);
        }
        catch (OpException ex)
        {
            Console.Error.WriteLine("错误: " + ex.Message);
            var log = UserIsolation.ReadLogTail();
            if (log.Length > 0)
            {
                Console.Error.WriteLine("--- 守护进程日志（daemon.log 尾部）---");
                Console.Error.WriteLine(log);
            }
            return ExitUsage;
        }
    }

    /// <summary>提权清理步骤：停/删任务、收回目录授权、删账户与配置目录。由 pack remove --purge-user 拉起。</summary>
    private static int CmdPurgeUser(string[] argv)
    {
        var appId = argv.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal));
        if (string.IsNullOrWhiteSpace(appId))
        {
            Console.Error.WriteLine("用法：hta --purge-user <appId>");
            return ExitUsage;
        }

        try
        {
            return UserIsolation.Purge(appId);
        }
        catch (OpException ex)
        {
            Console.Error.WriteLine("错误: " + ex.Message);
            return ExitUsage;
        }
    }

    /// <summary>用户隔离要一次管理员授权；这里用 runas 拉起自己，返回是否成功。</summary>
    private static void EnsureUserIsolation(string appId)
    {
        if (UserIsolation.Exists(appId))
        {
            var existing = UserIsolation.Load(appId);
            Console.Out.WriteLine($"用户隔离已就绪：{existing?.Account}");
            return;
        }

        var exe = Environment.ProcessPath ?? "hta.exe";
        var args = $"--provision-user {appId} --apps \"{AppCatalog.Dir}\"";
        Console.Out.WriteLine($"这一步会弹一次管理员授权（UAC）：建隔离账户 + 注册 SYSTEM 计划任务");
        try
        {
            var psi = new ProcessStartInfo(exe, args) { UseShellExecute = true, Verb = "runas" };
            using var p = Process.Start(psi) ?? throw new OpException("无法拉起管理员进程");
            p.WaitForExit(180000);
            if (!p.HasExited) throw new OpException("管理员进程 180 秒没有结束");
            if (p.ExitCode != 0) throw new OpException($"提权安装失败（exit {p.ExitCode}），看它自己的输出");
        }
        catch (System.ComponentModel.Win32Exception ex) when (ex.NativeErrorCode == 1223)
        {
            throw new OpException("用户取消了 UAC 授权，包仍然以普通模式安装，没有隔离账户");
        }

        var user = UserIsolation.Load(appId)
                   ?? throw new OpException("管理员进程跑完了，但没有找到隔离账户记录；检查 ProgramData 权限");
        Console.Out.WriteLine($"隔离账户：{user.Account}；计划任务：{UserIsolation.TaskName(appId)}");
    }

    /// <summary>卸载时的提权清理：删任务、收回目录授权、删账户与遗留配置目录。</summary>
    private static void EnsurePurgeUser(string appId)
    {
        if (!UserIsolation.Exists(appId))
        {
            Console.Out.WriteLine($"（{appId} 没有隔离账户记录，不需要 purge）");
            return;
        }

        var exe = Environment.ProcessPath ?? "hta.exe";
        Console.Out.WriteLine("这一步会弹一次管理员授权（UAC）：删计划任务、隔离账户与遗留目录");
        try
        {
            var psi = new ProcessStartInfo(exe, $"--purge-user {appId}") { UseShellExecute = true, Verb = "runas" };
            using var p = Process.Start(psi) ?? throw new OpException("无法拉起管理员进程");
            p.WaitForExit(180000);
            if (!p.HasExited) throw new OpException("管理员进程 180 秒没有结束");
            if (p.ExitCode != 0) throw new OpException($"隔离设施没清干净（exit {p.ExitCode}），看它自己的输出");
        }
        catch (System.ComponentModel.Win32Exception ex) when (ex.NativeErrorCode == 1223)
        {
            throw new OpException("用户取消了 UAC 授权，隔离设施还在（可稍后重跑 hta pack remove <id> --purge-user）");
        }
    }

    private static int CmdAppHost(string[] argv)
    {
        var appId = argv.FirstOrDefault(a => !a.StartsWith("--", StringComparison.Ordinal));
        var appsDir = argv.SkipWhile(a => a != "--apps").Skip(1).FirstOrDefault();

        if (string.IsNullOrWhiteSpace(appId))
        {
            Console.Error.WriteLine("用法：hta --app-host <appId> [--apps <目录>]");
            return ExitUsage;
        }

        if (!string.IsNullOrWhiteSpace(appsDir)) Environment.SetEnvironmentVariable("HTA_APPS", appsDir);

        var catalog = new AppCatalog();
        var app = catalog.Find(appId);
        if (app is null)
        {
            Console.Error.WriteLine($"找不到应用包 {appId}：{AppCatalog.Dir}");
            return ExitUsage;
        }

        // 协议走 stdout，适配器自己的输出全部赶到 stderr，免得污染 JSON 行
        var proto = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false)) { AutoFlush = true };
        var input = new StreamReader(Console.OpenStandardInput(), new UTF8Encoding(false));
        Console.SetOut(Console.Error);

        void Reply(object payload) => proto.WriteLine(Wire.Serialize(payload));
        void Fail(string message) => Reply(new WorkerReply { Ok = false, Error = message });

        IAppAdapter adapter;
        try
        {
            adapter = AppFactory.Create(app)();
            // 工作进程自己也过一遍授权：宿主漏判时，包内 op 仍然越不了权
            adapter = new GatedAdapter(app.Manifest, adapter);
        }
        catch (Exception ex)
        {
            Reply(new WorkerReply { Ok = false, Error = $"应用包 {appId} 加载失败：{ex.Message}" });
            return ExitOpFailed;
        }

        // HTA_TRACE=1：工作进程里的 trace 走 stderr（stdout 是协议），宿主再转发给调用方。
        // 不接这一段的话，out-of-proc 跑的适配器 trace 全是空的——排查基准时会被误导成"没发生"。
        if (Environment.GetEnvironmentVariable("HTA_TRACE") is { Length: > 0 })
            adapter.SetTrace(message => Console.Error.WriteLine($"[{app.Id}] {message}"));

        // 宿主带 --keep-open 起我们时，退出前别 Quit 应用：Excel/Chrome 留给下一次 attach 复用。
        // 之前这里无条件 DisposeAsync，于是 CLI 侧开关虽然生效，子进程收尾时还是把 Excel 关掉了。
        var keepOpen = Environment.GetEnvironmentVariable("HTA_KEEP_OPEN") is "1";
        try
        {
            Reply(new WorkerReply
            {
                Ok = true,
                Name = adapter.Name,
                Layer = adapter.Layer,
                Pack = adapter.Pack,
            });

            string? line;
            while ((line = input.ReadLine()) is not null)
            {
                if (string.IsNullOrWhiteSpace(line)) continue;

                WorkerRequest? request;
                try
                {
                    request = JsonSerializer.Deserialize<WorkerRequest>(line, Wire.Json);
                }
                catch (JsonException)
                {
                    Fail("宿主收到坏 JSON");
                    continue;
                }

                if (request is null) continue;

                try
                {
                    switch (request.Cmd)
                    {
                        case "op":
                        {
                            var outcome = adapter.ExecuteAsync(request.Op ?? "", Args.From(request.Args), CancellationToken.None)
                                                .GetAwaiter().GetResult();
                            Reply(new WorkerReply { Ok = true, Data = ToElement(outcome.Data), Diff = outcome.Diff });
                            break;
                        }
                        case "probe":
                        {
                            var value = adapter.ProbeAsync(request.Kind ?? "", Args.From(request.Args), CancellationToken.None)
                                               .GetAwaiter().GetResult();
                            Reply(new WorkerReply { Ok = true, Data = ToElement(value) });
                            break;
                        }
                        case "targets":
                        {
                            var targets = adapter.ListTargetsAsync(CancellationToken.None).GetAwaiter().GetResult();
                            Reply(new WorkerReply { Ok = true, Targets = targets.ToList() });
                            break;
                        }
                        case "warm":
                            adapter.Prewarm();
                            adapter.WarmUpAsync().GetAwaiter().GetResult();
                            Reply(new WorkerReply { Ok = true });
                            break;
                        case "info":
                            Reply(new WorkerReply { Ok = true, Name = adapter.Name, Layer = adapter.Layer, Pack = adapter.Pack });
                            break;
                        case "endrun":
                            // 每次请求收尾：只关这次由我们自己拉起的窗口/文档；keepOpen 时只清归属。
                            adapter.EndOfRun(request.KeepOpen);
                            Reply(new WorkerReply { Ok = true });
                            break;
                        case "bye":
                            Reply(new WorkerReply { Ok = true });
                            return ExitOk;
                        default:
                            Fail($"不认识的宿主命令：{request.Cmd}");
                            break;
                    }
                }
                catch (OpException ex)
                {
                    Fail(ex.Message);
                }
                catch (Exception ex)
                {
                    Fail(OpEngine.Describe(ex));
                }
            }
        }
        finally
        {
            if (!keepOpen)
            {
                try { adapter.DisposeAsync().AsTask().GetAwaiter().GetResult(); } catch { }
            }
            try { proto.Flush(); } catch { }
        }

        return ExitOk;
    }

    private static JsonElement? ToElement(object? value)
    {
        if (value is null) return null;
        if (value is JsonElement element) return element;
        using var doc = JsonDocument.Parse(Wire.Serialize(value));
        return doc.RootElement.Clone();
    }
    private static AdapterRegistry BuildRegistry()
    {
        // 进程内模式也想看"这次是新起 Excel 还是附着"时，设 HTA_TRACE=1 即可打到 stderr
        var registry = new AdapterRegistry();
        var catalog = new AppCatalog();
        // 宏是引擎内置能力，不是应用包：注册成 "exec" 应用，模型能像普通 op 一样查/用。
        registry.Register("exec", () => new ScriptAdapter());
        // 默认每包一个宿主进程（崩溃隔离、只加载自己的 dll）；HTA_APP_INPROC=1 退回进程内调试
        var forceInProc = Environment.GetEnvironmentVariable("HTA_APP_INPROC") is { Length: > 0 };
        // 进程内调试时引擎跑在调用方线程（MTA）上，COM 对象不能在那上面创建/使用；
        // 所有进程内包共用一条 STA 线程，每个 op 各派发一次（理由见 StaAdapter 的注释）。
        StaDispatcher? inprocSta = null;
        StaDispatcher InProcSta() => inprocSta ??= new StaDispatcher("hta-inproc-sta");
        var warnings = new List<string>(catalog.Warnings);
        foreach (var app in catalog.Discover())
        {
            var inproc = forceInProc || string.Equals(app.Manifest.Isolation, "inproc", StringComparison.OrdinalIgnoreCase);
            if (inproc) { registry.Register(app.Id, Gated(app, () => new StaAdapter(AppFactory.Create(app)(), InProcSta()))); warnings.Add($"{app.Id}：进程内模式（调试用，COM 走共享 STA 线程）"); }
            else if (string.Equals(app.Manifest.Isolation, "user", StringComparison.OrdinalIgnoreCase))
            {
                registry.Register(app.Id, Gated(app, () => new IsolatedFileAdapter(app.Manifest, PackOf(app))));
                warnings.Add($"{app.Id}：用户隔离（宿主写队列 → SYSTEM 守护进程以隔离账户执行）");
            }
            else registry.Register(app.Id, Gated(app, () => new WorkerAdapter(app, AppCatalog.Dir)));
        }
        foreach (var warning in warnings) Console.Error.WriteLine("[hta] 应用包警告：" + warning);

        if (Environment.GetEnvironmentVariable("HTA_TRACE") is { Length: > 0 })
            ApplyTrace(registry, message => Console.Error.WriteLine("[excel] " + message));

        if (!registry.Names.Any())
            Console.Error.WriteLine($"[hta] 没有安装任何应用包。把包放进 {AppCatalog.Dir}，或运行 hta pack install <包文件>");

        return registry;
    }

    private static CapabilityPack PackOf(InstalledApp app)
    {
        var file = Path.Combine(app.Directory, app.Manifest.Pack ?? "pack.json");
        try { return CapabilityPack.LoadFile(file); }
        catch (OpException) { return new CapabilityPack { App = app.Id, Title = app.Manifest.Name }; }
    }

    /// <summary>
    /// 读包里的自描述（配方/注意/边界）；pack.json 缺失或写坏时返回 null——
    /// <c>pack list</c> 是给人看的诊断命令，不应该因为一个坏包整条命令失败。
    /// </summary>
    private static CapabilityPack? TryPackDocs(InstalledApp app)
    {
        var file = Path.Combine(app.Directory, app.Manifest.Pack ?? "pack.json");
        if (!File.Exists(file)) return null;
        try { return CapabilityPack.LoadFile(file); }
        catch (OpException) { return null; }
    }

    /// <summary>给适配器套上「逐项能力授权」：包清单没声明能力，对应 op 一律拒。</summary>
    private static Func<IAppAdapter> Gated(InstalledApp app, Func<IAppAdapter> factory) =>
        () => new GatedAdapter(app.Manifest, factory());

    private static string Consent(Flags flags)
    {
        if (flags.Has("allow-destructive") || flags.Has("yes")) return "destructive";
        if (flags.Has("allow-write") || flags.Has("w")) return "mutate";
        return "read";
    }

    private const string HelpText = """
hta —— 让 AI 用少量 token 可靠地操作桌面应用

用法:
  hta run <ops.json|->     批量执行 op（不给文件或给 - 则从 stdin 读）
  hta call <app.op> [json] 执行单个 op
  hta apps [--ops]          列出应用与可用 op；--ops 连说明/示例/参数一起给
  hta discover <app> <词>  在对象模型里查词（中文别名/类型/成员），例：hta discover excel 数据标签
  hta help [app[.op]]      查看用法或某个 op 的参数
  hta --version            只报版本（等价于 hta version）
  hta pdf <文件> [--out x.pdf]  转 PDF（走 LibreOffice，不碰 Office 进程）
  hta audit [--limit N]    查看最近的审计记录
  hta templates [--open]   列出模板目录里的 Word/PPT/Excel 模板（--open 打开目录）
  hta panic [--reason 文字] 置 panic 标记：后续 op 全部拒绝（人不在键盘前时兜底）
  hta panic --clear        解除 panic 标记
  hta policy [--json]      看本机策略：最大档位、禁用的 op 与能力（文件在 %HTA_HOME%\policy.json）
  hta install [--source 发布目录] [--no-path]  把 hta 装到 %LOCALAPPDATA%\hta\app 并记清单（--no-path 不动 PATH）
  hta install --verify     核对当前安装：缺了哪些、被改过哪些、版本与安装时间
  hta uninstall [--purge]  卸掉 hta 本体与用户 PATH 项（--purge 连状态一起删）
  hta upgrade [--check] [--from 目录|URL]  从发布目录升级（源也可用 %HTA_UPDATE_FEED%；CLI 与它带的包一起换）
  hta ping [--via-http]    看守护进程在不在（管道或 HTTP）
  hta warm                 预先把宿主应用拉起来（把冷启动的等待挪到现在）
  hta doctor               体检：Office 版本、Excel 进程、LibreOffice、守护进程
  hta serve                启动常驻守护进程（命名管道，仅当前用户可连）
  hta serve --http         额外开 HTTP 通道，给在沙箱/容器里连不上管道的 harness
  hta serve --prewarm      一起来就把 Office 全拉起并等它们能接活（默认不预热，省内存）
  hta serve --caller-check require   管道调用方没有可验证的 Authenticode 签名就拒（默认 off；warn 只记日志）
  hta client add <名字>    登记一个调用方身份，发一个专属 token（--apps excel --allow read 收紧）
  hta client list          看已登记的客户端；hta client rm <名字> 删掉
  hta client rotate <名字> 换一个 token，旧 token 立刻失效（serve 每请求重读 clients.json，不用重启）
  hta token rotate         换服务端那枚 token（没有 clients.json 时才用；正在跑的 serve 要重跑）
  hta pack list            列出已安装的应用包（每个包一个目录）
  hta pack install <路径>  安装 .htapkg 或包目录（只装你需要的那几个应用）
  hta pack remove <id>     卸载一个应用包
  hta pack remove <id> --purge-user  同时删隔离账户、计划任务与遗留目录（会弹一次 UAC）
  hta pack dir             打印应用包安装目录
  hta pack index <目录>    给一目录里的 *.htapkg 建签名索引（--key dev），供远端分发
  hta pack remote add <名字> <目录|http 地址>   登记远端；search / install-remote 用它
  hta pack search [词]     在远端索引里找包；hta pack install-remote <id> 装下来
  hta mcp serve            给 AI harness 当 MCP 服务端（stdio；工具：hta_apps/hta_help/hta_discover/hta_run/hta_doctor）
  hta mcp serve --keep-open  MCP 会话结束时也保留拉起的 Excel/Chrome

授权（不写就是只读）:
  --allow-write, -w        允许修改类 op（写单元格、排序、保存）
  --allow-destructive      允许破坏性 op
  --dry-run                只回显将要执行什么，不动应用
  --stop-on-error          任一步失败即停
  --keep-open              run/call/serve/mcp 收尾时不结束拉起的应用进程（下次 attach 复用）
  --no-spill               大结果不落盘（默认 >256 KB 写到 %HTA_HOME%\results 并返回路径）
  --via-pipe               通过守护进程执行（命名管道，本地进程用）
  --via-http               通过守护进程执行（HTTP，沙箱里的 harness 用）
  --url <http://...>       --via-http 的目标，默认 http://127.0.0.1:9325
  --apps excel,word        serve 的兜底白名单（没登记客户端时生效；登记后以客户端身份为准）
  --token <token>          自己这一方的 token（登记过的 harness 用；也可用 HTA_TOKEN）
  --pretty                 缩进输出（默认紧凑，省 token）

输入格式（二选一）:
  [ {"op":"excel.read","args":{"range":"A1:C10"}},
    {"op":"excel.sort","args":{"range":"A1:C10","by":"B","desc":true}} ]

  { "ops": [ ... 同上 ... ], "opts": { "dryRun": false } }

示例:
  hta call excel.info
  hta call excel.read "{\"range\":\"A1:C10\"}"
  echo '[{\"op\":\"excel.info\"}]' | hta run -

退出码: 0 成功，1 用法/环境错误，2 有 op 执行失败
""";
}

internal sealed class Flags
{
    private static readonly HashSet<string> Boolean = new(StringComparer.OrdinalIgnoreCase)
    {
        "allow-write", "w", "allow-destructive", "yes", "dry-run", "pretty",
        "stop-on-error", "via-pipe", "via-http", "http", "quiet", "help", "h",
        "keep-open", "json", "ops", "plain", "no-path", "verify", "purge", "no-spill",
        "check", "allow-unsigned", "force", "hidden",
    };

    private readonly HashSet<string> _switches = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, string?> _values = new(StringComparer.OrdinalIgnoreCase);

    public List<string> Positional { get; } = new();

    public static Flags Parse(string[] argv)
    {
        var flags = new Flags();

        for (var i = 0; i < argv.Length; i++)
        {
            var token = argv[i];

            if (token is "--")
            {
                flags.Positional.AddRange(argv[(i + 1)..]);
                break;
            }

            if (!token.StartsWith('-') || token.Length == 1)
            {
                flags.Positional.Add(token);
                continue;
            }

            var name = token.TrimStart('-');
            string? inline = null;

            var equals = name.IndexOf('=');
            if (equals > 0)
            {
                inline = name[(equals + 1)..];
                name = name[..equals];
            }

            if (inline is not null)
            {
                flags._values[name] = inline;
                continue;
            }

            if (Boolean.Contains(name))
            {
                flags._switches.Add(name);
                continue;
            }

            if (i + 1 < argv.Length && !argv[i + 1].StartsWith('-'))
            {
                flags._values[name] = argv[++i];
                continue;
            }

            flags._switches.Add(name);
        }

        return flags;
    }

    public bool Has(string name) => _switches.Contains(name) || _values.ContainsKey(name);

    public string? Get(string name) => _values.TryGetValue(name, out var value) ? value : null;

    public int GetInt(string name, int fallback) =>
        int.TryParse(Get(name), out var value) ? value : fallback;
}

/// <summary>
/// 藏掉当前进程的控制台窗口（登录自启时用，见 <see cref="Autostart"/>）。
/// 找不到窗口（比如没控制台、被重定向）就什么也不做。
/// </summary>
internal static class ConsoleWindow
{
    [DllImport("kernel32.dll")]
    private static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    private const int SwHide = 0;

    public static void Hide()
    {
        var hwnd = GetConsoleWindow();
        if (hwnd != IntPtr.Zero)
            ShowWindow(hwnd, SwHide);
    }
}
