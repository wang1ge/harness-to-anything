using System.IO.Compression;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Hta.Browser;
using Hta.Clipboard;
using Hta.Core;
using Hta.Excel;
using Hta.Uia;
using static Hta.Tests.TestKit;

namespace Hta.Tests;

internal static class Program
{
    /// <summary>
    /// 所有用例组。新一批用例写在 <c>tests/Hta.Tests/Cases/*.cs</c> 里，在这里加一行注册，
    /// 就能用 <c>scripts\test.ps1 -Filter &lt;id&gt;</c> 单独跑。
    /// </summary>
    private static readonly (string Id, string Title, Action Body)[] Suites =
    {
        ("matrix", "矩阵与区域", MatrixTests),
        ("pack", "能力包加载", PackTests),
        ("apps", "应用与清单", AppsTests),
        ("engine", "引擎与单次调用", EngineTests),
        ("pdf", "PDF 导出", PdfTests),
        ("excel-launch", "Excel 启动与实例复用", ExcelLaunchTests),
        ("sta", "STA 调度器", StaDispatcherTests),
        ("script", "脚本编码", ScriptEncodingTests),
        ("runner", "批跑器", RunnerTests),
        ("prewarm", "预热", PrewarmTests),
        ("reuse", "实例复用", ReuseTests),
        ("com", "COM 错误分类与重试", ComErrorsTests),
        ("excel-spec", "Excel 参数规范化", ExcelSpecTests),
        ("clipboard-spec", "剪贴板参数规范化", ClipboardSpecTests),
        ("broker", "常驻代理", BrokerTests),
        ("caps", "能力位", CapabilitiesTests),
        ("grants", "授权与隔离", GrantsTests),
        ("doctor", "doctor 体检", DoctorPacksTests),
        ("object-model", "对象模型目录", ObjectModelTests),
        ("args", "参数读取", ArgsTests),
        ("suggest", "最近邻提示", SuggestTests),
        ("pack-rules", "能力包规则", PackRulesTests),
        ("upgrade", "在线升级", UpgradeTests),
        ("install-packs", "安装：应用包随 CLI 落地", DistributionPacksTests),
        ("cli-surface", "CLI 表面：版本与文档一致", CliSurfaceTests),
        ("engine-rules", "引擎规则与宏", EngineRulesTests),
        ("uia", "UIA 扩展", UiaExtraTests),
        ("wire", "线上协议", WireTests),
        ("paths", "路径与状态目录", HtaPathsTests),
        ("browser", "浏览器参数与选择器", BrowserSpecTests),
        ("mcp", "MCP 服务端", McpTests),
    };

    private static int Main(string[] args)
    {
        if (!ReadArgs(args)) { return 0; }

        // 状态目录指到临时位置，别污染真实 %LOCALAPPDATA%\hta
        var home = Path.Combine(Path.GetTempPath(), "hta-tests-" + Guid.NewGuid().ToString("N")[..8]);
        Directory.CreateDirectory(home);
        Environment.SetEnvironmentVariable("HTA_HOME", home);

        try
        {
            foreach (var suite in Suites) { Suite(suite.Id, suite.Title, suite.Body); }
        }
        finally
        {
            try { Directory.Delete(home, true); } catch { /* 临时目录清理失败无所谓 */ }
        }

        Report();
        return ExitCode;
    }

    /// <summary>
    /// 解析参数：<c>--filter/-f &lt;组&gt;</c> 只跑命中组，<c>--list/-l</c> 只列组名，
    /// 直接给一个词等同 `--filter`。返回 false 表示只想要帮助/清单，不该继续跑。
    /// </summary>
    private static bool ReadArgs(string[] args)
    {
        for (var i = 0; i < args.Length; i++)
        {
            var arg = args[i];
            if (arg is "--list" or "-l")
            {
                foreach (var suite in Suites) { Console.WriteLine($"{suite.Id,-16} {suite.Title}"); }
                return false;
            }

            if (arg is "--help" or "-h" or "-?")
            {
                Console.WriteLine("用法：hta-tests [--filter <组>] [--list]");
                Console.WriteLine("  -f, --filter   只跑名字（组 id 或中文名）里包含这个词的组");
                Console.WriteLine("  -l, --list     列出所有组");
                return false;
            }

            if (arg is "--filter" or "-f")
            {
                if (i + 1 >= args.Length)
                {
                    Console.WriteLine("--filter 后面要跟组名（可用 --list 查看）");
                    return false;
                }
                SetFilter(args[++i]);
                continue;
            }

            if (arg.StartsWith("--filter=", StringComparison.Ordinal))
            {
                SetFilter(arg["--filter=".Length..]);
                continue;
            }

            if (arg.StartsWith('-'))
            {
                Console.WriteLine($"不认识的参数 {arg}（--list 查看用法）");
                return false;
            }

            SetFilter(arg);
        }

        if (Filter.Length > 0 && !Suites.Any(suite => Hit(suite.Id) || Hit(suite.Title)))
        {
            Console.WriteLine($"没有组匹配「{Filter}」，--list 看看有哪些");
            return false;
        }

        return true;
    }

    // ---------- 能力授权 ----------

    private sealed class GateFakeAdapter : IAppAdapter
    {
        public GateFakeAdapter(CapabilityPack pack) => Pack = pack;
        public string Name => "demo";
        public CapabilityPack Pack { get; }
        public string Layer => "L1";

        public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct) =>
            Task.FromResult(OpOutcome.Of(new { op }, null));

        public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) => Task.FromResult<object?>(null);

        public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
            Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>());

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }

    private static void CapabilitiesTests()
    {
        Run("能力词表：去重归一、未知名拒绝并指出出处", () =>
        {
            var cleaned = Capabilities.Clean(new[] { " COM ", "clipboard", "com" }, "test");
            Assert.Equal(2, cleaned.Count);
            Assert.Equal("com", cleaned[0]);

            var bad = Assert.Throws<OpException>(() => Capabilities.Clean(new[] { "nope" }, "op demo.write"));
            Assert.Contains("nope", bad.Message);
            Assert.Contains("op demo.write", bad.Message);
        });

        Run("能力缺口：Missing 只返回缺的项", () =>
        {
            Assert.Equal(0, Capabilities.Missing(new[] { "com", "fs" }, new[] { "com" }).Count);
            var missing = Capabilities.Missing(new[] { "com" }, new[] { "com", "fs" });
            Assert.Equal(1, missing.Count);
            Assert.Equal("fs", missing[0]);
        });

        Run("能力授权：清单声明了就放行，没声明的 op 拒绝执行", () =>
        {
            const string json = """
                {"app":"demo","ops":{
                  "write":{"tier":"mutate","layer":"L1","caps":["clipboard"]},
                  "read":{"tier":"read","layer":"L1","caps":["clipboard","fs"]},
                  "ping":{"tier":"read","layer":"L1"}}}
                """;
            var pack = CapabilityPack.Parse(json);

            var declared = new AppManifest { Id = "demo", Entry = "Hta.Demo.dll", Version = "0.1.0" };
            declared.Capabilities.Add("clipboard");
            var gate = new GatedAdapter(declared, new GateFakeAdapter(pack));
            Assert.Equal("demo", gate.Name);
            gate.ExecuteAsync("write", Args.Empty, CancellationToken.None).GetAwaiter().GetResult();

            var denied = Assert.Throws<OpException>(() =>
                gate.ExecuteAsync("read", Args.Empty, CancellationToken.None).GetAwaiter().GetResult());
            Assert.Contains("fs", denied.Message);
            Assert.Contains("demo.read", denied.Message);

            var empty = new AppManifest { Id = "demo", Entry = "Hta.Demo.dll", Version = "0.1.0" };
            var strictGate = new GatedAdapter(empty, new GateFakeAdapter(pack));
            Assert.Throws<OpException>(() =>
                strictGate.ExecuteAsync("write", Args.Empty, CancellationToken.None).GetAwaiter().GetResult());

            // 没声明 caps 的 op 是纯计算，不需要能力
            strictGate.ExecuteAsync("ping", Args.Empty, CancellationToken.None).GetAwaiter().GetResult();
        });
    }

    // ---------- Matrix ----------

    private static Args JsonArgs(object payload) =>
        Args.From(System.Text.Json.JsonDocument.Parse(JsonSerializer.Serialize(payload)).RootElement);

    private static void GrantsTests()
    {
        var root = Path.Combine(Path.GetTempPath(), "hta-grants-test");
        Directory.CreateDirectory(root);
        var outside = Path.Combine(Path.GetTempPath(), "hta-grants-elsewhere", "x.xlsx");

        Run("fs 授权：界内放行、越界拒绝、前缀相似的兄弟目录不误放", () =>
        {
            var roots = ResourceGrants.ExpandRoots(new[] { root });
            Assert.True(ResourceGrants.FsAllows(roots, Path.Combine(root, "a.xlsx")), "界内文件应放行");
            Assert.True(ResourceGrants.FsAllows(roots, Path.Combine(root, "sub", "..", "b.xlsx")), ".. 消解后仍在界内");
            Assert.True(ResourceGrants.FsAllows(roots, root.ToUpperInvariant()), "根目录本身、大小写不敏感");
            Assert.False(ResourceGrants.FsAllows(roots, root + "-evil\\x.xlsx"), "前缀相似的兄弟目录不能放行");
            Assert.False(ResourceGrants.FsAllows(roots, outside), "界外拒绝");
            Assert.False(ResourceGrants.FsAllows(roots, Path.Combine(root, "..", "escape.xlsx")), ".. 逃逸拒绝");
            Assert.False(ResourceGrants.FsAllows(Array.Empty<string>(), Path.Combine(root, "a.xlsx")), "空白名单全拒");
        });

        Run("net 授权：host[:port] 与完整 URL，端口要匹配", () =>
        {
            var granted = new[] { "api.example.com:443", "cdn.example.com" };
            Assert.True(ResourceGrants.NetAllows(granted, "api.example.com:443"), "同 host 同端口");
            Assert.True(ResourceGrants.NetAllows(granted, "https://api.example.com/v1/x"), "URL 取 host + 默认端口");
            Assert.True(ResourceGrants.NetAllows(granted, "cdn.example.com:8080"), "未写端口 = 任意端口");
            Assert.False(ResourceGrants.NetAllows(granted, "api.example.com:80"), "端口不同拒绝");
            Assert.False(ResourceGrants.NetAllows(granted, "evil.example.com"), "host 不同拒绝");
            Assert.False(ResourceGrants.NetAllows(Array.Empty<string>(), "api.example.com:443"), "空白名单全拒");
        });

        Run("清单 grants：三态（不写=不受限 / 写了=受限 / 空数组=全拒）", () =>
        {
            var free = new AppManifest { Id = "demo", Entry = "x.dll" };
            Assert.True(free.AllowsPath(outside), "不写 grants 时不受限");
            Assert.True(free.AllowsAddress("any.host:1"), "不写 net 时任何地址都可以");

            var scoped = new AppManifest { Id = "demo", Entry = "x.dll" };
            scoped.Grants["fs"] = new List<string> { root };
            scoped.Validate();
            Assert.True(scoped.HasGrant("fs"), "写 fs = 受限");
            Assert.False(scoped.HasGrant("net"), "没写 net = 不受限");
            Assert.True(scoped.AllowsPath(Path.Combine(root, "a.xlsx")), "界内放行");
            Assert.False(scoped.AllowsPath(outside), "界外拒绝");
            Assert.Contains("fs=", scoped.Describe());

            var none = new AppManifest { Id = "demo", Entry = "x.dll" };
            none.Grants["fs"] = new List<string>();
            none.Validate();
            Assert.False(none.AllowsPath(Path.Combine(root, "a.xlsx")), "空数组 = 一个都不许");
        });

        Run("清单 grants：不认识的键与非法 fs 路径都要拒绝", () =>
        {
            var bad = new AppManifest { Id = "demo", Entry = "x.dll" };
            bad.Grants["filesystem"] = new List<string> { root };
            var ex = Assert.Throws<OpException>(() => bad.Validate());
            Assert.Contains("grants", ex.Message);

            var badPath = new AppManifest { Id = "demo", Entry = "x.dll" };
            badPath.Grants["fs"] = new List<string> { "   " };
            var pathEx = Assert.Throws<OpException>(() => badPath.Validate());
            Assert.Contains("grants.fs", pathEx.Message);
        });

        Run("升级扩权：新增目录/取消限制都要报出来", () =>
        {
            var before = new AppManifest { Id = "demo", Entry = "x.dll" };
            before.Grants["fs"] = new List<string> { root };
            var after = new AppManifest { Id = "demo", Entry = "x.dll" };
            after.Grants["fs"] = new List<string> { root, Path.Combine(Path.GetTempPath(), "hta-grants-extra") };

            var changes = SandboxGuard.Loosenings(before, after);
            Assert.Equal(1, changes.Count);
            Assert.Contains("fs 授权放宽", changes[0]);

            var unrestricted = new AppManifest { Id = "demo", Entry = "x.dll" };
            var relaxed = SandboxGuard.Loosenings(before, unrestricted);
            Assert.True(relaxed.Any(c => c.Contains("取消 fs")), "从受限变不受限要算扩权");
        });

        Run("op 级授权：paths 参数越界时 GatedAdapter 拒绝，界内放行", () =>
        {
            const string packJson = """
                {"app":"demo","ops":{
                  "open":{"tier":"mutate","layer":"L1","caps":["fs"],"paths":["path"]},
                  "ping":{"tier":"read","layer":"L1"}}}
                """;
            var pack = CapabilityPack.Parse(packJson);

            var manifest = new AppManifest { Id = "demo", Entry = "Hta.Demo.dll" };
            manifest.Capabilities.Add("com");
            manifest.Capabilities.Add("fs");
            manifest.Grants["fs"] = new List<string> { root };
            var gate = new GatedAdapter(manifest, new GateFakeAdapter(pack));

            gate.ExecuteAsync("open", JsonArgs(new { path = Path.Combine(root, "ok.xlsx") }), CancellationToken.None)
                .GetAwaiter().GetResult();

            var denied = Assert.Throws<OpException>(() =>
                gate.ExecuteAsync("open", JsonArgs(new { path = outside }), CancellationToken.None)
                    .GetAwaiter().GetResult());
            Assert.Contains("只允许", denied.Message);
            Assert.Contains("grants.fs", denied.Message);
            Assert.Contains("demo.open", denied.Message);

            // 没带路径参数时不该被拦（有些 op 的 path 可省略）
            gate.ExecuteAsync("open", JsonArgs(new { }), CancellationToken.None).GetAwaiter().GetResult();
        });
        Run("资源授权：路径参数是数组时逐个过 fs 授权（有一个越界就整条拒绝）", () =>
        {
            const string packJson = """
                {"app":"demo","ops":{
                  "upload":{"tier":"mutate","layer":"L1","caps":["fs"],"paths":["files"]}}}
                """;
            var pack = CapabilityPack.Parse(packJson);

            var manifest = new AppManifest { Id = "demo", Entry = "Hta.Demo.dll" };
            manifest.Capabilities.Add("fs");
            manifest.Grants["fs"] = new List<string> { root };
            var gate = new GatedAdapter(manifest, new GateFakeAdapter(pack));

            var both = new[] { Path.Combine(root, "a.csv"), Path.Combine(root, "b.csv") };
            gate.ExecuteAsync("upload", JsonArgs(new { files = both }), CancellationToken.None)
                .GetAwaiter().GetResult();

            var mixed = new[] { Path.Combine(root, "a.csv"), outside };
            var denied = Assert.Throws<OpException>(() =>
                gate.ExecuteAsync("upload", JsonArgs(new { files = mixed }), CancellationToken.None)
                    .GetAwaiter().GetResult());
            Assert.Contains("只允许", denied.Message);
            Assert.Contains(outside, denied.Message);

            // 单个字符串也认：多个路径用分号隔开，同样逐个检查
            gate.ExecuteAsync(
                    "upload",
                    JsonArgs(new { files = Path.Combine(root, "a.csv") + ";" + Path.Combine(root, "b.csv") }),
                    CancellationToken.None)
                .GetAwaiter().GetResult();

            var deniedText = Assert.Throws<OpException>(() =>
                gate.ExecuteAsync(
                        "upload",
                        JsonArgs(new { files = Path.Combine(root, "a.csv") + ";" + outside }),
                        CancellationToken.None)
                    .GetAwaiter().GetResult());
            Assert.Contains("只允许", deniedText.Message);
        });
    }

    private static void MatrixTests()
    {
        Run("COM 二维数组 -> 锯齿数组", () =>
        {
            var array = Array.CreateInstance(typeof(object), new[] { 2, 3 }, new[] { 1, 1 });
            array.SetValue("a", 1, 1);
            array.SetValue(1.0, 1, 2);
            array.SetValue(null, 1, 3);
            array.SetValue("b", 2, 1);
            array.SetValue(2.0, 2, 2);
            array.SetValue(3.0, 2, 3);

            var rows = Matrix.ToJagged(array);

            Assert.Equal(2, rows.Length);
            Assert.Equal(3, rows[0].Length);
            Assert.Equal("a", rows[0][0]);
            Assert.Equal(1.0, rows[0][1]);
            Assert.Equal(null, rows[0][2]);
            Assert.Equal(3.0, rows[1][2]);
        });

        Run("单值 -> 1x1", () =>
        {
            var rows = Matrix.ToJagged("hello");
            Assert.Equal(1, rows.Length);
            Assert.Equal("hello", rows[0][0]);
        });

        Run("DBNull 归一成 null", () =>
        {
            var rows = Matrix.ToJagged(DBNull.Value);
            Assert.Equal(0, rows.Length);
        });

        Run("锯齿数组 -> COM 数组是一基", () =>
        {
            var array = Matrix.ToComArray(new[] { new object?[] { "x", 1.0 }, new object?[] { "y", 2.0 } });
            Assert.Equal(2, array.GetLength(0));
            Assert.Equal(2, array.GetLength(1));
            Assert.Equal(1, array.GetLowerBound(0));
            Assert.Equal(1, array.GetLowerBound(1));
            Assert.Equal("y", array.GetValue(2, 1));
        });

        Run("空矩阵写入被拒绝", () =>
        {
            Assert.Throws<OpException>(() => Matrix.ToComArray(Array.Empty<object?[]>()));
        });

        Run("列说明解析", () =>
        {
            Assert.Equal(0, Matrix.ColumnIndex("A"));
            Assert.Equal(1, Matrix.ColumnIndex("b"));
            Assert.Equal(25, Matrix.ColumnIndex("Z"));
            Assert.Equal(26, Matrix.ColumnIndex("AA"));
            Assert.Equal(1, Matrix.ColumnIndex("2"));
            Assert.Equal(0, Matrix.ColumnIndex(null));
            Assert.Throws<OpException>(() => Matrix.ColumnIndex("B1"));
        });

        Run("Excel 错误码译成文字，正常数字与文本原样", () =>
        {
            Assert.Equal("#DIV/0!", ExcelErrors.Map(-2146826281));
            Assert.Equal("#N/A", ExcelErrors.Map(-2146826246));
            Assert.Equal("#REF!", ExcelErrors.Map(-2146826265));
            Assert.Equal("#VALUE!", ExcelErrors.Map(-2146826273));
            Assert.Equal("#NAME?", ExcelErrors.Map(-2146826259));
            Assert.Equal("#NUM!", ExcelErrors.Map(-2146826252));
            Assert.Equal("#NULL!", ExcelErrors.Map(-2146826288));
            Assert.Equal(8, ExcelErrors.Codes.Count);

            // 负数和文本不能被误认成错误值。
            Assert.Equal(-1.0, ExcelErrors.Map(-1.0));
            Assert.Equal(-2146826280.0, ExcelErrors.Map(-2146826280.0));
            Assert.Equal("-2146826281", ExcelErrors.Map("-2146826281"));
            Assert.Equal<object?>(null, ExcelErrors.Map(null));

            var rows = new[] { new object?[] { -2146826281, 2.0, "ok" }, new object?[] { null, DBNull.Value } };
            var mapped = ExcelErrors.MapRows(rows);
            Assert.Equal("#DIV/0!", mapped[0][0]);
            Assert.Equal(2.0, mapped[0][1]);
            Assert.Equal("ok", mapped[0][2]);
            Assert.Equal<object?>(null, mapped[1][0]);
            Assert.Equal("#N/A", ExcelErrors.NameOf("#N/A"));
            Assert.Equal("#DIV/0!", ExcelErrors.NameOf(-2146826281));
        });

        Run("按列降序，空白沉底", () =>
        {
            var rows = new[]
            {
                new object?[] { "b", 2.0 },
                new object?[] { "a", 10.0 },
                new object?[] { null, null },
                new object?[] { "c", 1.0 },
                new object?[] { "d", "" },
            };

            var sorted = Matrix.SortRows(rows, 1, descending: true);

            Assert.Equal(5, sorted.Length);
            Assert.Equal(10.0, sorted[0][1]);
            Assert.Equal(2.0, sorted[1][1]);
            Assert.Equal(1.0, sorted[2][1]);
            Assert.True(Matrix.IsBlank(sorted[3][1]), "第 4 行应是空白");
            Assert.True(Matrix.IsBlank(sorted[4][1]), "第 5 行应是空白");
        });

        Run("按列升序，文本走大小写不敏感", () =>
        {
            var rows = new[]
            {
                new object?[] { "banana" },
                new object?[] { "Apple" },
                new object?[] { "cherry" },
            };

            var sorted = Matrix.SortRows(rows, 0, descending: false);

            Assert.Equal("Apple", sorted[0][0]);
            Assert.Equal("banana", sorted[1][0]);
            Assert.Equal("cherry", sorted[2][0]);
        });

        Run("相同键保持原顺序（稳定）", () =>
        {
            var rows = new[]
            {
                new object?[] { 1.0, "first" },
                new object?[] { 1.0, "second" },
                new object?[] { 0.0, "third" },
            };

            var sorted = Matrix.SortRows(rows, 0, descending: false);

            Assert.Equal("third", sorted[0][1]);
            Assert.Equal("first", sorted[1][1]);
            Assert.Equal("second", sorted[2][1]);
        });
    }

    // ---------- 能力包 ----------

    private static void PackTests()
    {
        Run("能力包支持注释与尾逗号", () =>
        {
            var pack = CapabilityPack.Parse(FakeAdapter.DefaultPack);
            Assert.Equal("fake", pack.App);
            Assert.Equal(8, pack.Ops.Count);
            Assert.Equal("Fake App", pack.Title);
        });

        Run("能力包缺 app 报错", () =>
        {
            Assert.Throws<OpException>(() => CapabilityPack.Parse("{ \"ops\": {} }"));
        });

        Run("能力包层写错报错", () =>
        {
            Assert.Throws<OpException>(() => CapabilityPack.Parse(
                "{ \"app\": \"x\", \"ops\": { \"a\": { \"tier\": \"read\", \"layer\": \"L9\" } } }"));
        });

        Run("能力包 tier 被规范化", () =>
        {
            var pack = CapabilityPack.Parse("{ \"app\": \"x\", \"ops\": { \"a\": { \"tier\": \"Write\" } } }");
            Assert.Equal("mutate", pack.Ops["a"].Tier);
            Assert.Equal("L0", pack.Ops["a"].Layer);
        });

        Run("tier 解析", () =>
        {
            Assert.Equal(Tier.Read, Tiers.Parse("read"));
            Assert.Equal(Tier.Mutate, Tiers.Parse("write"));
            Assert.Equal(Tier.Destructive, Tiers.Parse("D"));
            Assert.Equal("mutate", Tiers.Name(Tier.Mutate));
            Assert.Throws<OpException>(() => Tiers.Parse("god"));
        });

        Run("Args 一维数组视为单行", () =>
        {
            var args = new Args(Json("{\"values\":[1,2,3]}"));
            var matrix = args.Matrix("values");
            Assert.Equal(1, matrix!.Length);
            Assert.Equal(3, matrix[0].Length);
            Assert.Equal(2.0, matrix[0][1]);
        });

        Run("Args 读整数与布尔", () =>
        {
            var args = new Args(Json("{\"n\":\"12\",\"b\":true}"));
            Assert.Equal(12, args.Int("n"));
            Assert.True(args.Bool("b"), "b 应为 true");
            Assert.Equal(7, args.Int("missing", 7));
        });

        Run("包自描述：配方/注意/边界被解析并去掉 app 前缀", () =>
        {
            var pack = CapabilityPack.Parse("""
            {
              "app": "x",
              "ops": { "open": { "tier": "read" }, "save": { "tier": "mutate" } },
              // 任务级做法：装完就知道能干什么
              "recipes": [ { "task": "打开再保存", "ops": ["open", "x.save"], "note": "先 open" } ],
              "gotchas": [ "写公式后要 calc" ],
              "limits": [ "不支持宏" ],
            }
            """);

            Assert.Equal(1, pack.Recipes.Count);
            Assert.Equal("打开再保存", pack.Recipes[0].Task);
            Assert.Equal("open,save", string.Join(",", pack.Recipes[0].Ops));
            Assert.Equal("先 open", pack.Recipes[0].Note);
            Assert.Equal(1, pack.Gotchas.Count);
            Assert.Equal(1, pack.Limits.Count);
            Assert.Equal("1 条配方、1 条注意、1 条边界", PackDocs.Summary(pack));
            Assert.True(pack.Describe().Contains("recipes"), "Describe 应包含 recipes");
        });

        Run("包自描述：配方引用不存在的 op 报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse("""
            { "app": "x", "ops": { "open": { "tier": "read" } },
              "recipes": [ { "task": "错的", "ops": ["nope"] } ] }
            """));
            Assert.True(ex.Message.Contains("nope"), $"报错要指出错的 op，实际：{ex.Message}");
        });

        Run("包自描述：空 task / 空 op / 空 gotcha 报错", () =>
        {
            Assert.Throws<OpException>(() => CapabilityPack.Parse(
                "{ \"app\": \"x\", \"ops\": { \"a\": {} }, \"recipes\": [ { \"task\": \"  \", \"ops\": [\"a\"] } ] }"));
            Assert.Throws<OpException>(() => CapabilityPack.Parse(
                "{ \"app\": \"x\", \"ops\": { \"a\": {} }, \"recipes\": [ { \"task\": \"t\", \"ops\": [] } ] }"));
            Assert.Throws<OpException>(() => CapabilityPack.Parse(
                "{ \"app\": \"x\", \"ops\": { \"a\": {} }, \"gotchas\": [ \" \" ] }"));
        });

        Run("包自描述：仓库里的 excel 包配方都是真 op", () =>
        {
            var file = Path.Combine(RepoRoot(), "src", "Hta.Excel", "pack.json");
            var pack = CapabilityPack.LoadFile(file);
            Assert.Equal(3, pack.Recipes.Count);
            foreach (var recipe in pack.Recipes)
            {
                Assert.True(recipe.Ops.Count >= 3, $"配方「{recipe.Task}」步骤太少");
                foreach (var op in recipe.Ops) Assert.True(pack.Ops.ContainsKey(op), $"{recipe.Task} 引用了 {op}，但包里没有");
            }
            Assert.True(pack.Gotchas.Count > 0 && pack.Limits.Count > 0, "excel 包应有注意与边界");
        });

        Run("名称 op：define/delete/list 都实现了，list 跳过 Excel 维护的隐藏名", () =>
        {
            var adapter = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "ExcelAdapter.cs"));
            Assert.True(adapter.Contains("\"name\" => NameOp(args)"), "excel.name 没接到 NameOp");
            Assert.True(adapter.Contains("private OpOutcome NameOp(Args args)"), "缺 NameOp 实现");
            Assert.True(adapter.Contains("name.StartsWith('_')"), "list 没跳过 _FilterDatabase 这类隐藏名");
            Assert.True(adapter.Contains("Com.Run(victim, \"Delete\")"), "delete 没走 Name.Delete");
            var pack = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "pack.json"));
            Assert.True(pack.Contains("define|delete|list"), "pack.json 的 name 应声明 action 三值");
        });
        Run("包参数：Office 三包带参数的 op 都声明了 params", () =>
        {
            var expected = new Dictionary<string, int> { ["Hta.Excel"] = 24, ["Hta.Word"] = 6, ["Hta.Ppt"] = 7 };
            foreach (var (dir, want) in expected)
            {
                var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", dir, "pack.json"));
                var withParams = pack.Ops.Count(kv => kv.Value.Params is { Count: > 0 });
                if (withParams != want) throw new Exception($"{dir} 声明 params 的 op 数量不对：{withParams} != {want}");
            }

            var excel = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Excel", "pack.json"));
            Assert.True(excel.Ops["write"].Params!.ContainsKey("range") && excel.Ops["write"].Params!.ContainsKey("values"), "excel.write 应声明 range/values");
            Assert.True(excel.Ops["open"].Params!.ContainsKey("path"), "excel.open 应声明 path");

            var word = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Word", "pack.json"));
            Assert.True(word.Ops["replace"].Params!.ContainsKey("find") && word.Ops["replace"].Params!.ContainsKey("replace"), "word.replace 应声明 find/replace");

            var ppt = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Ppt", "pack.json"));
            Assert.True(ppt.Ops["fill"].Params!.ContainsKey("placeholder"), "ppt.fill 应声明 placeholder");
        });
            Run("模板目录：按名字找、缺了报目录、三类包都认 template", () =>
            {
                var home = Path.Combine(Path.GetTempPath(), "hta-tpl-" + Guid.NewGuid().ToString("N"));
                var before = Environment.GetEnvironmentVariable("HTA_HOME");
                Environment.SetEnvironmentVariable("HTA_HOME", home);
                HtaPaths.Reset();
                try
                {
                    var dir = Templates.Dir;
                    Assert.True(dir.StartsWith(home, StringComparison.OrdinalIgnoreCase), $"设了 HTA_HOME 时模板目录应在它下面：{dir}");
                    Directory.CreateDirectory(dir);
                    File.WriteAllText(Path.Combine(dir, "月报.docx"), "x");
                    File.WriteAllText(Path.Combine(dir, "季度.potx"), "x");
                    File.WriteAllText(Path.Combine(dir, "台账.xltx"), "x");

                    Assert.True(Path.GetFileName(Templates.Resolve("月报", "word")) == "月报.docx", "word 应按名字找到 .docx");
                    Assert.True(Path.GetFileName(Templates.Resolve("季度", "ppt")) == "季度.potx", "ppt 应认 .potx");
                    Assert.True(Path.GetFileName(Templates.Resolve("台账.xltx", "excel")) == "台账.xltx", "带扩展名也要能找到");
                    Assert.True(Templates.List("word").Contains("月报.docx"), "List 应列出 word 模板");
                    Assert.True(Templates.List("ppt").Count == 1, $"ppt 只应列 1 个：{string.Join("、", Templates.List("ppt"))}");

                    var thrown = false;
                    try { Templates.Resolve("没有这份", "word"); }
                    catch (OpException ex)
                    {
                        thrown = true;
                        Assert.Contains("模板不存在", ex.Message);
                        Assert.Contains(dir, ex.Message);
                        Assert.Contains("月报.docx", ex.Message);
                    }
                    Assert.True(thrown, "缺模板时应该抛 OpException");
                }
                finally
                {
                    Environment.SetEnvironmentVariable("HTA_HOME", before);
                    HtaPaths.Reset();
                    try { Directory.Delete(home, true); } catch { }
                }

                foreach (var item in new[]
                         {
                             (Dir: "Hta.Word", Op: "open", File: "WordAdapter.cs", Kind: "word"),
                             (Dir: "Hta.Ppt", Op: "open", File: "PptAdapter.cs", Kind: "ppt"),
                             (Dir: "Hta.Excel", Op: "open", File: "ExcelAdapter.cs", Kind: "excel"),
                         })
                {
                    var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", item.Dir, "pack.json"));
                    Assert.True(pack.Ops[item.Op].Params!.ContainsKey("template"), $"{item.Dir} 的 {item.Op} 应声明 template");
                    Assert.Contains("template", pack.Ops[item.Op].Desc);

                    var source = File.ReadAllText(Path.Combine(RepoRoot(), "src", item.Dir, item.File));
                    Assert.Contains($"Templates.Resolve(template, \"{item.Kind}\")", source);
                    Assert.Contains("File.Copy(templatePath, path, overwrite: true);", source);
                }
            });

        Run("excel 的 sort/dedupe 认表头文字，pivot 的 values/agg 写法与文档一致", () =>
        {
            var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Excel", "pack.json"));
            Assert.True(pack.Ops["sort"].Params!["by"].Contains("表头文字"), "sort.by 要说明可以写表头文字");
            Assert.True(pack.Ops["dedupe"].Params!["keys"].Contains("表头文字"), "dedupe.keys 要说明可以写表头文字");
            Assert.True(pack.Ops["pivot"].Params!.ContainsKey("agg"), "pivot 要声明顶层 agg");
            Assert.True(pack.Ops["pivot"].Params["values"].Contains("字符串"), "pivot.values 是字符串/字符串数组");
            Assert.False(pack.Ops["pivot"].Params["values"].Contains("{field,agg}"), "pivot.values 文档不能再教人写对象");

            var adapter = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "ExcelAdapter.cs"));
            Assert.True(adapter.Contains("ColumnByHeader"), "sort/dedupe 要按表头文字解析列");
        });

        Run("excel.sheet 支持 list，delete/select 的目标表写 sheet 或 name 都行", () =>
        {
            var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Excel", "pack.json"));
            var desc = pack.Ops["sheet"].Desc ?? "";
            Assert.True(desc.Contains("action=list"), "sheet 说明里要写 action=list");
            Assert.True(desc.Contains("写 sheet 或 name 都行"), "delete/select 要说明 sheet 与 name 等价");

            var adapter = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "ExcelAdapter.cs"));
            Assert.True(adapter.Contains("private object SheetTarget(Args args)"), "要有 SheetTarget：delete/select 允许用 name");
            Assert.True(adapter.Contains("case \"list\":"), "sheet 要真的实现 list 分支（不能只写在说明里）");
        });

        Run("包自描述：ps 包 18 个 op、17 个带 params，eval 归到 destructive", () =>
        {
            var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Photoshop", "pack.json"));
            Assert.Equal("ps", pack.App);
            Assert.Equal("com", pack.Transport);
            Assert.Equal(18, pack.Ops.Count);
            var withParams = pack.Ops.Count(kv => kv.Value.Params is { Count: > 0 });
            if (withParams != 17) throw new Exception($"ps 声明 params 的 op 数量不对：{withParams} != 17");
            Assert.Equal("destructive", pack.Ops["eval"].Tier);
            Assert.True(pack.Ops["open"].Params!.ContainsKey("path"), "ps.open 应声明 path");
            Assert.True(pack.Ops["export"].Params!.ContainsKey("out"), "ps.export 应声明 out");
            Assert.True(pack.Ops["layers"].Params!.ContainsKey("depth"), "ps.layers 应声明 depth");
            Assert.True(pack.Ops["eval"].Params!.ContainsKey("file"), "ps.eval 应声明 file（长脚本放文件里）");
            Assert.True(pack.Ops["text"].Params!.ContainsKey("content"), "ps.text 应声明 content");
            Assert.True(pack.Ops["selection"].Params!.ContainsKey("action"), "ps.selection 应声明 action");
            Assert.True(pack.Ops["place"].Params!.ContainsKey("path"), "ps.place 应声明 path");
            Assert.True(pack.Ops["save"].Params!.ContainsKey("path"), "ps.save 应声明 path（saveas 用）");
            Assert.True(pack.Ops["image"].Params!.ContainsKey("direction"), "ps.image 应声明 direction（flip 用）");
            Assert.True(pack.Ops["adjust"].Params!.ContainsKey("brightness"), "ps.adjust 应声明 brightness");
            var adjustDesc = pack.Ops["adjust"].Desc ?? "";
            Assert.True(adjustDesc.Contains("文字层"), "ps.adjust 的 desc 要说明「活动层是文字层时自动落到像素层」");
            Assert.True(adjustDesc.Contains("adjustedLayer"), "ps.adjust 的 desc 要说明结果里的 adjustedLayer");
            var fillTarget = pack.Ops["fill"].Params!["target"];
            Assert.True(fillTarget.Contains("没有选区"), "ps.fill 的 target 说明要写明「没有选区会直接报错」——空选区会弹 PS 模态框，见 72 号基准");
            foreach (var op in new[] { "save", "image", "adjust" })
            {
                Assert.True(pack.Ops[op].Example is { Length: > 0 }, $"ps.{op} 应有 example，方便 hta help");
            }
            foreach (var recipe in pack.Recipes)
            {
                foreach (var op in recipe.Ops) Assert.True(pack.Ops.ContainsKey(op), $"{recipe.Task} 引用了 {op}，但包里没有");
            }

            Assert.True(pack.Gotchas.Count > 0 && pack.Limits.Count > 0, "ps 包应有注意与边界");
        });
    }

    // ---------- 应用包 ----------

    private static void AppsTests()
    {
        Run("应用包清单：读取字段并通过校验", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-app-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            try
            {
                var file = Path.Combine(dir, "hta.app.json");
                File.WriteAllText(file,
                    "{\"id\":\"demo\",\"name\":\"Demo App\",\"layer\":\"L1\",\"version\":\"1.2.3\",\"entry\":\"Demo.dll\",\"description\":\"示例\"}");

                var manifest = AppManifest.Load(file);
                Assert.Equal("demo", manifest.Id);
                Assert.Equal("Demo App", manifest.Name);
                Assert.Equal("L1", manifest.Layer);
                Assert.Equal("1.2.3", manifest.Version);
                Assert.Equal("Demo.dll", manifest.Entry);
                manifest.Validate();
            }
            finally { Directory.Delete(dir, true); }
        });

        Run("应用包清单：坏 id 和缺 entry 被拒", () =>
        {
            var badId = Assert.Throws<OpException>(() => new AppManifest { Id = "../evil", Entry = "x.dll" }.Validate());
            Assert.Contains("id", badId.Message);

            var noEntry = Assert.Throws<OpException>(() => new AppManifest { Id = "ok" }.Validate());
            Assert.Contains("entry", noEntry.Message);

            var brokenJson = Path.Combine(Path.GetTempPath(), "hta-app-bad-" + Guid.NewGuid().ToString("N")[..8] + ".json");
            File.WriteAllText(brokenJson, "{ not json");
            try
            {
                Assert.Throws<OpException>(() => AppManifest.Load(brokenJson));
            }
            finally { File.Delete(brokenJson); }
        });

        Run("应用包清单：isolation 默认 process，只认 process/inproc", () =>
        {
            var manifest = new AppManifest { Id = "demo", Entry = "x.dll" };
            Assert.Equal("process", manifest.Isolation);
            Assert.Equal(0, manifest.Capabilities.Count);

            manifest.Isolation = "inproc";
            manifest.Capabilities.Add("uia");
            manifest.Validate();

            var bad = Assert.Throws<OpException>(() =>
                new AppManifest { Id = "demo", Entry = "x.dll", Isolation = "docker" }.Validate());
            Assert.Contains("isolation", bad.Message);
        });

        Run("应用包清单：sandbox 只认 normal/strict，capabilities 有词表", () =>
        {
            var manifest = new AppManifest { Id = "demo", Entry = "x.dll" };
            Assert.Equal("normal", manifest.Sandbox);
            Assert.True(!manifest.IsStrict, "默认不是 strict");

            manifest.Sandbox = "strict";
            manifest.Capabilities.AddRange(new[] { "com", "fs", "process" });
            manifest.Validate();
            Assert.True(manifest.IsStrict, "strict 应该被识别");

            var badSandbox = Assert.Throws<OpException>(() =>
                new AppManifest { Id = "demo", Entry = "x.dll", Sandbox = "appcontainer" }.Validate());
            Assert.Contains("sandbox", badSandbox.Message);

            var badCap = Assert.Throws<OpException>(() =>
                new AppManifest { Id = "demo", Entry = "x.dll", Capabilities = { "network" } }.Validate());
            Assert.Contains("network", badCap.Message);
        });

        Run("应用包清单：摘要写明 isolation/sandbox/capabilities", () =>
        {
            var bare = new AppManifest { Id = "demo", Entry = "x.dll" };
            Assert.Equal("isolation=process sandbox=normal capabilities=-", bare.Describe());

            var full = new AppManifest
            {
                Id = "excel",
                Entry = "x.dll",
                Sandbox = "strict",
                Capabilities = { "com", "fs" },
            };
            Assert.Equal("isolation=process sandbox=strict capabilities=com+fs", full.Describe());
        });

        Run("包升级：放宽档位/新增能力算扩权，收紧不算", () =>
        {
            var strict = new AppManifest
            {
                Id = "demo",
                Entry = "x.dll",
                Sandbox = "strict",
                Capabilities = { "clipboard", "fs" },
            };

            // 首次安装没有旧清单：不需要确认
            Assert.Equal(0, SandboxGuard.Loosenings(null, strict).Count);

            // 收紧：能力变少、档位不变
            var tighter = new AppManifest { Id = "demo", Entry = "x.dll", Sandbox = "strict", Capabilities = { "clipboard" } };
            Assert.Equal(0, SandboxGuard.Loosenings(strict, tighter).Count);

            // 放宽档位
            var relaxed = new AppManifest { Id = "demo", Entry = "x.dll", Sandbox = "normal", Capabilities = { "clipboard", "fs" } };
            var loosen = SandboxGuard.Loosenings(strict, relaxed);
            Assert.Equal(1, loosen.Count);
            Assert.Contains("strict", loosen[0]);

            // 新增能力（大小写不敏感）
            var wider = new AppManifest { Id = "demo", Entry = "x.dll", Sandbox = "strict", Capabilities = { "clipboard", "fs", "NET" } };
            var added = SandboxGuard.Loosenings(strict, wider);
            Assert.Equal(1, added.Count);
            Assert.Contains("net", added[0]);
        });

        SignatureTests();

        Run("应用包目录：发现好包、跳过坏包、同 id 去重", () =>
        {
            var root = Path.Combine(Path.GetTempPath(), "hta-catalog-" + Guid.NewGuid().ToString("N")[..8]);
            var old = Environment.GetEnvironmentVariable("HTA_APPS");
            Directory.CreateDirectory(root);
            try
            {
                void WriteApp(string folder, string id, string entry, bool createEntry)
                {
                    var dir = Path.Combine(root, folder);
                    Directory.CreateDirectory(dir);
                    File.WriteAllText(Path.Combine(dir, "hta.app.json"),
                        $"{{\"id\":\"{id}\",\"entry\":\"{entry}\"}}");
                    if (createEntry) File.WriteAllText(Path.Combine(dir, entry), "");
                }

                WriteApp("a-good", "good", "Good.dll", createEntry: true);
                WriteApp("b-missing-entry", "ghost", "Ghost.dll", createEntry: false);
                WriteApp("c-broken", "broken", "x.dll", createEntry: false);
                Directory.CreateDirectory(Path.Combine(root, "c-broken"));
                File.WriteAllText(Path.Combine(root, "c-broken", "hta.app.json"), "{ not json");
                WriteApp("d-dup", "good", "Good.dll", createEntry: true);
                Directory.CreateDirectory(Path.Combine(root, "e-no-manifest"));

                Environment.SetEnvironmentVariable("HTA_APPS", root);
                var catalog = new AppCatalog();
                var apps = catalog.Discover();

                Assert.Equal(1, apps.Count);
                Assert.Equal("good", apps[0].Id);
                Assert.Equal(Path.Combine(root, "a-good", "Good.dll"), apps[0].EntryPath);
                Assert.True(catalog.Warnings.Count >= 3, "坏包与重复包都应进警告：" + catalog.Warnings.Count);
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_APPS", old);
                Directory.Delete(root, true);
            }
        });
    }

    // ---------- 应用包签名 ----------

    private static void SignatureTests()
    {
        Run("包签名：按路径排序的摘要与文件顺序无关", () =>
        {
            var a = new Dictionary<string, string> { ["b.txt"] = "22", ["a.txt"] = "11" };
            var b = new Dictionary<string, string> { ["a.txt"] = "11", ["b.txt"] = "22" };
            Assert.Equal(PackSignature.Digest(a), PackSignature.Digest(b));
            Assert.True(PackSignature.Digest(a) != PackSignature.Digest(new Dictionary<string, string> { ["a.txt"] = "11" }), "少一个文件摘要应该不同");
        });

        Run("包签名：签名有效、改动文件后验签失败", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-sign-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            try
            {
                File.WriteAllText(Path.Combine(dir, "hta.app.json"), "{\"id\":\"demo\"}");
                File.WriteAllText(Path.Combine(dir, "Hta.Demo.dll"), "not-a-real-dll");

                using var key = PackSignature.GenerateKey();
                var id = PackSignature.Sign(dir, key);
                var signature = PackSignature.Load(dir);
                Assert.Equal(id, signature.KeyId);
                Assert.Equal(2, signature.Files.Count);
                PackSignature.VerifyDirectory(dir, signature, new[] { key });

                File.WriteAllText(Path.Combine(dir, "Hta.Demo.dll"), "tampered");
                var bad = Assert.Throws<OpException>(() => PackSignature.VerifyDirectory(dir, signature, new[] { key }));
                Assert.Contains("Hta.Demo.dll 被改过", bad.Message);
            }
            finally { Directory.Delete(dir, true); }
        });

        Run("包签名：多出未签名文件、缺少文件、陌生公钥都会拒绝", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-sign-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            try
            {
                File.WriteAllText(Path.Combine(dir, "a.txt"), "1");
                using var key = PackSignature.GenerateKey();
                PackSignature.Sign(dir, key);
                var signature = PackSignature.Load(dir);

                File.WriteAllText(Path.Combine(dir, "evil.txt"), "2");
                var extra = Assert.Throws<OpException>(() => PackSignature.VerifyDirectory(dir, signature, new[] { key }));
                Assert.Contains("多出未签名", extra.Message);
                File.Delete(Path.Combine(dir, "evil.txt"));

                using var other = PackSignature.GenerateKey();
                var stranger = Assert.Throws<OpException>(() => PackSignature.VerifyDirectory(dir, signature, new[] { other }));
                Assert.Contains("不受信任", stranger.Message);

                File.Delete(Path.Combine(dir, "a.txt"));
                var missing = Assert.Throws<OpException>(() => PackSignature.VerifyDirectory(dir, signature, new[] { key }));
                Assert.Contains("缺少文件", missing.Message);
            }
            finally { Directory.Delete(dir, true); }
        });

        Run("包签名：公钥导出/导入后 keyId 与验签能力不变", () =>
        {
            using var key = PackSignature.GenerateKey();
            using var reimported = PackSignature.ImportPublic(PackSignature.ExportPublic(key));
            Assert.Equal(PackSignature.Fingerprint(key), PackSignature.Fingerprint(reimported));

            var dir = Path.Combine(Path.GetTempPath(), "hta-sign-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            try
            {
                File.WriteAllText(Path.Combine(dir, "x.txt"), "hello");
                PackSignature.Sign(dir, key);
                PackSignature.VerifyDirectory(dir, PackSignature.Load(dir), new[] { reimported });
            }
            finally { Directory.Delete(dir, true); }
        });

        Run("包签名：吊销名单拦住旧签名，撤销后恢复，记录可读", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-sign-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            var revokedIds = new List<string>();
            try
            {
                File.WriteAllText(Path.Combine(dir, "a.txt"), "1");
                using var key = PackSignature.GenerateKey();
                var id = PackSignature.Sign(dir, key);
                var signature = PackSignature.Load(dir);

                PackSignature.VerifyDirectory(dir, signature, new[] { key });

                var entry = PackSignature.Revoke(id, "私钥泄漏");
                revokedIds.Add(id);
                Assert.Equal(id, entry.KeyId);
                Assert.Contains("私钥泄漏", entry.Reason);
                Assert.True(PackSignature.Revoke(id, "再说一次").When == entry.When, "重复吊销应返回旧记录");

                var blocked = Assert.Throws<OpException>(() => PackSignature.VerifyDirectory(dir, signature, new[] { key }));
                Assert.Contains("已被吊销", blocked.Message);
                Assert.Contains("私钥泄漏", blocked.Message);

                Assert.True(PackSignature.LoadRevoked().Any(r => r.KeyId == id), "吊销记录应能读出来");
                Assert.True(PackSignature.Unrevoke(id), "撤销应返回 true");
                revokedIds.Clear();
                Assert.False(PackSignature.Unrevoke(id), "再撤销一次应返回 false");

                PackSignature.VerifyDirectory(dir, signature, new[] { key });
            }
            finally
            {
                foreach (var id in revokedIds) PackSignature.Unrevoke(id);
                Directory.Delete(dir, true);
            }
        });

        Run("包签名：keyId 太短时报错，不会写坏名单", () =>
        {
            var bad = Assert.Throws<OpException>(() => PackSignature.Revoke("abc", "手滑"));
            Assert.Contains("keyId 太短", bad.Message);
        });

        Run("私钥保护：DPAPI 加密落盘，旧明文仍能读，换用户解不开时报清楚", () =>
        {
            using var key = PackSignature.GenerateKey();
            var pkcs8 = PackSignature.ExportPrivate(key);

            var sealedText = KeyVault.Protect(pkcs8);
            Assert.True(KeyVault.IsProtected(sealedText), "加密后的文本应带前缀");
            Assert.False(sealedText.Contains(pkcs8, StringComparison.Ordinal), "密文里不该出现明文 base64");
            Assert.Equal(pkcs8, KeyVault.Unprotect(sealedText));

            // 旧格式（明文 PKCS#8 base64）必须继续能签，否则已有密钥全废
            Assert.False(KeyVault.IsProtected(pkcs8), "明文不该被判成已加密");
            Assert.Equal(pkcs8, KeyVault.Unprotect("  " + pkcs8 + "\r\n"));

            var dir = Path.Combine(Path.GetTempPath(), "hta-key-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            try
            {
                var protectedFile = Path.Combine(dir, "dev.pk8");
                KeyVault.Save(protectedFile, pkcs8);
                var onDisk = File.ReadAllText(protectedFile);
                Assert.True(KeyVault.IsProtected(onDisk), "落盘应是加密格式");
                Assert.Equal(pkcs8, KeyVault.Load(protectedFile));

                var plainFile = Path.Combine(dir, "old.pk8");
                KeyVault.Save(plainFile, pkcs8, protect: false);
                Assert.False(KeyVault.IsProtected(File.ReadAllText(plainFile)), "--plain 写出的应是旧明文格式");
                Assert.Equal(pkcs8, KeyVault.Load(plainFile));

                var missing = Assert.Throws<OpException>(() => KeyVault.Load(Path.Combine(dir, "nope.pk8")));
                Assert.Contains("找不到私钥", missing.Message);

                var broken = Path.Combine(dir, "broken.pk8");
                File.WriteAllText(broken, KeyVault.Prefix + "not-base64!!");
                var decode = Assert.Throws<OpException>(() => KeyVault.Load(broken));
                Assert.Contains("私钥文件损坏", decode.Message);

                // 冒充「别处加密」的 blob：DPAPI 解不开时必须说清是用户/机器不匹配，而不是崩掉
                var foreign = Path.Combine(dir, "foreign.pk8");
                File.WriteAllText(foreign, KeyVault.Prefix + Convert.ToBase64String(new byte[] { 1, 2, 3, 4, 5, 6, 7, 8 }));
                var decrypt = Assert.Throws<OpException>(() => KeyVault.Load(foreign));
                Assert.Contains("私钥解密失败", decrypt.Message);
                Assert.Contains("--plain", decrypt.Message);
            }
            finally { Directory.Delete(dir, true); }
        });

        Run("分发索引：扫目录里的 .htapkg 建索引，签名后能验，改条目会被发现", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-index-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            var revoked = new List<string>();
            try
            {
                MakePackage(dir, "demo", "1.0.0", "测试包");

                var index = PackIndex.Build(dir);
                Assert.Equal(1, index.Entries.Count);
                var entry = index.Entries[0];
                Assert.Equal("demo", entry.Id);
                Assert.Equal("1.0.0", entry.Version);
                Assert.Equal("测试包", entry.Description);
                Assert.Equal("demo-1.0.0.htapkg", entry.File);
                Assert.Equal(64, entry.Sha256.Length);
                Assert.True(entry.Size > 0, "大小不该是 0");

                using var key = PackSignature.GenerateKey();
                var keyId = index.Sign(key);
                Assert.Equal(PackSignature.Fingerprint(key), keyId);
                index.Verify(new[] { key });

                var file = Path.Combine(dir, PackIndex.FileName);
                index.Save(file);
                var reloaded = PackIndex.Load(file);
                reloaded.Verify(new[] { key });

                reloaded.Entries[0].Version = "9.9.9";
                var tampered = Assert.Throws<OpException>(() => reloaded.Verify(new[] { key }));
                Assert.Contains("索引签名无效", tampered.Message);

                PackSignature.Revoke(keyId, "私钥泄漏");
                revoked.Add(keyId);
                var blocked = Assert.Throws<OpException>(() => index.Verify(new[] { key }));
                Assert.Contains("已被吊销", blocked.Message);
            }
            finally
            {
                foreach (var id in revoked) PackSignature.Unrevoke(id);
                Directory.Delete(dir, true);
            }
        });

        Run("分发远端：本地目录取索引、下载比摘要，被换掉的包会删掉", () =>
        {
            var remoteDir = Path.Combine(Path.GetTempPath(), "hta-remote-" + Guid.NewGuid().ToString("N")[..8]);
            var work = Path.Combine(Path.GetTempPath(), "hta-dl-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(remoteDir);
            Directory.CreateDirectory(work);
            try
            {
                var pkg = MakePackage(remoteDir, "demo", "1.0.0", "测试包");
                using var key = PackSignature.GenerateKey();
                var index = PackIndex.Build(remoteDir);
                index.Sign(key);
                index.Save(Path.Combine(remoteDir, PackIndex.FileName));

                var fetched = PackIndex.Fetch(remoteDir, out var baseDir);
                Assert.Equal(Path.GetFullPath(remoteDir), Path.GetFullPath(baseDir));
                fetched.Verify(new[] { key });

                var dest = Path.Combine(work, "demo.htapkg");
                fetched.Download(fetched.Entries[0], baseDir, dest);
                Assert.True(File.Exists(dest), "下载后文件应该在");
                Assert.Equal(new FileInfo(pkg).Length, new FileInfo(dest).Length);

                File.Delete(dest);
                var bytes = File.ReadAllBytes(pkg);
                bytes[^1] ^= 0xFF;
                File.WriteAllBytes(pkg, bytes);
                var bad = Assert.Throws<OpException>(() => fetched.Download(fetched.Entries[0], baseDir, dest));
                Assert.Contains("摘要不符", bad.Message);
                Assert.False(File.Exists(dest), "摘要不符的文件要删掉，别留个坏的");

                File.Delete(pkg);
                var missing = Assert.Throws<OpException>(() => fetched.Download(fetched.Entries[0], baseDir, dest));
                Assert.Contains("索引里的包不存在", missing.Message);
            }
            finally
            {
                Directory.Delete(remoteDir, true);
                Directory.Delete(work, true);
            }
        });

        Run("远端登记：只收绝对路径与 http，同名覆盖，移除返回真假", () =>
        {
            var remoteDir = Path.Combine(Path.GetTempPath(), "hta-remote-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(remoteDir);
            try
            {
                var added = Remote.Add("dev", remoteDir);
                Assert.Equal("dev", added.Name);
                Assert.True(Remote.Load().Any(r => r.Name == "dev" && r.Url == remoteDir), "登记后应能读回来");

                var again = Remote.Add("DEV", "http://127.0.0.1:9/index.json");
                Assert.Equal("http://127.0.0.1:9/index.json", again.Url);
                Assert.Equal(1, Remote.Load().Count(r => string.Equals(r.Name, "dev", StringComparison.OrdinalIgnoreCase)));

                var relative = Assert.Throws<OpException>(() => Remote.Add("bad", "相对/目录"));
                Assert.Contains("绝对路径或 http", relative.Message);
                Assert.Throws<OpException>(() => Remote.Add("", remoteDir));
                Assert.Throws<OpException>(() => Remote.Add("empty", "  "));

                var noIndex = Assert.Throws<OpException>(() => PackIndex.Fetch(remoteDir, out _));
                Assert.Contains("找不到索引", noIndex.Message);

                Assert.True(Remote.Remove("dev"), "存在时应返回 true");
                Assert.False(Remote.Remove("dev"), "再删一次应返回 false");
            }
            finally
            {
                Remote.Remove("dev");
                Directory.Delete(remoteDir, true);
            }
        });
    }

    /// <summary>造一个最小的 .htapkg（zip 里放包目录的 hta.app.json），返回文件路径。</summary>
    private static string MakePackage(string dir, string id, string version, string description)
    {
        var path = Path.Combine(dir, $"{id}-{version}.htapkg");
        Directory.CreateDirectory(dir);
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        var entry = zip.CreateEntry($"{id}/hta.app.json");
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(JsonSerializer.Serialize(new
        {
            id,
            name = description,
            version,
            description,
            entry = "Hta.Demo.dll",
            sandbox = "normal",
        }, Wire.Json));
        return path;
    }

    // ---------- 引擎 ----------

    private static void EngineTests()
    {
        Run("dry-run 不碰应用", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read", DryRun = true },
                new OpCall { Op = "fake.read" });

            Assert.Equal("dry", response.Results[0].Status);
            Assert.Equal(0, fake.Calls);
            Assert.True(response.Ok, "dry-run 应算成功");
        });

        Run("panic 标记：置上以后 op 全拒，dry-run 仍能看，清掉恢复", () =>
        {
            Panic.Clear();
            var fake = new FakeAdapter();

            var normal = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
            Assert.True(normal.Ok, "没有标记时应正常执行");

            Panic.Raise("今晚不跑了");
            Assert.True(Panic.IsSet(), "置上以后标记文件应存在");
            Assert.Contains("今晚不跑了", Panic.Describe() ?? "");

            var blocked = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
            Assert.Equal("error", blocked.Results[0].Status);
            Assert.Contains("已按 panic 要求中止", blocked.Results[0].Error!);
            Assert.Contains("今晚不跑了", blocked.Results[0].Error!);
            Assert.Equal(1, fake.Calls);   // 只有置标记之前那次真的执行了

            var dry = RunOps(fake, new RequestOptions { Consent = "read", DryRun = true }, new OpCall { Op = "fake.read" });
            Assert.Equal("dry", dry.Results[0].Status);
            Assert.Equal(1, fake.Calls);   // dry-run 摸不到应用

            Assert.True(Panic.Clear(), "清一个存在的标记应返回 true");
            Assert.False(Panic.IsSet(), "清完就不该还在");
            Assert.False(Panic.Clear(), "本来没有时返回 false");

            var after = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
            Assert.True(after.Ok, "清掉以后应恢复");
            Assert.Equal(2, fake.Calls);
        });
        Run("大结果落盘：超过阈值写文件并回路径，小结果原样，--no-spill 不落盘", () =>
        {
            var original = Spill.LimitBytes;
            try
            {
                Spill.LimitBytes = 1024;
                var fake = new FakeAdapter();

                var small = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
                var smallData = JsonSerializer.SerializeToElement(small.Results[0].Data, Wire.Json);
                Assert.False(smallData.TryGetProperty("spilled", out _), "小结果不该落盘");

                var big = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.big" });
                Assert.Equal("ok", big.Results[0].Status);
                var data = JsonSerializer.SerializeToElement(big.Results[0].Data, Wire.Json);
                Assert.True(data.GetProperty("spilled").GetBoolean(), "超过阈值应落盘");
                var path = data.GetProperty("path").GetString()!;
                Assert.True(File.Exists(path), $"落盘文件应存在：{path}");
                Assert.True(data.GetProperty("bytes").GetInt64() > 1024, "bytes 应大于阈值");
                var preview = data.GetProperty("preview").GetString()!;
                Assert.True(preview.Length <= Spill.PreviewChars, "预览不该超过上限");
                Assert.Contains("xxxx", preview);
                Assert.Contains(new string('x', 100), File.ReadAllText(path));

                var raw = RunOps(fake, new RequestOptions { Consent = "read", DisableSpill = true }, new OpCall { Op = "fake.big" });
                var rawData = JsonSerializer.SerializeToElement(raw.Results[0].Data, Wire.Json);
                Assert.False(rawData.TryGetProperty("spilled", out _), "--no-spill 时原样返回");
                Assert.Equal(8000, rawData.GetProperty("text").GetString()!.Length);

                Spill.LimitBytes = 0;
                var off = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.big" });
                var offData = JsonSerializer.SerializeToElement(off.Results[0].Data, Wire.Json);
                Assert.False(offData.TryGetProperty("spilled", out _), "阈值 0 表示整体关掉");
            }
            finally { Spill.LimitBytes = original; }
        });
        Run("宿主重放：只认传输层断线，业务错误不重试；重放过的结果标 recovered", () =>
        {
            Assert.True(WorkerAdapter.IsTransportFailure(
                new OpException("clipboard 的宿主进程调用失败：管道已关闭", new IOException("broken pipe"))), "包着 IO 的宿主失败应重放");
            Assert.True(WorkerAdapter.IsTransportFailure(new IOException("直接是 IO 错")), "IO 异常也算断线");
            Assert.False(WorkerAdapter.IsTransportFailure(new OpException("缺少参数 pth")), "业务错误不该重放");
            Assert.False(WorkerAdapter.IsTransportFailure(new OpException("Excel 说这个单元格是受保护的")), "业务错误不该重放");

            var fake = new FakeAdapter { RecoverNext = true };
            var response = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
            Assert.True(response.Results[0].Recovered, "重放过的结果应标 recovered");
            var json = JsonSerializer.SerializeToElement(response.Results[0], Wire.Json);
            Assert.True(json.GetProperty("recovered").GetBoolean(), "序列化出去也要带 recovered");

            var plain = RunOps(fake, new RequestOptions { Consent = "read" }, new OpCall { Op = "fake.read" });
            Assert.False(plain.Results[0].Recovered, "普通结果不标 recovered");
            Assert.False(JsonSerializer.SerializeToElement(plain.Results[0], Wire.Json).TryGetProperty("recovered", out _),
                "没重放时不该出现 recovered 字段");
        });
        Run("只读授权下回绝写操作", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.write" });

            Assert.Equal("error", response.Results[0].Status);
            Assert.Contains("mutate", response.Results[0].Error!);
            Assert.Equal(0, fake.Calls);
            Assert.False(response.Ok, "有失败就不算成功");
        });

        Run("破坏性操作需要单独授权", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "fake.wipe" });
            Assert.Equal("error", response.Results[0].Status);
            Assert.Contains("destructive", response.Results[0].Error!);
        });

        Run("幂等键：同一个写操作重放只执行一次", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);
            var engine = new OpEngine(registry, new Policy { MaxTier = "destructive" });
            var key = "t-" + Guid.NewGuid().ToString("N");
            var args = Json("{\"v\":\"hello\"}");

            OpRequest Request() => new()
            {
                Ops = new List<OpCall> { new() { Op = "fake.write", Args = args, IdempotencyKey = key } },
                Opts = new RequestOptions { Consent = "mutate" },
            };

            var first = engine.RunAsync(Request(), CancellationToken.None).GetAwaiter().GetResult();
            var second = engine.RunAsync(Request(), CancellationToken.None).GetAwaiter().GetResult();

            Assert.True(first.Ok, "第一次应成功");
            Assert.True(second.Ok, "重放也应成功");
            Assert.Equal(1, fake.Calls);
            Assert.True(!first.Results[0].Replayed, "第一次不是重放");
            Assert.True(second.Results[0].Replayed, "第二次是重放");
            Assert.True(second.Results[0].Ms <= first.Results[0].Ms, "重放不该比真执行更慢");
        });

        Run("幂等键：换参数用同一个 key 直接报错", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);
            var engine = new OpEngine(registry, new Policy { MaxTier = "destructive" });
            var key = "t-" + Guid.NewGuid().ToString("N");

            OpRequest Request(string v) => new()
            {
                Ops = new List<OpCall>
                {
                    new() { Op = "fake.write", Args = Json("{\"v\":\"" + v + "\"}"), IdempotencyKey = key },
                },
                Opts = new RequestOptions { Consent = "mutate" },
            };

            engine.RunAsync(Request("a"), CancellationToken.None).GetAwaiter().GetResult();
            var again = engine.RunAsync(Request("b"), CancellationToken.None).GetAwaiter().GetResult();

            Assert.Equal("error", again.Results[0].Status);
            Assert.Contains("参数不同", again.Results[0].Error!);
            Assert.Equal(1, fake.Calls);
        });

        Run("幂等键：read 不记账，非法的 key 直接拒", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);
            var engine = new OpEngine(registry, new Policy { MaxTier = "destructive" });
            var key = "t-" + Guid.NewGuid().ToString("N");

            OpRequest ReadOnce() => new()
            {
                Ops = new List<OpCall> { new() { Op = "fake.read", Args = Json("{\"v\":\"x\"}"), IdempotencyKey = key } },
                Opts = new RequestOptions { Consent = "read" },
            };

            engine.RunAsync(ReadOnce(), CancellationToken.None).GetAwaiter().GetResult();
            var second = engine.RunAsync(ReadOnce(), CancellationToken.None).GetAwaiter().GetResult();

            Assert.Equal(2, fake.Calls);
            Assert.True(!second.Results[0].Replayed, "read 永远不重放");

            var bad = engine.RunAsync(new OpRequest
            {
                Ops = new List<OpCall> { new() { Op = "fake.write", IdempotencyKey = "../escape" } },
                Opts = new RequestOptions { Consent = "mutate" },
            }, CancellationToken.None).GetAwaiter().GetResult();

            Assert.Equal("error", bad.Results[0].Status);
            Assert.Contains("idempotencyKey", bad.Results[0].Error!);
        });

        Run("幂等键：参数规范化与键顺序无关", () =>
        {
            var a = Idempotency.Signature("fake.write", Json("{\"a\":1,\"b\":[2,3]}"));
            var b = Idempotency.Signature("fake.write", Json("{\"b\":[2,3],\"a\":1}"));
            var c = Idempotency.Signature("fake.read", Json("{\"a\":1,\"b\":[2,3]}"));

            Assert.Equal(a, b);
            Assert.True(a != c, "不同 op 不能同签名");
            Assert.Equal("", Idempotency.Canonical(null));
        });
        Run("策略上限会收窄授权", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            var engine = new OpEngine(registry, new Policy { MaxTier = "read" });
            var response = engine.RunAsync(new OpRequest
            {
                Ops = new List<OpCall> { new() { Op = "fake.write" } },
                Opts = new RequestOptions { Consent = "mutate" },
            }, CancellationToken.None).GetAwaiter().GetResult();

            Assert.Equal("error", response.Results[0].Status);
        });

        Run("expect 命中", () =>
        {
            var fake = new FakeAdapter { Cell = 42.0 };
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"cell\":\"A1\",\"equals\":42}") });

            Assert.Equal("pass", response.Results[0].Expect);
            Assert.True(response.Ok, "校验通过应成功");
        });

        Run("expect 未命中", () =>
        {
            var fake = new FakeAdapter { Cell = 41.0 };
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"cell\":\"A1\",\"equals\":42}") });

            Assert.Contains("fail", response.Results[0].Expect!);
            Assert.Contains("41", response.Results[0].Expect!);
        });

        Run("expect 支持正则", () =>
        {
            var fake = new FakeAdapter { Cell = "abc-123" };
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"cell\":\"A1\",\"matches\":\"^abc-\\\\d+$\"}") });

            Assert.Equal("pass", response.Results[0].Expect);
        });

        Run("expect 检查文件存在", () =>
        {
            var path = Path.Combine(HtaPaths.Root, "probe.txt");
            HtaPaths.Ensure();
            File.WriteAllText(path, "x");

            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"file_exists\":\"" + path.Replace("\\", "\\\\") + "\"}") });

            Assert.Equal("pass", response.Results[0].Expect);
        });

        Run("expect 断言输出内容：data_contains / data_matches", () =>
        {
            var fake = new FakeAdapter();
            var hit = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"data_contains\":\"\\\"op\\\":\\\"read\\\"\"}") });
            Assert.Equal("pass", hit.Results[0].Expect);

            var regex = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"data_matches\":\"\\\"op\\\":\\\"re.d\\\"\"}") });
            Assert.Equal("pass", regex.Results[0].Expect);

            var miss = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Expect = Json("{\"data_contains\":\"绝不存在的串\"}") });
            Assert.Contains("fail", miss.Results[0].Expect!);
            Assert.Contains("绝不存在的串", miss.Results[0].Expect!);

            // 中文与 emoji 在 JSON 里是 \uXXXX，断言要按真字符匹配
            var unicode = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Args = Json("{\"v\":\"😀\"}"), Expect = Json("{\"data_contains\":\"😀\"}") });
            Assert.Equal("pass", unicode.Results[0].Expect);

            // 换行/制表符在 JSON 里是 \r\n\t，同样要还原
            var control = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read", Args = Json("{\"v\":\"A\\tB\"}"), Expect = Json("{\"data_contains\":\"A\\tB\"}") });
            Assert.Equal("pass", control.Results[0].Expect);
        });

        Run("stop-on-error 立刻中断", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read", ContinueOnError = false },
                new OpCall { Op = "fake.boom" },
                new OpCall { Op = "fake.read" });

            Assert.Equal(1, response.Results.Count);
            Assert.Equal("error", response.Results[0].Status);
        });

        Run("默认容错，继续执行后续 op", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.boom" },
                new OpCall { Op = "fake.read" });

            Assert.Equal(2, response.Results.Count);
            Assert.Equal("ok", response.Results[1].Status);
            Assert.Equal(1, response.Cost.Failed);
        });

        Run("汇总 diff 与 cost", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.read" },
                new OpCall { Op = "fake.read" });

            Assert.Contains("read 完成", response.Diff!);
            Assert.Equal(2, response.Cost.Ops);
            Assert.True(response.Cost.EstTokens > 0, "应该估算出 token");
            Assert.Equal("L0", response.Cost.Layer);
        });

        Run("用到 L1 时 cost.layer 升级", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.visual" });

            Assert.Equal("L1", response.Cost.Layer);
        });

        Run("未知应用报错但不崩", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "nope.read" });

            Assert.Equal("error", response.Results[0].Status);
            Assert.Contains("适配器", response.Results[0].Error!);
        });

        Run("未知 op 给出可用清单", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "fake.nothing" });

            Assert.Contains("可用", response.Results[0].Error!);
            Assert.Contains("read", response.Results[0].Error!);
        });

        Run("op 名缺前缀被拒绝", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions { Consent = "read" },
                new OpCall { Op = "read" });

            Assert.Contains("app.command", response.Results[0].Error!);
        });

        Run("策略可禁用指定 op", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            var engine = new OpEngine(registry, new Policy { DenyOps = new List<string> { "fake.read" } });
            var response = engine.RunAsync(new OpRequest
            {
                Ops = new List<OpCall> { new() { Op = "fake.read" } },
                Opts = new RequestOptions { Consent = "read" },
            }, CancellationToken.None).GetAwaiter().GetResult();

            Assert.Contains("策略禁用", response.Results[0].Error!);
        });

        Run("策略可禁用能力：op 直接拒（dry-run 也拒），没用到该能力的 op 照跑", () =>
        {
            // 包清单声明了能力不算数——本机策略说"这台机器不许用屏幕"才是硬约束。
            const string pack = """
            {
              "app": "fake",
              "title": "Fake App",
              "transport": "uia",
              "ops": {
                "look": { "tier": "read",   "layer": "L0", "desc": "要屏幕", "caps": ["screen"] },
                "type": { "tier": "mutate", "layer": "L0", "desc": "要输入", "caps": ["input"] },
                "read": { "tier": "read",   "layer": "L0", "desc": "纯读，不需要能力" }
              }
            }
            """;

            var fake = new FakeAdapter(pack);
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            var engine = new OpEngine(registry, new Policy
            {
                MaxTier = "destructive",
                DenyCapabilities = new List<string> { "Screen" },
            });

            OpResponse RunOne(OpCall call, string consent, bool dryRun = false) =>
                engine.RunAsync(new OpRequest
                {
                    Ops = new List<OpCall> { call },
                    Opts = new RequestOptions { Consent = consent, DryRun = dryRun },
                }, CancellationToken.None).GetAwaiter().GetResult();

            var blocked = RunOne(new OpCall { Op = "fake.look" }, "read");
            Assert.Equal("error", blocked.Results[0].Status);
            Assert.Contains("denyCapabilities", blocked.Results[0].Error!);
            Assert.Contains("screen", blocked.Results[0].Error!);
            Assert.Equal(0, fake.Calls);   // 拒在执行之前，适配器一次都没被调

            var dry = RunOne(new OpCall { Op = "fake.look" }, "read", dryRun: true);
            Assert.Equal("error", dry.Results[0].Status);
            Assert.Contains("denyCapabilities", dry.Results[0].Error!);

            var allowed = RunOne(new OpCall { Op = "fake.type" }, "mutate");
            Assert.Equal("ok", allowed.Results[0].Status);   // input 没被禁

            var untouched = RunOne(new OpCall { Op = "fake.read" }, "read");
            Assert.Equal("ok", untouched.Results[0].Status); // 不需要能力的 op 不受影响
        });

        Run("策略里把能力名拼错会在启动时报错，不静默放行", () =>
        {
            var registry = new AdapterRegistry();
            registry.Register("fake", () => new FakeAdapter());

            var ex = Assert.Throws<OpException>(() =>
                new OpEngine(registry, new Policy { DenyCapabilities = new List<string> { "camera" } }));
            Assert.Contains("denyCapabilities", ex.Message);
            Assert.Contains("camera", ex.Message);
            Assert.Contains("screen", ex.Message);   // 提示可用词表
        });
    }

    // ---------- 预热 ----------

    private static void PrewarmTests()
    {
        Run("预热会转发给每个适配器", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            registry.PrewarmAll();

            Assert.Equal(1, fake.Warms);
        });

        Run("预热失败不影响其他适配器", () =>
        {
            var bad = new FakeAdapter { ThrowOnPrewarm = true };
            var good = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("bad", () => bad);
            registry.Register("good", () => good);

            registry.PrewarmAll();

            Assert.Equal(1, good.Warms);
        });

        Run("预热是幂等的（重复调用不报错）", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            registry.PrewarmAll();
            registry.PrewarmAll();

            Assert.Equal(2, fake.Warms);
        });
    }

    // ---------- 复用开关（--keep-open） ----------

    private static void ReuseTests()
    {
        Run("KeepOpen=true：收尾时不回收适配器", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry { KeepOpen = true };
            registry.Register("fake", () => fake);

            _ = registry.Get("fake");
            registry.DisposeAsync().AsTask().GetAwaiter().GetResult();

            Assert.Equal(0, fake.Disposals);
        });

        Run("KeepOpen=false：收尾照常回收（默认行为不变）", () =>
        {
            var fake = new FakeAdapter();
            var registry = new AdapterRegistry();
            registry.Register("fake", () => fake);

            _ = registry.Get("fake");
            registry.DisposeAsync().AsTask().GetAwaiter().GetResult();

            Assert.Equal(1, fake.Disposals);
        });

        Run("keepOpen 走 JSON 往返（CLI 与守护进程/HTTP 都认）", () =>
        {
            var json = Wire.Serialize(new RequestOptions { KeepOpen = true });
            Assert.True(json.Contains("\"keepOpen\":true"), "序列化后应带 keepOpen:true，实际：" + json);

            var back = JsonSerializer.Deserialize<RequestOptions>(json, Wire.Json)!;
            Assert.True(back.KeepOpen, "解析后 keepOpen 丢了");
        });

        Run("附着到用户实例时，只关本次打开的工作簿/文档", () =>
        {
            var excel = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "ExcelAdapter.cs"));
            Assert.True(excel.Contains("if (!_created) CloseOwnBooks();"), "用户实例上收尾要关自己开的工作簿");
            Assert.True(excel.Contains("private readonly List<string> _openedBooks"), "要记住自己开了哪些工作簿");
            Assert.True(excel.Contains("SaveChanges=false：中间产物不落盘"), "关工作簿时不保存中间产物");
            Assert.True(excel.Contains("用户自己开的工作簿一律不动"), "说明里要写清不碰用户的工作簿");

            var word = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Word", "WordAdapter.cs"));
            Assert.True(word.Contains("if (_docOurs && !_created)"), "用户实例上收尾要关自己开的文档");
            Assert.True(word.Contains("SaveChanges=0：中间产物不落盘"), "关文档时不保存中间产物");
            Assert.True(word.Contains("_docOurs = false;   // 用户本来就开着"), "复用的文档不能记成自己的");

            var ppt = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Ppt", "PptAdapter.cs"));
            Assert.True(ppt.Contains("public void EndOfRun(bool keepOpen)"), "PPT 也要每请求收尾（守护进程里 DisposeAsync 等不到）");
            Assert.True(ppt.Contains("_presOurs = _created;"), "附着到用户实例里的文稿不能记成自己的");
            Assert.True(ppt.Contains("_presOurs = true;"), "自己 Open 的文稿要记成自己的");
            Assert.True(ppt.Contains("已关闭本次运行打开的演示文稿（用户的实例不动）"), "收尾要关自己开的文稿、并写清不动用户的");
            Assert.True(ppt.Contains("Com.Set(_pres, \"Saved\", true);"), "关之前先标记已保存，否则弹保存框卡死请求");

            // 回归过：Save() 不读 args，ppt.save {path} 静默存回原文件（基准 60/71/96 三条一直红）。
            Assert.True(ppt.Contains("\"save\" => Save(args)"), "ppt.save 要把 args 传进 Save，否则 path 被静默忽略");
            Assert.True(ppt.Contains("private OpOutcome Save(Args args)"), "Save 要接收 args");
            Assert.True(ppt.Contains("Call(pres, \"SaveAs\", 2, full, 24)"),
                "另存用 SaveAs + 24（ppSaveAsOpenXMLPresentation）；32 是 PDF，会把 .pptx 存成 PDF");
            Assert.True(ppt.Contains("diff: $\"另存为 {Path.GetFileName(full)}\""), "另存要能看出来（diff 写新文件名）");
        });

        Run("每请求收尾：守护进程里也关掉自己拉起的窗口/文档", () =>
        {
            // 守护进程里适配器是常驻的，DisposeAsync 只在退出时跑一次；没有这条钩子，
            // 基准每跑一条任务就在用户桌面上多留一个记事本/文档窗口。
            var packs = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Core", "Packs.cs"));
            Assert.True(packs.Contains("void EndOfRun(bool keepOpen) { }"), "接口要有一条默认空实现的收尾钩子");
            Assert.True(packs.Contains("public void EndOfRun(IEnumerable<string> apps, bool keepOpen)"),
                "注册表要按本次用到的应用转发收尾");
            Assert.True(packs.Contains("收尾尽力而为"), "单个应用收尾失败不能影响其它应用");

            var engine = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Core", "Engine.cs"));
            Assert.True(engine.Contains("_registry.EndOfRun(apps, request.Opts.KeepOpen);"),
                "请求结束（成功、失败、取消都算）都要收尾");
            Assert.True(engine.Contains("var outer = Interlocked.Increment(ref _depth) == 1;"),
                "只有最外层请求才收尾");
            Assert.True(engine.Contains("await RunCoreAsync(inner, ct)"),
                "脚本的每一步不能单独收尾，否则第 1 步打开、第 2 步就报没有打开");
            Assert.False(engine.Contains("await RunAsync(inner, ct)"),
                "脚本/回滚里不能再调会收尾的 RunAsync");

            var gate = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Core", "AppGate.cs"));
            Assert.True(gate.Contains("public void EndOfRun(bool keepOpen) => _inner.EndOfRun(keepOpen);"),
                "收尾要穿过授权壳");

            var worker = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Core", "AppWorker.cs"));
            Assert.True(worker.Contains("Cmd = \"endrun\""), "跨进程要发 endrun 命令");

            var cli = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Cli", "Program.cs"));
            Assert.True(cli.Contains("case \"endrun\":"), "应用包宿主进程要处理 endrun");

            foreach (var (app, file) in new[]
                     {
                         ("uia", Path.Combine("src", "Hta.Uia", "UiaAdapter.cs")),
                         ("excel", Path.Combine("src", "Hta.Excel", "ExcelAdapter.cs")),
                         ("word", Path.Combine("src", "Hta.Word", "WordAdapter.cs")),
                     })
            {
                var text = File.ReadAllText(Path.Combine(RepoRoot(), file));
                Assert.True(text.Contains("public void EndOfRun(bool keepOpen)"), $"{app} 要能按请求收尾");
            }

            var wordAdapter = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Word", "WordAdapter.cs"));
            Assert.True(wordAdapter.Contains("Com.Set(_doc, \"Saved\", true)"),
                "关文档前要压住「是否保存」的模态框，否则请求会挂在那里");
            Assert.True(wordAdapter.Contains("保存对此文件所做的更改"), "注释要写明踩过的坑");
        });

        Run("Excel：ROT 里的实例要按 pid 核对，带文档启动打开的簿算本次归属", () =>
        {
            // 冷启动实测会出现两个 EXCEL 进程（带文档启动那个被收掉、CoCreate 又起一个）。
            // GetActiveObject 给的是先登记的那个，不核对 pid 就会把工作簿开进别人的实例，
            // 收尾关的是另一个实例里的簿，旧窗口留在桌面上。
            var excel = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Excel", "ExcelAdapter.cs"));
            Assert.True(excel.Contains("if (pid is int wantPid && PidOf(app) is int actual && actual != 0 && actual != wantPid)"),
                "等 ROT 时要按 pid 核对拿到的实例");
            Assert.True(excel.Contains("ROT 里的实例属于 pid="), "附错实例要留下 trace，便于事后定位");

            Assert.True(excel.Contains("private bool IsFromOurLaunch(object app)"),
                "要能判断实例是不是本进程拉起的");
            Assert.True(excel.Contains("if (IsFromOurLaunch(app)) TrackOwned(existing);"),
                "带文档启动打开的簿不能因为 FindOpen 命中就被当成用户资源");
            Assert.True(excel.Contains("private void TrackOwned(object book)"), "归属要记进 _openedBooks");
            Assert.True(excel.Contains("CloseOwnBooksInOtherInstances(_openedBooks.ToList());"),
                "收尾要兜底关掉另一个 EXCEL 实例里的同一份簿");
            Assert.True(excel.Contains("Com.Set(book, \"Saved\", true);   // 先标记已保存"),
                "跨实例关簿也要压住「是否保存」");
            Assert.True(excel.Contains("DiscardLaunch(proc?.Id, before);"),
                "启动失败要按「启动前没有的进程」整体收掉，不能只收一个 pid");
            Assert.True(excel.Contains("private static string SafeWindowTitle(Process p)"),
                "多实例时优先挑已经有窗口的那个，别在空壳上白等");
        });
    }

    // ---------- PDF ----------

    private static void PdfTests()
    {
        Run("HTA_SOFFICE 指定的 soffice 被优先采用", () =>
        {
            var fake = Path.Combine(Path.GetTempPath(), "soffice-" + Guid.NewGuid().ToString("N")[..6] + ".exe");
            File.WriteAllText(fake, "");
            var before = Environment.GetEnvironmentVariable("HTA_SOFFICE");
            try
            {
                Environment.SetEnvironmentVariable("HTA_SOFFICE", fake);
                var found = PdfConverter.Find();
                Assert.True(string.Equals(found, fake, StringComparison.OrdinalIgnoreCase),
                    $"期望 {fake}，实际 {found ?? "null"}");
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_SOFFICE", before);
                try { File.Delete(fake); } catch { /* 删不掉不影响断言 */ }
            }
        });

        Run("HTA_SOFFICE 指向不存在的文件时给出明确报错", () =>
        {
            var missing = Path.Combine(Path.GetTempPath(), "nope-" + Guid.NewGuid().ToString("N")[..6] + ".exe");
            var before = Environment.GetEnvironmentVariable("HTA_SOFFICE");
            try
            {
                Environment.SetEnvironmentVariable("HTA_SOFFICE", missing);
                Assert.Throws<OpException>(() => PdfConverter.Find());
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_SOFFICE", before);
            }
        });
    Run("程序被复制到别处时，靠 HTA_HOME 找回仓库里的 LibreOffice", () =>
        {
            var root = Path.Combine(Path.GetTempPath(), "hta-repo-" + Guid.NewGuid().ToString("N")[..6]);
            var home = Path.Combine(root, ".tools", "hta");
            var fake = Path.Combine(root, ".tools", "libreoffice", "program", "soffice.exe");
            Directory.CreateDirectory(Path.GetDirectoryName(fake)!);
            Directory.CreateDirectory(home);
            File.WriteAllText(fake, "");

            var beforeHome = Environment.GetEnvironmentVariable("HTA_HOME");
            var beforeRepo = Environment.GetEnvironmentVariable("HTA_REPO");
            try
            {
                Environment.SetEnvironmentVariable("HTA_HOME", home);
                Environment.SetEnvironmentVariable("HTA_REPO", null);
                var found = PdfConverter.RepoPortable();
                Assert.True(string.Equals(found, fake, StringComparison.OrdinalIgnoreCase),
                    $"期望 {fake}，实际 {found ?? "null"}");
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_HOME", beforeHome);
                Environment.SetEnvironmentVariable("HTA_REPO", beforeRepo);
                try { Directory.Delete(root, true); } catch { /* 删不掉不影响断言 */ }
            }
        });
    }

    // ---------- STA 调度 ----------

    private static void StaDispatcherTests()
    {
        Run("两次调度落在同一条 STA 线程上（线程一直活着）", () =>
        {
            var dispatcher = new StaDispatcher();
            var first = dispatcher.Run(() => Thread.CurrentThread.ManagedThreadId);
            Thread.Sleep(50);
            var second = dispatcher.Run(() => Thread.CurrentThread.ManagedThreadId);

            Assert.Equal(first, second);
            Assert.Equal(first, dispatcher.ThreadId);
            Assert.True(first != Thread.CurrentThread.ManagedThreadId, "活不能在调用方线程上跑");
            Assert.Equal(ApartmentState.STA, dispatcher.Run(() => Thread.CurrentThread.GetApartmentState()));
        });

        Run("STA 线程上的异常原样抛回调用方", () =>
        {
            var dispatcher = new StaDispatcher();
            var thrown = false;
            try
            {
                dispatcher.Run<object?>(() => throw new OpException("炸了"));
            }
            catch (OpException ex)
            {
                thrown = ex.Message == "炸了";
            }

            Assert.True(thrown, "异常没有原样抛回来");
        });

        Run("进程内调试模式：每个 op 与收尾都派发到同一条 STA 线程", () =>
        {
            // 默认架构每包一个宿主进程，COM 亲和天然成立；HTA_APP_INPROC=1 时引擎跑在
            // 调用方线程（MTA），必须靠 StaAdapter 把每次调用搬回 STA。
            var dispatcher = new StaDispatcher("test-inproc-sta");
            var fake = new FakeAdapter();
            var adapter = new StaAdapter(fake, dispatcher);

            var outcome = adapter.ExecuteAsync("read", Args.Empty, CancellationToken.None)
                .GetAwaiter().GetResult();

            Assert.True(outcome.Data is not null, "op 应该有返回数据");
            Assert.Equal(dispatcher.ThreadId, fake.LastThreadId);
            Assert.True(fake.LastThreadId != Environment.CurrentManagedThreadId, "op 不该在调用方线程上跑");

            adapter.EndOfRun(false);
            Assert.Equal(1, fake.EndRuns);
            Assert.Equal(dispatcher.ThreadId, fake.LastEndRunThreadId);
        });
    }
    // ---------- Excel 启动/附着 ----------

    private static void ExcelLaunchTests()
    {
        Run("含空格和中文的文档路径整体加引号", () =>
        {
            Assert.Equal("\"C:\\Users\\demo\\我的 文档\\demo.xlsx\"",
                ExcelLaunch.Quote(@"C:\Users\demo\我的 文档\demo.xlsx"));
        });

        Run("路径里的引号被转义", () =>
        {
            Assert.Equal("\"a\\\"b.xlsx\"", ExcelLaunch.Quote("a\"b.xlsx"));
        });

        Run("附着先试 EXCEL7、再退 XLMAIN", () =>
        {
            // 顺序有讲究：XLMAIN 上取 NATIVEOM 会 E_FAIL，先试它等于白等一个 2 秒节拍
            Assert.Equal(2, ExcelLaunch.WindowClasses.Length);
            Assert.Equal("EXCEL7", ExcelLaunch.WindowClasses[0]);
            Assert.Equal("XLMAIN", ExcelLaunch.WindowClasses[1]);
        });

        Run("预热工作簿落在 HTA 状态目录", () =>
        {
            var path = ExcelLaunch.ScratchPath();
            Assert.True(path.StartsWith(HtaPaths.Root, StringComparison.OrdinalIgnoreCase),
                $"期望在 {HtaPaths.Root} 下，实际 {path}");
            Assert.Equal(ExcelLaunch.ScratchFileName, Path.GetFileName(path));
        });

        Run("认得受保护视图的中英标题", () =>
        {
            // 认出来才能及时放弃"带文档启动"：实测这条路要 11.8 秒才给对象模型，
            // 基准里被拖成 30 秒；改用 COM 打开只要 0.47 秒。
            var titles = new[]
            {
                "受保护的视图 - 12-condformat.xlsx",
                "12.xlsx [受保护的视图]",
                "Protected View - 12.xlsx",
                "12.xlsx [受保護的檢視]",
            };
            foreach (var title in titles)
                Assert.True(ExcelLaunch.IsProtectedViewTitle(title), $"这个标题应该算受保护视图：{title}");
        });

        Run("网络标记：认出 ZoneId、能清掉，清完不报错", () =>
        {
            // 从网上下载的 xlsx 带 Zone.Identifier 流，Excel 会进受保护视图——COM 里根本
            // 找不到这份工作簿。这里验的是识别与清除这一层，真 Excel 走基准 34。
            var dir = Path.Combine(Path.GetTempPath(), "hta-motw-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            var file = Path.Combine(dir, "down.xlsx");
            File.WriteAllText(file, "not really a workbook");
            try
            {
                Assert.False(Motw.HasMark(file), "刚写的文件不该有网络标记");
                Assert.True(Motw.ZoneId(file) is null, "没有标记时 ZoneId 应该是 null");
                Assert.Contains("没有网络标记", Motw.Describe(file));
                Assert.False(Motw.Clear(file), "没有标记时 Clear 应该返回 false");

                try
                {
                    File.WriteAllText(Motw.StreamPath(file), "[ZoneTransfer]\r\nZoneId=3\r\n");
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    // 非 NTFS（或备用数据流被禁）就打不上标记，这一条在该环境无意义。
                    Console.WriteLine($"跳过：这个卷打不上 Zone.Identifier（{ex.Message}）");
                    return;
                }

                Assert.True(Motw.HasMark(file), "写了 Zone.Identifier 之后应该认得出来");
                Assert.Equal(3, Motw.ZoneId(file)!.Value);
                Assert.Contains("ZoneId=3", Motw.Describe(file));
                Assert.Contains("受保护的视图", Motw.Describe(file));
                Assert.True(Motw.Clear(file), "有标记时 Clear 应该返回 true");
                Assert.False(Motw.HasMark(file), "清掉以后不该再有标记");
                Assert.False(Motw.Clear(file), "再清一次仍然返回 false（幂等）");
            }
            finally
            {
                try { Directory.Delete(dir, true); } catch { }
            }
        });

        Run("普通标题不算受保护视图", () =>
        {
            Assert.False(ExcelLaunch.IsProtectedViewTitle("12-condformat.xlsx - Excel"), "普通工作簿标题被误判成 PV");
            Assert.False(ExcelLaunch.IsProtectedViewTitle("Excel"), "只写着 Excel 的标题被误判成 PV");
            Assert.False(ExcelLaunch.IsProtectedViewTitle(""), "空标题被误判成 PV");
            Assert.False(ExcelLaunch.IsProtectedViewTitle(null), "null 标题被误判成 PV");
        });
    }

    // ---------- 脚本编码 ----------

    private static void ScriptEncodingTests()
    {
        Run("scripts 下的 .cmd 必须是纯 ASCII", () =>
        {
            // cmd.exe 按系统代码页（GBK）读批处理：UTF-8 的中文注释会被拆成垃圾命令执行。
            // 已经踩过两次（watch-excel-start.cmd、hta.cmd 的 TMP 说明）。
            var dir = RepoDir("scripts");
            var bad = new List<string>();
            foreach (var file in Directory.GetFiles(dir, "*.cmd"))
            {
                var bytes = File.ReadAllBytes(file);
                var name = Path.GetFileName(file);
                if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                    bad.Add($"{name}（带 BOM）");
                else if (bytes.Any(b => b > 0x7F))
                    bad.Add(name);
            }

            Assert.True(bad.Count == 0, $"这些 .cmd 里有非 ASCII 字符：{string.Join("、", bad)}");
        });

        Run("scripts 下的 .ps1 必须带 UTF-8 BOM", () =>
        {
            // 没有 BOM 时 PowerShell 5.1 按 GBK 读源码，中文全变乱码、语法直接报错。
            var dir = RepoDir("scripts");
            var bad = Directory.GetFiles(dir, "*.ps1")
                .Where(file =>
                {
                    var bytes = File.ReadAllBytes(file);
                    return bytes.Length < 3 || bytes[0] != 0xEF || bytes[1] != 0xBB || bytes[2] != 0xBF;
                })
                .Select(Path.GetFileName)
                .ToList();

            Assert.True(bad.Count == 0, $"这些 .ps1 没有 UTF-8 BOM：{string.Join("、", bad)}");
        });
    }

    private static void RunnerTests()
    {
        Run("常驻执行器：源码、构建脚本、提交客户端与说明都在", () =>
        {
            // 执行器是 Low 会话借 Medium 权限的唯一通路（PS/Office 大多靠它），
            // 文件被挪走或删掉时先在测试里红，比运行时才发现好。
            foreach (var rel in new[]
                     {
                         @"src\Hta.Runner.Fx\Program.cs", @"scripts\build-runner.ps1",
                         @"scripts\submit-job.ps1", @"docs\runner.md",
                     })
                Assert.True(File.Exists(Path.Combine(RepoRoot(), rel)), $"缺少 {rel}");

            var doc = File.ReadAllText(Path.Combine(RepoRoot(), "docs", "runner.md"));
            Assert.True(doc.Contains("submit-job.ps1") && doc.Contains("HtaRunnerFx") &&
                        doc.Contains("setintegritylevel"), "docs/runner.md 要写清入口、心跳与 icacls 提权步骤");
        });

        Run("批跑器：只有一条 op 的任务也要序列化成数组", () =>
        {
            // 曾经 $json.ops 单条时是 PSCustomObject，ConvertTo-Json 出来是个对象而不是数组，
            // exec.script 读 steps 直接报「steps 不是数组」。这里钉住 @() 包裹与数组分支。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("$json -is [array]") && text.Contains("@($json.ops)"),
                "bench.ps1 要用 @($json.ops) 把单条 ops 也包成数组");
        });

        Run("批跑器：任务编号按整串数字取，三位数任务不能截成两位", () =>
        {
            // 曾经 Prefix 用 BaseName.Substring(0, 2)：120 号任务得到 "12"，Close-TaskDocuments
            // 按 "^12-" 永远匹配不到 "120-new.docx"，120/121 的 Word 文档会一直开着，
            // 跑到后面五十几号时还挂在桌面上。这里钉住"整串数字"的取法。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("[regex]::Match($f.BaseName, '^\\d+').Value"),
                "bench.ps1 的任务编号要按 ^\\d+ 取整串数字");
            Assert.True(!text.Contains(".Substring(0, 2)"),
                "不要再按前两个字符截编号（120 会变成 12）");
        });

        Run("批跑器：UIA 任务前后要清掉记事本的会话恢复状态", () =>
        {
            // Windows 11 记事本默认"继续上次会话"：强杀带未保存文字的记事本后，下次启动会把
            // 那段文字恢复出来。103 号写「旧页内容-103」，于是后面每条 UIA 任务都先带着它。
            // 状态在 LocalState 的 TabState/WindowState，删掉才会是空白页。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("function Reset-Notepad"), "bench.ps1 要有 Reset-Notepad");
            Assert.True(text.Contains("TabState") && text.Contains("WindowState"),
                "Reset-Notepad 要清 TabState 与 WindowState");
            Assert.True(text.Contains("$item.Set -match '(^|\\+)uia(\\+|$)')) { $null = Reset-Notepad }"),
                "每条 UIA 任务开跑前要先 Reset-Notepad");
        });

        Run("批跑器：Photoshop 清场先关文档再不弹框退出，不能直接 Quit", () =>
        {
            // 137 号任务在 Photoshop 里留了未保存文档，跨组 Reset-App 走 Quit 时弹出
            // 「要在退出之前存储对文档“HTA”的更改吗?」模态框——COM 通道从此被堵死，
            // 后面 111/112 各挂 300 秒。ps 要先按 DONOTSAVECHANGES 关掉文档，再强杀进程。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("if ($app -eq 'ps')"), "Reset-App 要单列 ps 分支");
            Assert.True(text.Contains("DoJavaScript("), "ps 分支要先用 DoJavaScript 关文档");
            Assert.True(text.Contains("SaveOptions.DONOTSAVECHANGES"), "关文档不能落盘");
            var branch = text.IndexOf("if ($app -eq 'ps')", StringComparison.Ordinal);
            var quit = text.IndexOf("$obj.Quit()", branch, StringComparison.Ordinal);
            var other = text.IndexOf("else {", branch, StringComparison.Ordinal);
            Assert.True(other > branch && quit > other, "Quit 只能留在 else 分支里，ps 走自己的路");
        });

        Run("批跑器：开工前先清 ps，上一轮卡在模态框上的实例不能带进 ps 组", () =>
        {
            // 模态框版 PS 的 COM 通道是死的；Reset-ForGroup('ps') 又把它当"下一组要用"留着，
            // 于是第一条 ps 任务（111）直接挂 360 秒。开工前必须单独 Reset-App 'ps'。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            var loop = text.IndexOf("foreach ($item in $plan)", StringComparison.Ordinal);
            Assert.True(loop > 0, "要能找到任务循环");
            var head = text.Substring(0, loop);
            var last = head.LastIndexOf("Reset-StalePs", StringComparison.Ordinal);
            Assert.True(last > 0, "任务循环之前要 Reset-StalePs（按进程清，不碰 COM）");
        });

        Run("Photoshop 适配器：退出前先按 DONOTSAVECHANGES 关文档，别让 Quit 弹保存框", () =>
        {
            // 基准跑完、守护进程退场时适配器 DisposeAsync 会 Quit 自己拉起的 PS。只要还有
            // 未保存文档，Quit 就弹模态框、PS 卡在那里，下一轮基准第一条 ps 任务挂到超时。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Photoshop", "PhotoshopAdapter.cs"));
            var dispose = text.IndexOf("public ValueTask DisposeAsync()", StringComparison.Ordinal);
            Assert.True(dispose > 0, "要能找到 DisposeAsync");
            var quit = text.IndexOf("Com.Run(app, \"Quit\")", dispose, StringComparison.Ordinal);
            var close = text.IndexOf("SaveOptions.DONOTSAVECHANGES", dispose, StringComparison.Ordinal);
            Assert.True(close > dispose && quit > close, "关文档要在 Quit 之前");
        });

        Run("批跑器：-Only 编号精确匹配，独立套件的产物目录也清干净", () =>
        {
            // ① `-Only 01,02,...,13` 在 PowerShell 里会被转成整数 1,2,3,4,13，再按子串匹配
            //    就变成"跑 106/107/108 和整轮 138 条"——本想跑 5 条，结果跑掉 8 分钟。
            // ② examples\bench-excel 的任务把产物写死在 artifacts\bench-excel\，和 -Out 不是同一个目录：
            //    只清 $Out 会留下上一次的工作簿，第二次跑就报"此名称已被使用""区域无效：A1:C7"。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("$num -eq [int]$_"), "-Only 里的数字要按编号整数比较，不能子串匹配");
            Assert.True(text.Contains("[int]$Matches[1]"), "要从任务名里取出整串编号再比较");
            Assert.True(text.Contains("$productDirs"), "要按任务正文里出现过的 artifacts\\<目录>\\ 清同名前缀");
            Assert.True(text.Contains("$taskText"), "产物目录要从任务文件正文里扫");
        });

        Run("批跑器：相对产物目录固化成绝对路径，进程工作目录也对齐仓库根", () =>
        {
            // 用户从 C:\Users\demo 敲 `cd repo` 时，PowerShell 只改了当前位置，进程工作目录还在
            // C:\Users\demo：Start-Process 的重定向把 ping 输出写进仓库，而 Test-Serve 用
            // [IO.File]::ReadAllText 读相对路径却去 C:\Users\demo\artifacts 找 —— 守护进程明明
            // 起来了也判「没起来」，判分读 stderr 时直接抛 DirectoryNotFoundException。
            // 修法是把进程工作目录设成仓库根，并把 -Dir/-Out 固化成绝对路径。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("[Environment]::CurrentDirectory = $root"),
                "bench.ps1 要把进程工作目录设成仓库根，否则 [IO.File] 的相对路径会指到别处");
            Assert.True(text.Contains("[IO.Path]::IsPathRooted($Out)"), "-Out 要固化成绝对路径");
            Assert.True(text.Contains("[IO.Path]::IsPathRooted($Dir)"), "-Dir 要固化成绝对路径");
        });
        Run("批跑器：没有 HTA_APPS 时指向本次构建的包目录，别跑旧适配器", () =>
        {
            // hta 默认从 %HTA_HOME%\apps\<id> 加载适配器包，那份可能是几天前装下的旧副本：
            // 改了 ExcelAdapter 再跑基准，实际跑的还是旧 dll（2026-12-14 实测
            // .tools\hta\apps\excel 停在 14:41，read 的错误码映射怎么改都不生效）。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("if (-not $env:HTA_APPS)"), "用户自己设了 HTA_APPS 要尊重，没设才兜底");
            Assert.True(text.Contains(@"'src\Hta.Cli\bin\Debug\net10.0-windows\apps'"),
                "兜底要指向本次构建的包目录，否则改完适配器跑的还是旧副本");
        });

        Run("批跑器：强杀 Office 留下的恢复记录只清基准自己的", () =>
        {
            // 强杀 Excel/Word 会在 HKCU 的 Resiliency\DocumentRecovery 下留记录，恢复文件在
            // %APPDATA%\Microsoft\Excel(*.xlsb) / Word(*.asd)。下次启动先弹恢复窗、还可能把
            // 上一轮的旧文件带回来（用户看到"做 30 的时候又弹出 27"）。
            // 只能清路径里带 artifacts/bench 的那些：用户自己崩掉没保存的文档必须原地不动。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "bench.ps1"));
            Assert.True(text.Contains("function Reset-OfficeRecovery"), "要有清恢复记录的函数");
            Assert.True(text.Contains("Resiliency\\DocumentRecovery"), "要覆盖 Office 的 Resiliency 注册表键");
            Assert.True(text.Contains("if ($text -notmatch 'artifacts|bench') { continue }"),
                "用户自己的恢复记录不能删，只清路径指向基准产物的");
            Assert.True(text.Contains("if ($item.Set -match '(^|\\+)(excel|word|ppt)(\\+|$)') { $null = Reset-OfficeRecovery }"),
                "每条 Office 任务开跑前都要清一遍，避免读到上一条被强杀后的恢复状态");
        });

        Run("常驻执行器：队列目录被 .gitignore 明确忽略", () =>
        {            // queue 里是 job/结果/心跳，误提交会带进别人机器上的路径；artifacts/ 虽已整体忽略，
            // 这里额外钉住 queue 这一条，防止有人把 artifacts/ 放宽成只忽略部分子目录。
            var text = File.ReadAllText(Path.Combine(RepoRoot(), ".gitignore"));
            Assert.True(text.Contains("artifacts/queue/"), ".gitignore 应显式写出 artifacts/queue/");
        });

        Run("常驻执行器：提交客户端用 UTF-8 写任务（中文路径不能变问号）", () =>
        {
            // 曾经用 -Encoding ascii 写 job：-Note/-File 里的中文全被写成 ?，
            // 执行器读到的备注和路径就是错的（第一次自测就看到了 note = "?? docs/runner.md"）。
            var script = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "submit-job.ps1"));
            Assert.True(script.Contains("UTF8Encoding($false)"), "submit-job.ps1 应显式用 UTF-8（无 BOM）写 job");
            Assert.True(!script.Contains("-Encoding ascii"), "submit-job.ps1 不能按 ASCII 写 job（中文会变 ?）");
        });

        Run("工位预检：覆盖锁屏、完整性、执行器，且排在基准之前", () =>
        {
            // 锁屏那轮 6 条失败查了很久才定位到 LockApp；预检把它变成跑之前的一句提示。
            var p = Path.Combine(RepoRoot(), "scripts", "runner-preflight.ps1");
            Assert.True(File.Exists(p), "缺少 scripts/runner-preflight.ps1");
            var text = File.ReadAllText(p);
            foreach (var needle in new[] { "LockApp", "S-1-16-8192", "runner.heartbeat", "Deep" })
                Assert.True(text.Contains(needle), $"runner-preflight.ps1 应检查 {needle}");
            // 受限会话里 Get-PSDrive 的 .Free 会回 0，曾经把「盘还有 27 GB」报成「0.0 GB 可用」。
            Assert.True(text.Contains("DriveInfo") && text.Contains("读不到余量"),
                "磁盘余量要走 DriveInfo，读不到时明说跳过，别报 0.0 GB");
            var verifyAll = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "verify-all.ps1"));
            var pre = verifyAll.IndexOf("runner-preflight.ps1", StringComparison.Ordinal);
            Assert.True(pre >= 0, "verify-all 应在跑基准前调用工位预检");
            // 别拿 '== bench' 当锚点：-SkipBench 那支的提示也带这几个字，会排到预检前面。
            var benchCall = verifyAll.IndexOf("Step 'bench'", StringComparison.Ordinal);
            Assert.True(benchCall >= 0, "verify-all 应该有 bench 这一关");
            Assert.True(pre < benchCall, "预检要排在基准前面");
            // 2026-12-14 重写：加单测、每包验签、逐关 exit code；顺序不对会让「一把过」变成假绿。
            var test = verifyAll.IndexOf("test.ps1", StringComparison.Ordinal);
            var verify = verifyAll.IndexOf("pack verify", StringComparison.Ordinal);
            var install = verifyAll.IndexOf("pack install", StringComparison.Ordinal);
            Assert.True(test >= 0 && test < verify, "verify-all 应先跑单测再验包");
            Assert.True(verify >= 0 && verify < install, "验签要在安装前面（装进去的包不能是坏的）");
            Assert.True(verifyAll.Contains("-SkipBench") && verifyAll.Contains("-AllowUnsigned"),
                "verify-all 应支持 -SkipBench / -AllowUnsigned");
            Assert.True(verifyAll.Contains("$script:steps") && verifyAll.Contains("exit 1"),
                "verify-all 应逐关记 exit code，任一关失败整体退 1");
        });
    }

    /// <summary>从测试程序所在目录往上找仓库根，再拼出子目录。</summary>
    private static string RepoDir(string name)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null)
        {
            var candidate = Path.Combine(dir.FullName, name);
            if (Directory.Exists(candidate) && Directory.Exists(Path.Combine(dir.FullName, "src")))
                return candidate;
            dir = dir.Parent;
        }

        throw new Exception($"从 {AppContext.BaseDirectory} 往上找不到仓库里的 {name} 目录");
    }

    // ---------- 小工具 ----------

    private static OpEngine NewEngine(FakeAdapter fake, Policy policy)
    {
        var registry = new AdapterRegistry();
        registry.Register("fake", () => fake);
        return new OpEngine(registry, policy);
    }

    private static OpResponse RunOps(FakeAdapter fake, RequestOptions options, params OpCall[] ops)
    {
        var registry = new AdapterRegistry();
        registry.Register("fake", () => fake);
        registry.Register("exec", () => new ScriptAdapter());

        var engine = new OpEngine(registry, new Policy());
        return engine.RunAsync(new OpRequest { Ops = ops.ToList(), Opts = options }, CancellationToken.None)
            .GetAwaiter().GetResult();
    }

    private static JsonElement Json(string raw)
    {
        using var document = JsonDocument.Parse(raw);
        return document.RootElement.Clone();
    }

    // ---------- Broker ----------

    private static void BrokerTests()
    {
        Run("token 不对时明确拒绝", () =>
        {
            var (router, _) = NewRouter(token: "right", maxConsent: null);
            var reply = router.Handle(Wire.Serialize(new WireRequest { Command = "ping", Token = "wrong" }));
            var response = JsonSerializer.Deserialize<OpResponse>(reply, Wire.Json)!;

            Assert.False(response.Ok, "应该失败");
            Assert.Contains("token", response.Error ?? "");
        });

        Run("HTTP 头里的 token 也能用", () =>
        {
            var (router, _) = NewRouter(token: "right", maxConsent: null);
            var reply = router.Handle(Wire.Serialize(new WireRequest { Command = "ping" }), headerToken: "right");
            Assert.Contains("\"pong\":true", reply);
        });

        Run("HTTP 分帧：1.1 默认保活、1.0 默认关、Connection 头能改", () =>
        {
            var keep = HttpFraming.Parse(
                "POST /rpc HTTP/1.1\r\nHost: 127.0.0.1:9325\r\nX-HTA-Token: abc\r\nContent-Length: 17\r\n\r\n");
            Assert.True(keep!.KeepAlive, "HTTP/1.1 没说 Connection 时默认保活");
            Assert.Equal("POST", keep.Method);
            Assert.Equal("/rpc", keep.Path);
            Assert.Equal("abc", keep.Token ?? "");
            Assert.Equal(17, keep.ContentLength);

            var old = HttpFraming.Parse("GET /health HTTP/1.0\r\nHost: localhost:9325\r\n\r\n");
            Assert.False(old!.KeepAlive, "HTTP/1.0 没说 Connection 时默认关");

            var closed = HttpFraming.Parse("POST /rpc HTTP/1.1\r\nConnection: close\r\nContent-Length: 2\r\n\r\n");
            Assert.False(closed!.KeepAlive, "Connection: close 要盖掉 1.1 的默认");

            var forced = HttpFraming.Parse("POST /rpc HTTP/1.0\r\nConnection: keep-alive\r\nContent-Length: 2\r\n\r\n");
            Assert.True(forced!.KeepAlive, "Connection: keep-alive 要盖掉 1.0 的默认");

            Assert.True(HttpFraming.Parse("这不是请求头") is null, "认不出的形状要返回 null，别瞎猜");
        });

        Run("HTTP 分帧：响应头写明长度与保活意图", () =>
        {
            var keep = HttpFraming.ResponseHead(200, 12, true);
            Assert.Contains("HTTP/1.1 200 OK", keep);
            Assert.Contains("Content-Length: 12", keep);
            Assert.Contains("Connection: keep-alive", keep);
            Assert.True(keep.EndsWith("\r\n\r\n"), "头与体之间要留空行");

            var close = HttpFraming.ResponseHead(403, 5, false);
            Assert.Contains("HTTP/1.1 403 Forbidden", close);
            Assert.Contains("Connection: close", close);
        });

        Run("shutdown 会置位 Stopped", () =>
        {
            var (router, _) = NewRouter(token: "t", maxConsent: null);
            router.Handle(Wire.Serialize(new WireRequest { Command = "shutdown", Token = "t" }));
            Assert.True(router.Stopped.IsSet, "Stopped 应该置位");
        });

        Run("服务端的 --allow 是客户端 consent 的上限", () =>
        {
            var (router, _) = NewRouter(token: "t", maxConsent: "read");
            var request = new WireRequest
            {
                Command = "run",
                Token = "t",
                Ops = new List<OpCall> { new() { Op = "fake.write" } },
                Opts = new RequestOptions { Consent = "write" },
            };

            var response = JsonSerializer.Deserialize<OpResponse>(
                router.Handle(Wire.Serialize(request)), Wire.Json)!;

            Assert.False(response.Ok, "应该失败");
            Assert.Contains("需要", response.Results[0].Error ?? "");
        });

        Run("apps 走 router 也能列出适配器", () =>
        {
            var (router, _) = NewRouter(token: "t", maxConsent: null);
            var reply = router.Handle(Wire.Serialize(new WireRequest { Command = "apps", Token = "t" }));
            Assert.Contains("fake", reply);
        });

        Run("client add 落盘后能按 token 认回身份，write 归一成 mutate", () =>
        {
            var home = Path.Combine(Path.GetTempPath(), "hta-clients-" + Guid.NewGuid().ToString("N"));
            var before = Environment.GetEnvironmentVariable("HTA_HOME");
            Environment.SetEnvironmentVariable("HTA_HOME", home);
            try
            {
                var added = Clients.Add("qoder", new[] { "excel" }, "write");
                Assert.Equal(64, added.Token.Length);
                Assert.Equal("mutate", added.Allow ?? "");

                var loaded = Clients.Load().Single();
                Assert.Equal("qoder", loaded.Name);
                Assert.Equal(added.Token, loaded.Token);
                Assert.Equal(1, loaded.Apps.Count);

                Assert.True(Clients.Remove("qoder"), "应该能删掉");
                Assert.Equal(0, Clients.Load().Count);
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_HOME", before);
                try { Directory.Delete(home, recursive: true); } catch { }
            }
        });


        Run("client rotate：换了新 token 旧的立刻失效，serve 每请求重读 clients.json 不用重启", () =>
        {
            var home = Path.Combine(Path.GetTempPath(), "hta-rotate-" + Guid.NewGuid().ToString("N"));
            var before = Environment.GetEnvironmentVariable("HTA_HOME");
            Environment.SetEnvironmentVariable("HTA_HOME", home);
            HtaPaths.Reset();
            try
            {
                var added = Clients.Add("qoder", new[] { "excel" }, "read");
                var (router, _) = NewRouter(token: "server", maxConsent: null, clients: Clients.Load());

                string Ping(string tok) => router.Handle(Wire.Serialize(new WireRequest { Command = "ping", Token = tok }));
                var first = JsonSerializer.Deserialize<OpResponse>(Ping(added.Token), Wire.Json)!;
                Assert.True(first.Ok, "旧 token 一开始能用");

                var rotated = Clients.Rotate("qoder");
                Assert.False(rotated.Token == added.Token, "token 应该换掉了");
                Assert.Equal("read", rotated.Allow ?? "");
                Assert.Equal(1, rotated.Apps.Count);
                Assert.Equal(rotated.Token, Clients.Load().Single().Token);

                var stale = JsonSerializer.Deserialize<OpResponse>(Ping(added.Token), Wire.Json)!;
                Assert.False(stale.Ok, "旧 token 应该立刻失效");
                Assert.Contains("未登记", stale.Error ?? "");

                var fresh = JsonSerializer.Deserialize<OpResponse>(Ping(rotated.Token), Wire.Json)!;
                Assert.True(fresh.Ok, "新 token 不用重启 serve 就能用");

                Assert.Throws<OpException>(() => Clients.Rotate("nobody"));
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_HOME", before);
                HtaPaths.Reset();
                try { Directory.Delete(home, recursive: true); } catch { }
            }
        });

        Run("token rotate：服务端那枚写进 token 文件，两次不一样", () =>
        {
            var home = Path.Combine(Path.GetTempPath(), "hta-token-" + Guid.NewGuid().ToString("N"));
            var before = Environment.GetEnvironmentVariable("HTA_HOME");
            Environment.SetEnvironmentVariable("HTA_HOME", home);
            HtaPaths.Reset();
            try
            {
                var first = Clients.RotateServerToken();
                Assert.True(first.Length >= 32, "token 不该太短");
                Assert.Equal(first, File.ReadAllText(HtaPaths.TokenFile).Trim());

                var second = Clients.RotateServerToken();
                Assert.False(second == first, "再转一次应该换掉");
                Assert.Equal(second, File.ReadAllText(HtaPaths.TokenFile).Trim());
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_HOME", before);
                HtaPaths.Reset();
                try { Directory.Delete(home, recursive: true); } catch { }
            }
        });

        Run("登记过客户端时，未登记的 token 被拒", () =>
        {
            var profile = new ClientProfile { Name = "qoder", Token = "tok-q", Apps = new() { "excel" } };
            var (router, _) = NewRouter(token: "server", maxConsent: null, clients: new() { profile });
            var response = JsonSerializer.Deserialize<OpResponse>(
                router.Handle(Wire.Serialize(new WireRequest { Command = "ping", Token = "nope" })), Wire.Json)!;

            Assert.False(response.Ok, "应该失败");
            Assert.Contains("未登记", response.Error ?? "");
        });

        Run("客户端身份的应用白名单挡住别的应用", () =>
        {
            // 用 read 级 op，避开 consent 的报错，单独验证白名单
            var profile = new ClientProfile { Name = "qoder", Token = "tok-q", Apps = new() { "word" } };
            var (router, _) = NewRouter(token: "server", maxConsent: null, clients: new() { profile });
            var request = new WireRequest
            {
                Command = "run",
                Token = "tok-q",
                Ops = new List<OpCall> { new() { Op = "fake.ping" } },
            };

            var response = JsonSerializer.Deserialize<OpResponse>(router.Handle(Wire.Serialize(request)), Wire.Json)!;
            Assert.False(response.Ok, "应该失败");
            Assert.Contains("未开放应用", response.Results[0].Error ?? "");
        });

        Run("客户端身份自己的 allow 上限，压过服务端更宽的上限", () =>
        {
            var profile = new ClientProfile { Name = "qoder", Token = "tok-q", Allow = "read" };
            var (router, _) = NewRouter(token: "server", maxConsent: "destructive", clients: new() { profile });
            var request = new WireRequest
            {
                Command = "run",
                Token = "tok-q",
                Ops = new List<OpCall> { new() { Op = "fake.write" } },
                Opts = new RequestOptions { Consent = "write" },
            };

            var response = JsonSerializer.Deserialize<OpResponse>(router.Handle(Wire.Serialize(request)), Wire.Json)!;
            Assert.False(response.Ok, "应该失败");
            Assert.Contains("需要", response.Results[0].Error ?? "");
        });

        Run("登记过客户端时，服务器自己的 token 也被拒（白名单是真白名单）", () =>
        {
            // 一个常见误判：以为"本机服务器自己的 token 总是能用"。
            // clients.json 一旦存在，身份只从表里查——表外的 token 一律不认，包括 serve 自己那个。
            var profile = new ClientProfile { Name = "qoder", Token = "tok-q" };
            var (router, _) = NewRouter(token: "server", maxConsent: null, clients: new() { profile });
            var request = new WireRequest
            {
                Command = "run",
                Token = "server",
                Ops = new List<OpCall> { new() { Op = "fake.ping" } },
            };

            var response = JsonSerializer.Deserialize<OpResponse>(router.Handle(Wire.Serialize(request)), Wire.Json)!;
            Assert.False(response.Ok, "应该失败");
            // token 级拒绝发生在进引擎之前，回包里可能没有 results（只有顶层 error）
            var why = response.Results.Count > 0 ? response.Results[0].Error ?? "" : "";
            Assert.Contains("token 未登记", why + (response.Error ?? ""));
        });

        Run("callerCheck：三档拼写、拼错要报错，require 只放签名过的调用方", () =>
        {
            Assert.Equal("off", CallerCheck.Normalize(null));
            Assert.Equal("off", CallerCheck.Normalize(""));
            Assert.Equal("off", CallerCheck.Normalize("0"));
            Assert.Equal("off", CallerCheck.Normalize("false"));
            Assert.Equal("warn", CallerCheck.Normalize("1"));
            Assert.Equal("warn", CallerCheck.Normalize("WARN"));
            Assert.Equal("require", CallerCheck.Normalize("require"));

            // 安全开关拼错不能静默降级成 off，否则"我明明写了 require"变成没写。
            var ex = Assert.Throws<OpException>(() => CallerCheck.Normalize("requrie"));
            Assert.Contains("不认识的 callerCheck 档位", ex.Message);
            Assert.Contains("off / warn / require", ex.Message);

            var unsigned = new CallerIdentity { Pid = 4242, ImagePath = @"C:\tmp\script.ps1", Signed = false, Error = "无签名" };
            var signed = new CallerIdentity { Pid = 7, ImagePath = @"C:\Windows\System32\notepad.exe", Signed = true, Subject = "CN=Microsoft Windows" };

            Assert.Equal<string?>(null, CallerCheck.Reject("off", unsigned));
            Assert.Equal<string?>(null, CallerCheck.Reject("warn", unsigned));
            Assert.Equal<string?>(null, CallerCheck.Reject("require", signed));

            var reject = CallerCheck.Reject("require", unsigned);
            Assert.Contains("Authenticode", reject ?? "");
            Assert.Contains("pid=4242", reject ?? "");
            Assert.Contains("callerCheck 改成 warn", reject ?? "");
        });

        Run("调用方身份：无签名文件验不过，当前进程拿得到映像路径", () =>
        {
            var dir = Path.Combine(Path.GetTempPath(), "hta-caller-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            try
            {
                var plain = Path.Combine(dir, "plain.txt");
                File.WriteAllText(plain, "不是可执行文件，更没有签名");

                var unsigned = CallerIdentity.Verify(plain);
                Assert.Equal(plain, unsigned.ImagePath ?? "");
                Assert.False(unsigned.Signed, "纯文本不该验过签名");
                // 纯文本连"签名形式"都不算：信任提供者不认识 .txt，回 TRUST_E_SUBJECT_FORM_UNKNOWN。
                // 结论要能指明原因，而不是笼统的失败。
                Assert.Contains("TRUST_E_", unsigned.Error ?? "");

                // 正向对照：explorer.exe 带嵌入的微软 Authenticode 签名，
                // 这样"验签真的认得出签名"和"没签名的确实过不了"两头都有着落。
                // （别用 notepad.exe/powershell.exe：它们是系统 catalog 签名，文件本身没有签名，
                //   WinVerifyTrust 判 NOSIGNATURE 是对的。）
                var signedPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "explorer.exe");
                if (!File.Exists(signedPath))
                    signedPath = @"C:\Program Files\dotnet\dotnet.exe";
                if (File.Exists(signedPath))
                {
                    var signed = CallerIdentity.Verify(signedPath);
                    Assert.True(signed.Signed, "explorer.exe 应该验得过签名：" + (signed.Error ?? ""));
                    Assert.False(string.IsNullOrWhiteSpace(signed.Subject), "签名证书该有 Subject");
                }

                // 当前进程：dotnet 宿主一定有映像路径；签名与否取决于宿主是哪个 dotnet，
                // 这里只断言"身份拿得到、描述里带 pid"，不去假设它签没签。
                var me = CallerIdentity.ForProcess(Environment.ProcessId);
                Assert.Equal(Environment.ProcessId, me.Pid);
                Assert.Contains("pid=" + Environment.ProcessId, me.Describe());
                Assert.False(string.IsNullOrWhiteSpace(me.ImagePath), "当前进程的映像路径不该为空");
                Assert.True(File.Exists(me.ImagePath), "映像路径要能落到一个真实文件：" + me.ImagePath);

                var gone = CallerIdentity.ForProcess(0x7FFFFFF0);
                Assert.Equal<string?>(null, gone.ImagePath);
                Assert.Contains("拿不到进程映像路径", gone.Error ?? "");
            }
            finally
            {
                try { Directory.Delete(dir, true); } catch { }
            }
        });
    }

    private static (WireRouter Router, StaDispatcher Com) NewRouter(
        string token, string? maxConsent, List<ClientProfile>? clients = null)
    {
        var registry = new AdapterRegistry();
        registry.Register("fake", () => new BrokerFakeAdapter());

        var com = new StaDispatcher();
        var engine = new OpEngine(registry, Policy.Load());
        var router = new WireRouter(token, registry, engine, com,
            () => new { apps = registry.Names },
            _ => new { usage = "help" },
            maxConsent,
            log: null,
            clients);

        return (router, com);
    }

    private sealed class BrokerFakeAdapter : IAppAdapter
    {
        public string Name => "fake";
        public string Layer => "L0";

        public CapabilityPack Pack { get; } = CapabilityPack.Parse("""
            {"app":"fake","transport":"cli","ops":{
              "ping":{"tier":"read","layer":"L0"},
              "write":{"tier":"mutate","layer":"L0"}}}
            """);

        public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct) =>
            Task.FromResult(OpOutcome.Of(new { op }));

        public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
            Task.FromResult<object?>(null);

        public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
            Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>());

        public ValueTask DisposeAsync() => ValueTask.CompletedTask;
    }
    // ---------- COM 连接层错误 ----------

    private static void ComErrorsTests()
    {
        Run("对端进程没了算连接断（重连可恢复）", () =>
        {
            foreach (var hr in new[] { 0x800706BA, 0x800706BE, 0x800706BF, 0x80010108, 0x800401E3, 0x8001010E })
                Assert.True(ComErrors.IsStale(unchecked((int)hr)), $"0x{hr:X8} 应判为连接断");
        });

        Run("业务错误不算连接断（重试没有意义）", () =>
        {
            foreach (var hr in new[] { 0x800A03EC, 0x80020009, 0x800A01A8 })
                Assert.False(ComErrors.IsStale(unchecked((int)hr)), $"0x{hr:X8} 不该判为连接断");
        });

        Run("异常被套了几层也能认出真实 HRESULT", () =>
        {
            var com = new System.Runtime.InteropServices.COMException("dead", unchecked((int)0x800706BA));
            var wrapped = new OpException("外层", new System.Reflection.TargetInvocationException(com));
            Assert.True(ComErrors.IsStale(ComErrors.Unwrap(wrapped)), "剥壳后应认出 RPC_S_SERVER_UNAVAILABLE");
        });

        Run("非 COM 异常不会被误判", () =>
        {
            Assert.False(ComErrors.IsStale(new InvalidOperationException("nope")), "普通异常不是连接断");
            Assert.False(ComErrors.IsStale(new OpException("nope")), "OpException 本身不是连接断");
        });

        Run("RCW 分离（对象已和宿主编解码器脱钩）也算连接断", () =>
        {
            // 宿主进程死后，再摸本地 RCW 抛的是这个异常——它不是 COMException，
            // 只看 COMException 就会漏判，守护进程从此卡死在坏对象上。
            Assert.True(ComErrors.IsStale(new System.Runtime.InteropServices.InvalidComObjectException(
                "COM object that has been separated from its underlying RCW cannot be used.")),
                "InvalidComObjectException 应判为连接断");
            Assert.True(ComErrors.IsStale(unchecked((int)0x800401FD)), "CO_E_OBJNOTCONNECTED 应判为连接断");

            var wrapped = new System.Reflection.TargetInvocationException(
                new System.Runtime.InteropServices.InvalidComObjectException("separated"));
            Assert.True(ComErrors.IsStale(ComErrors.Unwrap(wrapped)), "剥壳后也要认出来");
        });

        Run("对端忙可以重试（和连接断分开）", () =>
        {
            // 批量跑的时候 excel.open 偶尔报 0x80010001「被呼叫方拒绝接收呼叫」：
            // 上一个实例还在收尾，这次调用根本没执行，等一下再调就好。
            foreach (var hr in new[] { 0x80010001, 0x8001010A, 0x8001010B })
                Assert.True(ComErrors.IsBusy(unchecked((int)hr)), $"0x{hr:X8} 应判为对端忙、可重试");

            foreach (var hr in new[] { 0x800706BA, 0x800A03EC, 0x80020009 })
                Assert.False(ComErrors.IsBusy(unchecked((int)hr)), $"0x{hr:X8} 不该判为对端忙");

            Assert.False(ComErrors.IsStale(unchecked((int)0x80010001)), "忙不能当连接断处理（重连治不了忙）");
            Assert.False(ComErrors.IsBusy(unchecked((int)0x800706BA)), "连接断不能当忙重试（要换实例）");

            var com = new System.Runtime.InteropServices.COMException("busy", unchecked((int)0x80010001));
            Assert.True(ComErrors.IsBusy(new System.Reflection.TargetInvocationException(com)), "套一层也要认出来");
        });

        Run("COM 调用被拒时自动重试（底层 Invoke 里做）", () =>
        {
            var com = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Core", "Com.cs"));
            Assert.True(com.Contains("ComErrors.IsBusy"), "Com.Invoke 要用 ComErrors.IsBusy 判定对端忙");
            Assert.True(com.Contains("RetryAttempts"), "要有重试次数上限");
            Assert.True(com.Contains("Thread.Sleep(attempt * 100)"), "重试之间要退避等待");
        });

        Run("PPT 能力包能解析，8 个 op 对得上", () =>
        {
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Ppt", "pack.json")));
            Assert.Equal("ppt", pack.App);
            Assert.Equal(8, pack.Ops.Count);
            foreach (var (name, _) in pack.Ops)
            {
                Assert.True(!name.Contains('.'), $"能力包的 key 用短名（{name}），全名由 app 前缀拼出来");
            }

            Assert.Equal("com", pack.Transport);
        });

        Run("PPT fill 在空白版式上新建文本框时 applied 也是 true，并说明 via", () =>
        {
            var root = RepoRoot();
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(root, "src", "Hta.Ppt", "pack.json")));
            var fill = pack.Ops["fill"];
            Assert.Contains("via=textbox", fill.Desc);

            var code = File.ReadAllText(Path.Combine(root, "src", "Hta.Ppt", "PptAdapter.cs"));
            Assert.Contains("private static bool SetTextOfPlaceholder(object slide, int which, string text, out string via)", code);
            Assert.Contains("via = \"textbox\";", code);
            Assert.Contains("applied, via", code);
        });

        Run("PPT 示例里的每个 op 和能力包对得上", () =>
        {
            var root = RepoRoot();
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(root, "src", "Hta.Ppt", "pack.json")));
            var exampleJson = File.ReadAllText(Path.Combine(root, "examples", "ppt-basic.json"));
            using var doc = JsonDocument.Parse(exampleJson, new JsonDocumentOptions
            {
                CommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true,
            });
            var exampleOps = doc.RootElement.Deserialize<List<OpCall>>(Wire.Json) ?? new List<OpCall>();
            Assert.True(exampleOps.Count > 0, "示例不该是空的");
            var known = pack.Ops.Keys.Select(k => $"{pack.App}.{k}").ToHashSet(StringComparer.Ordinal);
            foreach (var step in exampleOps)
            {
                Assert.True(known.Contains(step.Op), $"示例里的 {step.Op} 不在能力包里");
            }
        });

        Run("UIA 能力包能解析，13 个 op、transport=uia", () =>
        {
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Uia", "pack.json")));
            Assert.Equal("uia", pack.App);
            Assert.Equal(13, pack.Ops.Count);
            Assert.Equal("uia", pack.Transport);
            Assert.Equal("L1", pack.Ops["tree"].Layer);
            Assert.Equal("mutate", pack.Ops["click"].Tier);
            Assert.Equal("read", pack.Ops["window"].Tier);
        });

        Run("UIA 的 13 个 op 名字和层级都对", () =>
        {
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Uia", "pack.json")));
            Assert.Equal("chat,click,copy,find,keys,launch,menu,paste,read,tree,type,wait,window", string.Join(",", pack.Ops.Keys.OrderBy(k => k)));
            Assert.Equal("L1", pack.Ops["click"].Layer);
            Assert.Equal("L1", pack.Ops["read"].Layer);
            Assert.Equal("read", pack.Ops["find"].Tier);
            Assert.Equal("mutate", pack.Ops["keys"].Tier);
            Assert.Equal("mutate", pack.Ops["menu"].Tier);
            Assert.Equal("read", pack.Ops["wait"].Tier);
        });

        Run("UIA 启动程序：开着就复用，收尾只关自己拉起的", () =>
        {
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Uia", "pack.json")));
            var launch = pack.Ops["launch"];
            Assert.Equal("mutate", launch.Tier);
            Assert.True(launch.Desc!.Contains("已经开着就复用"), "说明要写清复用语义");
            Assert.True(launch.Desc!.Contains("收尾也不关"), "说明要写清用户的实例不关");
            Assert.True(launch.Desc!.Contains("只关这些自己拉起来的窗口"), "说明要写清只关自己拉起的");
            Assert.True(launch.Params!.ContainsKey("exe"), "launch 要用 exe 指定程序");
            Assert.True(launch.Params!.ContainsKey("wait"), "launch 要能等窗口出现");
            Assert.True(launch.Example!.Contains("uia.launch"), "示例要能直接照抄");

            var code = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Uia", "UiaAdapter.cs"));
            Assert.True(code.Contains("private readonly List<int> _launched"), "适配器要记住自己拉起了哪些进程");
            Assert.True(code.Contains("CloseLaunched()"), "收尾要关自己拉起的");
            Assert.True(code.Contains("WmClose"), "先请它正常退出，而不是直接杀");
            Assert.True(code.Contains("TryDismissSaveDialog"), "弹「是否保存」时要选不保存");
            Assert.True(code.Contains("ClaimedByUs"), "分不清是谁开的窗口就别关");
        });

        Run("UIA 的前台开关：键盘类 op 都有 foreground，window 是只读查询", () =>
        {
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Uia", "pack.json")));
            foreach (var op in new[] { "type", "keys", "menu", "copy", "paste", "chat" })
                Assert.True(pack.Ops[op].Params!.ContainsKey("foreground"), op + " 应该有 foreground 参数");
            Assert.False(pack.Ops["click"].Params!.ContainsKey("foreground"), "click 不抢前台，不该有这个参数");
            Assert.Equal("read", pack.Ops["window"].Tier);
            Assert.True(pack.Ops["window"].Params!.ContainsKey("process"), "window 应该能按进程选窗口");
        });

        Run("按键序列解析：修饰键 + 主键、逗号分多组", () =>
        {
            var one = KeySeq.Parse("ctrl+shift+s");
            Assert.Equal(1, one.Count);
            Assert.Equal(0x11, one[0].Modifiers[0]);
            Assert.Equal(0x10, one[0].Modifiers[1]);
            Assert.Equal(0x53, one[0].Key);

            var two = KeySeq.Parse("ctrl+a, del");
            Assert.Equal(2, two.Count);
            Assert.Equal(0x41, two[0].Key);
            Assert.Equal(0x2E, two[1].Key);
            Assert.Equal(0, two[1].Modifiers.Count);
            Assert.Equal(0x7B, KeySeq.Parse("F12")[0].Key);
            Assert.Equal(0x0D, KeySeq.Parse("enter")[0].Key);
        });

        Run("按键序列解析：写错时报清楚", () =>
        {
            foreach (var bad in new[] { "", "ctrl+", "hyper+x", "ctrl+s+alt" })
            {
                var ex = Assert.Throws<OpException>(() => KeySeq.Parse(bad));
                Assert.Contains("uia.keys", ex.Message);
            }
        });

        Run("危险键守卫：esc / alt+f4 / win 被拦，普通组合放行", () =>
        {
            foreach (var combo in new[] { "esc", "alt+f4", "win+r", "win+e" })
            {
                Assert.True(KeyGuard.Dangerous(KeySeq.Parse(combo)).Count > 0, combo + " 应该被拦");
            }

            foreach (var combo in new[] { "ctrl+s", "ctrl+end", "enter", "shift+tab" })
            {
                Assert.Equal(0, KeyGuard.Dangerous(KeySeq.Parse(combo)).Count);
            }

            var reason = KeyGuard.Reason(KeySeq.Parse("esc")[0]);
            Assert.Contains("托盘", reason ?? "");
        });

        Run("盲打守卫：微信类整窗自绘进程必须带 focus_keys", () =>
        {
            Assert.True(KeyGuard.NeedsFocusKeys("Weixin"), "Weixin 应该要求 focus_keys");
            Assert.True(KeyGuard.NeedsFocusKeys("wechat"), "wechat 应该要求 focus_keys（大小写不敏感）");
            Assert.False(KeyGuard.NeedsFocusKeys("notepad"), "普通应用不需要");
            Assert.False(KeyGuard.NeedsFocusKeys(null), "未知进程不需要");
        });
        Run("菜单路径解析：数组和字符串两种写法", () =>
        {
            Assert.Equal("文件|另存为", string.Join("|", MenuPath.Parse(JsonArgs("{\"path\":[\"文件\",\"另存为\"]}"))));
            Assert.Equal("文件|另存为", string.Join("|", MenuPath.Parse(JsonArgs("{\"path\":\" 文件 > 另存为 \"}"))));
            Assert.Equal("a|b", string.Join("|", MenuPath.Parse(JsonArgs("{\"menu\":\"a>b>\"}"))));
        });

        Run("菜单路径为空时直接报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => MenuPath.Parse(Args.Empty));
            Assert.Contains("uia.menu", ex.Message);
        });

        Run("稳定 ref：同输入同输出、同名兄弟靠序号区分、名字变了 ref 跟着变", () =>
        {
            var chain = new[] { "Window\u0001\u0001\u0001Notepad" };
            var key = Refs.NodeKey("Button", "btn1", "保存", "Button");
            var a = Refs.Combine(chain, key, 0);
            var b = Refs.Combine(chain, key, 0);
            var c = Refs.Combine(chain, key, 1);
            var d = Refs.Combine(chain, Refs.NodeKey("Button", "btn1", "另存为", "Button"), 0);
            Assert.Equal(a, b);
            Assert.True(a != c, "同名兄弟序号不同，ref 必须不同");
            Assert.True(a != d, "名字变了 ref 要跟着变");
            Assert.Equal(12, a.Length);
        });

        Run("等待条件：exists/gone/enabled/disabled/text/value 解析与匹配", () =>
        {
            Assert.Equal(WaitSpec.Kind.Exists, WaitSpec.ParseKind(null));
            Assert.Equal(WaitSpec.Kind.Exists, WaitSpec.ParseKind("EXISTS"));
            Assert.Equal(WaitSpec.Kind.Gone, WaitSpec.ParseKind("gone"));
            Assert.Equal(WaitSpec.Kind.Enabled, WaitSpec.ParseKind("enabled"));
            Assert.Equal(WaitSpec.Kind.Disabled, WaitSpec.ParseKind("disabled"));
            Assert.Equal(WaitSpec.Kind.Text, WaitSpec.ParseKind("text"));
            Assert.Equal(WaitSpec.Kind.Value, WaitSpec.ParseKind("value"));

            Assert.True(WaitSpec.Matches("你好，世界", "世界", false), "默认应当是包含匹配");
            Assert.True(WaitSpec.Matches("Hello World", "hello", false), "包含匹配忽略大小写");
            Assert.False(WaitSpec.Matches("Hello World", "world", true), "exact=true 时应当全等");
            Assert.False(WaitSpec.Matches(null, "x", false), "null 当空串处理");

            Assert.Throws<OpException>(() => WaitSpec.ParseKind("finished"));
        });

        Run("等待条件：count_suffix 归一化（标题带未读数）", () =>
        {
            Assert.Equal("母婴群", WaitSpec.Normalize("母婴群(5)", "count_suffix"));
            Assert.Equal("母婴群", WaitSpec.Normalize("母婴群（12）", "count_suffix"));
            Assert.Equal("母婴群", WaitSpec.Normalize("母婴群 (99)", "count_suffix"));
            Assert.Equal("母婴群(5)", WaitSpec.Normalize("母婴群(5)", null));
            Assert.Equal("x(y)z", WaitSpec.Normalize("x(y)z", "count_suffix")); // 括号不在末尾就不动

            Assert.True(WaitSpec.Matches(WaitSpec.Normalize("母婴群(5)", "count_suffix"), "母婴群", true),
                "归一化后 exact 也能命中");
            Assert.Throws<OpException>(() => WaitSpec.Normalize("x", "lower"));
        });

        Run("动作后校验：verify=closed/visible/text 解析与判定", () =>
        {
            Assert.Equal(VerifySpec.Kind.None, VerifySpec.ParseKind(null));
            Assert.Equal(VerifySpec.Kind.None, VerifySpec.ParseKind(" none "));
            Assert.Equal(VerifySpec.Kind.Closed, VerifySpec.ParseKind("closed"));
            Assert.Equal(VerifySpec.Kind.Closed, VerifySpec.ParseKind("GONE"));
            Assert.Equal(VerifySpec.Kind.Visible, VerifySpec.ParseKind("visible"));
            Assert.Equal(VerifySpec.Kind.Text, VerifySpec.ParseKind("text"));

            Assert.True(VerifySpec.Satisfied(VerifySpec.Kind.Closed, false, false, null, null), "窗口没了就是关掉了");
            Assert.False(VerifySpec.Satisfied(VerifySpec.Kind.Closed, true, true, null, null), "窗口还在就不算关闭");
            Assert.True(VerifySpec.Satisfied(VerifySpec.Kind.Visible, true, true, null, null), "有窗口且可见");
            Assert.False(VerifySpec.Satisfied(VerifySpec.Kind.Visible, true, false, null, null), "窗口在但不可见不算通过");
            Assert.False(VerifySpec.Satisfied(VerifySpec.Kind.Visible, false, false, null, null), "没有窗口不算可见");
            Assert.True(VerifySpec.Satisfied(VerifySpec.Kind.Text, true, true, "已保存 3 项", "已保存"), "包含匹配");
            Assert.True(VerifySpec.Satisfied(VerifySpec.Kind.Text, true, false, "DONE", "done"), "文本匹配忽略大小写");
            Assert.False(VerifySpec.Satisfied(VerifySpec.Kind.Text, false, true, "DONE", "done"), "窗口没了就没文本可读");
            Assert.False(VerifySpec.Satisfied(VerifySpec.Kind.Text, true, true, "DONE", ""), "空期望值不算通过");

            Assert.Equal("已保存 3 项", VerifySpec.Required(null, "已保存 3 项"));
            Assert.Equal("x", VerifySpec.Required("x", "y")); // verify_text 优先
            Assert.Throws<OpException>(() => VerifySpec.ParseKind("finished"));
        });
        Run("UIA 示例里的每个 op 和能力包对得上", () =>
        {
            var root = RepoRoot();
            var pack = CapabilityPack.Parse(File.ReadAllText(Path.Combine(root, "src", "Hta.Uia", "pack.json")));
            using var doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(root, "examples", "uia-basic.json")), new JsonDocumentOptions
            {
                CommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true,
            });
            var exampleOps = doc.RootElement.Deserialize<List<OpCall>>(Wire.Json) ?? new List<OpCall>();
            Assert.True(exampleOps.Count > 0, "示例不该是空的");
            var known = pack.Ops.Keys.Select(k => $"{pack.App}.{k}").ToHashSet(StringComparer.Ordinal);
            foreach (var step in exampleOps)
            {
                Assert.True(known.Contains(step.Op), $"示例里的 {step.Op} 不在能力包里");
            }
        });
        Run("完整性级别可读，且 Low 时给出沙箱提示", () =>
        {
            var name = Integrity.Current();
            Assert.True(name.Length > 0, "完整性级别不该是空");

            if (Integrity.IsLow())
            {
                Assert.True(name.StartsWith("Low"), $"Low 进程读到的级别应当是 Low，实际 {name}");
                Assert.True(Integrity.Hint().Contains("沙箱"), "Low 时应当提示是沙箱环境");
            }
            else
            {
                Assert.Equal(string.Empty, Integrity.Hint());
            }
        });
    }

    /// <summary>从测试程序集往上找仓库根（含 src/Hta.Core）。</summary>
    private static string RepoRoot()
    {
        for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir is not null; dir = dir.Parent)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, "src", "Hta.Core")))
            {
                return dir.FullName;
            }
        }

        throw new OpException("找不到仓库根");
    }

    /// <summary>单测里临时造 args（JsonDocument 不释放，测试进程很快就退）。</summary>
    private static Args JsonArgs(string json) => Args.From(JsonDocument.Parse(json).RootElement);

    // ---------- 剪贴板规格层 ----------

    private static void ClipboardSpecTests()
    {
        Run("剪贴板格式参数：默认 text、别名、非法值报错", () =>
        {
            Assert.Equal("text", ClipboardSpec.Kind(null));
            Assert.Equal("text", ClipboardSpec.Kind("Unicode"));
            Assert.Equal("formats", ClipboardSpec.Kind("list"));
            Assert.Equal("image", ClipboardSpec.Kind("DIB"));

            var ex = Assert.Throws<OpException>(() => ClipboardSpec.Kind("html"));
            Assert.True(ex.Message.Contains("text / formats / image"), $"错误信息要列出合法值，实际：{ex.Message}");
        });

        Run("剪贴板标准格式名", () =>
        {
            Assert.Equal("unicode-text", ClipboardSpec.FormatName(13));
            Assert.Equal("dib", ClipboardSpec.FormatName(8));
            Assert.Equal("files", ClipboardSpec.FormatName(15));
            Assert.Equal(null, ClipboardSpec.FormatName(0xC000));   // 注册格式由系统给名字
            Assert.Equal(null, ClipboardSpec.FormatName(999));
        });

        Run("DIB 头解析：宽高与位深，负高表示自上而下", () =>
        {
            var header = new byte[40];
            BitConverter.GetBytes(40).CopyTo(header, 0);
            BitConverter.GetBytes(100).CopyTo(header, 4);
            BitConverter.GetBytes(-50).CopyTo(header, 8);
            BitConverter.GetBytes((ushort)32).CopyTo(header, 14);

            var dims = ClipboardSpec.DibSize(header);
            Assert.Equal(100, dims!.Value.Width);
            Assert.Equal(50, dims.Value.Height);
            Assert.Equal(32, dims.Value.BitsPerPixel);

            Assert.Equal(null, ClipboardSpec.DibSize(new byte[8]));           // 头不完整
            BitConverter.GetBytes(0).CopyTo(header, 4);
            Assert.Equal(null, ClipboardSpec.DibSize(header));                // 宽为 0
        });

        Run("剪贴板文本预览：换行折叠并截断", () =>
        {
            Assert.Equal("a⏎b", ClipboardSpec.Preview("a\r\nb"));
            Assert.Equal("", ClipboardSpec.Preview(""));

            var longText = new string('x', 200);
            var preview = ClipboardSpec.Preview(longText, 10);
            Assert.Equal(11, preview.Length);     // 10 个字符 + 省略号
            Assert.True(preview.EndsWith("…"), "截断后应以省略号结尾");
        });
    }

    // ---------- Excel 规格层 ----------

    private static void ExcelSpecTests()
    {
        Run("颜色 #RRGGBB 转 BGR", () =>
        {
            Assert.Equal(0xFF0000, ExcelSpec.Color("#0000FF"));   // 蓝色在 BGR 里是 0xFF0000
            Assert.Equal(0x00FF00, ExcelSpec.Color("#00FF00"));
            Assert.Equal(0x0000FF, ExcelSpec.Color("FF0000"));
        });

        Run("颜色三位缩写与 0x 前缀", () =>
        {
            Assert.Equal(0x0000FF, ExcelSpec.Color("#f00"));
            Assert.Equal(0x0000FF, ExcelSpec.Color("0xFF0000"));
        });

        Run("颜色非法值报错", () =>
        {
            Assert.Throws<OpException>(() => ExcelSpec.Color("#12345"));
            Assert.Throws<OpException>(() => ExcelSpec.Color("red-ish"));
        });

        Run("颜色空值返回 null", () => Assert.Equal(null, ExcelSpec.Color(null)));

        Run("图例位置映射：none 隐藏、非法值报错", () =>
        {
            Assert.Equal(-4152, ExcelSpec.LegendPosition("right"));
            Assert.Equal(-4107, ExcelSpec.LegendPosition("bottom"));
            Assert.Equal(null, ExcelSpec.LegendPosition("none"));
            Assert.Equal(null, ExcelSpec.LegendPosition(null));
            Assert.Throws<OpException>(() => ExcelSpec.LegendPosition("middle"));
        });

        Run("打印方向与纸张映射", () =>
        {
            Assert.Equal(1, ExcelSpec.PrintOrientation("portrait"));
            Assert.Equal(2, ExcelSpec.PrintOrientation("landscape"));
            Assert.Equal(null, ExcelSpec.PrintOrientation(null));
            Assert.Throws<OpException>(() => ExcelSpec.PrintOrientation("diagonal"));

            Assert.Equal(9, ExcelSpec.PaperSize("A4"));
            Assert.Equal(8, ExcelSpec.PaperSize("a3"));
            Assert.Equal(1, ExcelSpec.PaperSize("letter"));
            Assert.Equal(9, ExcelSpec.PaperSize("A-4"));
            Assert.Equal(null, ExcelSpec.PaperSize(null));
            Assert.Throws<OpException>(() => ExcelSpec.PaperSize("A0"));
        });

        Run("列解析：区间、列表、倒序", () =>
        {
            Assert.Equal("1,2,3", string.Join(",", ExcelSpec.Columns("A:C")));
            Assert.Equal("1,3,5", string.Join(",", ExcelSpec.Columns("A,C,E")));
            Assert.Equal("5,4,3", string.Join(",", ExcelSpec.Columns("E:C")));
            Assert.Equal(28, ExcelSpec.ColumnNumber("AB"));
        });

        Run("列解析非法值报错", () =>
        {
            Assert.Throws<OpException>(() => ExcelSpec.Columns(""));
            Assert.Throws<OpException>(() => ExcelSpec.Columns("1:3"));
            Assert.Throws<OpException>(() => ExcelSpec.Columns("ABCD"));
        });

        Run("列号与列名互为反函数", () =>
        {
            Assert.Equal("A", ExcelSpec.ColumnName(1));
            Assert.Equal("Z", ExcelSpec.ColumnName(26));
            Assert.Equal("AB", ExcelSpec.ColumnName(28));
            Assert.Equal(28, ExcelSpec.ColumnNumber(ExcelSpec.ColumnName(28)));
            Assert.Throws<OpException>(() => ExcelSpec.ColumnName(0));
            Assert.Throws<OpException>(() => ExcelSpec.ColumnName(16385));
        });

        Run("列宽表解析", () =>
        {
            using var doc = JsonDocument.Parse("{\"A\":22,\"C\":14}");
            var map = ExcelSpec.WidthMap(doc.RootElement);
            Assert.Equal("1=22,3=14", string.Join(",", map.Select(kv => $"{kv.Key}={kv.Value}")));
            Assert.Throws<OpException>(() => ExcelSpec.WidthMap(JsonDocument.Parse("[]").RootElement));
            Assert.Throws<OpException>(() => ExcelSpec.WidthMap(JsonDocument.Parse("{\"A\":0}").RootElement));
            Assert.Throws<OpException>(() => ExcelSpec.WidthMap(JsonDocument.Parse("{\"A\":\"22\"}").RootElement));
            Assert.Throws<OpException>(() => ExcelSpec.WidthMap(JsonDocument.Parse("{\"1\":22}").RootElement));
        });

        Run("图表类型映射", () =>
        {
            Assert.Equal(51, ExcelSpec.ChartType("column"));
            Assert.Equal(5, ExcelSpec.ChartType("Pie"));
            Assert.Equal(-4120, ExcelSpec.ChartType("doughnut"));
            Assert.Equal(51, ExcelSpec.ChartType(null));
            Assert.Throws<OpException>(() => ExcelSpec.ChartType("sankey"));
        });

        Run("条件格式运算符映射", () =>
        {
            Assert.Equal(5, ExcelSpec.CondOperator("greater", false));
            Assert.Equal(3, ExcelSpec.CondOperator("=", false));
            Assert.Equal(1, ExcelSpec.CondOperator("between", true));
            Assert.Throws<OpException>(() => ExcelSpec.CondOperator("approx", false));
        });

        Run("条件格式运算符：符号与 between 别名", () =>
        {
            Assert.Equal(7, ExcelSpec.CondOperator(">=", false));
            Assert.Equal(4, ExcelSpec.CondOperator("!=", false));
            Assert.Equal(2, ExcelSpec.CondOperator("not between", false));
            Assert.Equal(1, ExcelSpec.CondOperator("formula", true));

            var ex = Assert.Throws<OpException>(() => ExcelSpec.CondOperator("bogus", false));
            Assert.Contains("条件格式规则未知", ex.Message);
        });

        Run("对齐方式映射", () =>
        {
            var (h, v) = ExcelSpec.Align("center,middle");
            Assert.Equal(-4108, h);
            Assert.Equal(-4108, v);
            var (h2, v2) = ExcelSpec.Align(null);
            Assert.Equal(null, h2);
            Assert.Equal(null, v2);
            Assert.Throws<OpException>(() => ExcelSpec.Align("diagonal"));
        });

        Run("透视表聚合方式映射", () =>
        {
            Assert.Equal(-4112, ExcelSpec.PivotAgg("count"));
            Assert.Equal(-4157, ExcelSpec.PivotAgg("SUM"));
            Assert.Equal(-4106, ExcelSpec.PivotAgg("average"));
            Assert.Equal(-4112, ExcelSpec.PivotAgg(null));
            Assert.Throws<OpException>(() => ExcelSpec.PivotAgg("median"));
        });

        Run("自动筛选逻辑映射", () =>
        {
            Assert.Equal(1, ExcelSpec.FilterOperator("and"));
            Assert.Equal(2, ExcelSpec.FilterOperator("OR"));
            Assert.Equal(1, ExcelSpec.FilterOperator(null));
            Assert.Throws<OpException>(() => ExcelSpec.FilterOperator("xor"));
        });

        Run("通用出口：路径、call、set 的解析与渲染", () =>
        {
            var spec = ComSpec.Parse(JsonArgs("{\"steps\":[{\"get\":\"ActiveSheet\"},{\"get\":\"Range\",\"args\":[\"A1:C2\"]},{\"get\":\"Value2\"}]}"));
            Assert.Equal(3, spec.Steps.Count);
            Assert.Equal("ActiveSheet", spec.Steps[0].Get);
            Assert.Equal("A1:C2", (string?)spec.Steps[1].Args[0]);
            Assert.Equal("Application.ActiveSheet.Range(\"A1:C2\").Value2", spec.Describe());

            var set = ComSpec.Parse(JsonArgs("{\"steps\":\"ActiveSheet\",\"set\":{\"name\":\"Name\",\"value\":\"台账\"}}"));
            Assert.Equal("Name", set.Set!.Name);
            Assert.Equal("台账", (string?)set.Set.Value);
            Assert.Equal("Application.ActiveSheet.Name = \"台账\"", set.Describe());

            var call = ComSpec.Parse(JsonArgs("{\"steps\":[{\"get\":\"ActiveSheet\"},{\"get\":\"Shapes\"}],\"call\":{\"name\":\"Item\",\"args\":[1]}}"));
            Assert.Equal(1, (int)call.Call!.Args[0]!);
            Assert.Equal("Application.ActiveSheet.Shapes.Item(1)", call.Describe());
        });

        Run("通用出口：会执行代码或退出 Excel 的成员被拒", () =>
        {
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"steps\":\"Run\"}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"steps\":[{\"get\":\"ActiveSheet\"}],\"call\":{\"name\":\"Quit\"}}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"steps\":\"Application.Quit\"}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"set\":{\"name\":\"SendKeys\",\"value\":\"x\"}}")));
        });

        Run("通用出口：参数形状错误直接报错", () =>
        {
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"steps\":\"A\",\"call\":{\"name\":\"B\"},\"set\":{\"name\":\"C\",\"value\":1}}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"set\":{\"name\":\"C\"}}")));
            Assert.Throws<OpException>(() => ComSpec.Parse(JsonArgs("{\"steps\":[{\"get\":\"A\"},{\"get\":\"B\"},{\"get\":\"C\"},{\"get\":\"D\"},{\"get\":\"E\"},{\"get\":\"F\"},{\"get\":\"G\"},{\"get\":\"H\"},{\"get\":\"I\"},{\"get\":\"J\"},{\"get\":\"K\"},{\"get\":\"L\"},{\"get\":\"M\"}]}")));
        });

        Run("用户隔离：账户名长度与字符集", () =>
        {
            var name = UserIsolation.AccountFor("clipboard");
            Assert.True(name.Length <= 20, "账户名不超过 20 字符");
            Assert.True(name.All(c => char.IsLetterOrDigit(c) || c == '_'), "账户名只有字母数字下划线");
            Assert.Equal(name, UserIsolation.AccountFor("clipboard"));
            Assert.True(name != UserIsolation.AccountFor("clipboard2"), "不同包不撞名");
        });

        Run("用户隔离：队列路径与请求/应答命名", () =>
        {
            var request = IsolatedQueue.Request("clipboard-abc");
            var reply = IsolatedQueue.Reply("clipboard-abc");
            Assert.True(request.EndsWith("clipboard-abc.req.json", StringComparison.Ordinal), "请求文件后缀");
            Assert.True(reply.EndsWith("clipboard-abc.res.json", StringComparison.Ordinal), "应答文件后缀");
            Assert.Equal(Path.GetDirectoryName(request), Path.GetDirectoryName(reply));
        });

        Run("用户隔离：队列目录可用 HTA_QUEUE 覆盖", () =>
        {
            var old = Environment.GetEnvironmentVariable("HTA_QUEUE");
            try
            {
                Environment.SetEnvironmentVariable("HTA_QUEUE", @"C:\tmp\hta-queue-test");
                Assert.Equal(@"C:\tmp\hta-queue-test", IsolatedQueue.Dir);
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_QUEUE", old);
            }
        });

        Run("用户隔离：grants.fs 授权记录去重、icacls 参数可读", () =>
        {
            var merged = UserIsolation.MergeGrants(
                new[] { @"C:\work\", @"C:\WORK\docs" },
                new[] { @"C:\work", @"C:\data\", @"c:\data" });
            Assert.Equal(3, merged.Count);
            Assert.Equal(@"C:\work", merged[0]);
            Assert.Equal(@"C:\WORK\docs", merged[1]);
            Assert.Equal(@"C:\data", merged[2]);

            var grant = UserIsolation.GrantArgs(@"C:\my docs\", "hta_clip_a78c");
            Assert.Equal("\"C:\\my docs\" /grant \"hta_clip_a78c:(OI)(CI)M\"", grant);

            var revoke = UserIsolation.RevokeArgs(@"C:\my docs\", "hta_clip_a78c");
            Assert.Equal("\"C:\\my docs\" /remove:g \"hta_clip_a78c\"", revoke);
        });

        Run("安装清单：往返、篡改与缺失都能查出来，PATH 增删不重复", () =>
        {
            var root = Path.Combine(Path.GetTempPath(), "hta-inst-" + Guid.NewGuid().ToString("N")[..8]);
            var bin = Path.Combine(root, "bin");
            Directory.CreateDirectory(Path.Combine(bin, "sub"));
            File.WriteAllText(Path.Combine(bin, "hta.dll"), "a");
            File.WriteAllText(Path.Combine(bin, "sub", "readme.txt"), "b");

            var manifest = InstallManifest.Build(bin, "0.9.0", root, bin);
            Assert.Equal(2, manifest.Files.Count);
            var path = Path.Combine(root, InstallManifest.FileName);
            manifest.Save(path);
            var loaded = InstallManifest.Load(path);
            Assert.Equal("0.9.0", loaded.Version);
            Assert.Equal(2, loaded.Files.Count);
            Assert.True(Distribution.Verify(loaded).Ok, "刚写好的清单应该校验通过");

            File.WriteAllText(Path.Combine(bin, "hta.dll"), "changed");
            var modified = Distribution.Verify(loaded);
            Assert.Equal(1, modified.Modified.Count);
            Assert.Equal("hta.dll", modified.Modified[0]);

            File.Delete(Path.Combine(bin, "sub", "readme.txt"));
            File.WriteAllText(Path.Combine(bin, "extra.dll"), "x");
            var broken = Distribution.Verify(loaded);
            Assert.Equal(1, broken.Missing.Count);
            Assert.Equal(1, broken.Extra.Count);
            Assert.False(broken.Ok, "缺文件时不该算完好");

            var binDir = @"C:\Users\demo\AppData\Local\hta\bin";
            var merged = Distribution.MergePath(@"C:\Windows;C:\Tools", binDir);
            Assert.Equal(@"C:\Windows;C:\Tools;C:\Users\demo\AppData\Local\hta\bin", merged);
            Assert.True(Distribution.PathContains(merged, @"c:\users\demo\appdata\local\HTA\bin"), "大小写不同也算在 PATH 里");
            Assert.Equal(merged, Distribution.MergePath(merged, binDir));
            Assert.Equal(@"C:\Windows;C:\Tools", Distribution.RemovePath(merged, binDir + "\\"));
            Assert.Equal("", Distribution.RemovePath(binDir, binDir));

            try { Directory.Delete(root, true); } catch { /* 清不掉就算了 */ }
        });
    }

    private static void DoctorPacksTests()
    {
        Run("doctor 包摘要：档位、op 数与能力", () =>
        {
            var manifest = new AppManifest { Id = "clipboard", Name = "剪贴板", Layer = "L1", Isolation = "process", Sandbox = "strict" };
            var line = DoctorPacks.Describe(manifest, 2, new[] { "clipboard" });
            Assert.Equal("pack.clipboard=剪贴板（L1）isolation=process sandbox=strict 2 op caps=clipboard grants=（不受限）", line);
        });

        Run("doctor 包摘要：无能力与 fs 授权计数", () =>
        {
            var manifest = new AppManifest { Id = "excel", Name = "Excel", Layer = "L1" };
            manifest.Grants["fs"] = new List<string> { @"C:\work" };
            var line = DoctorPacks.Describe(manifest, 20, Array.Empty<string>());
            Assert.Contains("caps=（无）", line);
            Assert.Contains("grants=fs=1", line);
        });
    }

    // ---------- 在线升级 ----------

    private static void UpgradeTests()
    {
        Run("升级：版本比较认数字段，预发布比正式版旧", () =>
        {
            Assert.Equal(-1, ReleaseInfo.Compare("1.2.0", "1.10.0"));
            Assert.Equal(1, ReleaseInfo.Compare("2.0.1", "2.0.0"));
            Assert.Equal(0, ReleaseInfo.Compare("1.2", "1.2.0"));
            Assert.Equal(-1, ReleaseInfo.Compare("2.0.0-beta.1", "2.0.0"));
            Assert.Equal(0, ReleaseInfo.Compare("2.0.0-beta.1", "2.0.0-beta.1"));
            Assert.Equal(0, ReleaseInfo.Compare("看心情", "看心情"));
        });

        Run("升级：发布说明校验产品名、版本、包名与摘要", () =>
        {
            const string good = """
            {"schema":1,"product":"hta","version":"1.2.3","file":"hta-1.2.3.zip",
             "sha256":"0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef","size":10}
            """;
            var info = ReleaseInfo.Parse(good, "测试");
            Assert.Equal("1.2.3", info.Version);
            Assert.Equal("hta-1.2.3.zip", info.File);

            Assert.Throws<OpException>(() => ReleaseInfo.Parse(good.Replace("\"hta\"", "\"other\""), "测试"));
            Assert.Throws<OpException>(() => ReleaseInfo.Parse(good.Replace("1.2.3", ""), "测试"));
            Assert.Throws<OpException>(() => ReleaseInfo.Parse(good.Replace("hta-1.2.3.zip", ""), "测试"));
            Assert.Throws<OpException>(() => ReleaseInfo.Parse(
                good.Replace("0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef", "short"), "测试"));
            Assert.False(ReleaseInfo.SigningPayload(good).SequenceEqual(ReleaseInfo.SigningPayload(good + " ")),
                "改过发布说明的字节，签名载荷就该不同");
        });

        Run("升级：本地源端到端，验摘要、写清单，失败回滚", () =>
        {
            var root = Path.Combine(Path.GetTempPath(), "hta-up-" + Guid.NewGuid().ToString("N")[..8]);
            var feed = Path.Combine(root, "feed");
            var payload = Path.Combine(root, "payload");
            var bin = Path.Combine(root, "install", "app");
            Directory.CreateDirectory(feed);
            Directory.CreateDirectory(payload);
            File.WriteAllText(Path.Combine(payload, "hta.dll"), "fake-dll-v2");
            File.WriteAllText(Path.Combine(payload, "hta.exe"), "fake-exe-v2");
            // 发布包根上带 apps\：包要落在安装根的 apps\，不能铺进 app\（那里只放 CLI）
            var packDir = Path.Combine(payload, "apps", "excel");
            Directory.CreateDirectory(packDir);
            File.WriteAllText(Path.Combine(packDir, "hta.app.json"), "{}");
            File.WriteAllText(Path.Combine(packDir, "Hta.Excel.dll"), "fake-pack-excel");

            var zip = Path.Combine(feed, "hta-9.9.9.zip");
            System.IO.Compression.ZipFile.CreateFromDirectory(payload, zip);
            var sha = Distribution.Sha256(zip);
            var release = $$"""
            {"schema":1,"product":"hta","version":"9.9.9","file":"hta-9.9.9.zip","sha256":"{{sha}}","size":{{new FileInfo(zip).Length}}}
            """;
            File.WriteAllText(Path.Combine(feed, ReleaseInfo.FileName), release);

            var unsigned = Assert.Throws<OpException>(() => Upgrade.Apply(feed, targetBinDir: bin));
            Assert.Contains("没有签名", unsigned.Message);

            var (from, to, manifest) = Upgrade.Apply(feed, allowUnsigned: true, targetBinDir: bin);
            Assert.Equal("0.0.0", from);
            Assert.Equal("9.9.9", to);
            Assert.Equal("fake-dll-v2", File.ReadAllText(Path.Combine(bin, "hta.dll")));
            Assert.Equal(2, manifest.Files.Count);
            Assert.False(Directory.Exists(Path.Combine(bin, "apps")), "应用包不该铺进 app\\");
            Assert.Equal("fake-pack-excel",
                File.ReadAllText(Path.Combine(root, "install", "apps", "excel", "Hta.Excel.dll")));
            Assert.Equal("9.9.9", InstallManifest.Load(Path.Combine(root, "install", InstallManifest.FileName)).Version);
            Assert.False(Directory.Exists(Path.Combine(root, "install", "app.bak")), "成功后不该留备份");
            Assert.True(Distribution.Verify(manifest).Ok, "刚装好的应该核对通过");

            Assert.Throws<OpException>(() => Upgrade.Apply(feed, allowUnsigned: true, targetBinDir: bin));
            Upgrade.Apply(feed, allowUnsigned: true, force: true, targetBinDir: bin);

            // 清单还在、文件被人手工删了要当成没装，否则 upgrade 永远说「已是最新」，重装都装不上
            var manifestPath = Path.Combine(root, "install", InstallManifest.FileName);
            Assert.Equal("9.9.9", Upgrade.InstalledVersion(manifestPath));
            File.Delete(Path.Combine(bin, "hta.exe"));
            Assert.Equal("0.0.0", Upgrade.InstalledVersion(manifestPath));

            File.AppendAllText(zip, "x");
            var bad = Assert.Throws<OpException>(() => Upgrade.Apply(feed, allowUnsigned: true, force: true, targetBinDir: bin));
            Assert.Contains("不符", bad.Message);
            Assert.Equal("fake-dll-v2", File.ReadAllText(Path.Combine(bin, "hta.dll")));

            try { Directory.Delete(root, true); } catch { /* 清不掉就算了 */ }
        });

        Run("升级：签名能认自己签的，改一个字节就不认", () =>
        {
            const string json = """{"schema":1,"product":"hta","version":"1.0.0","file":"a.zip","sha256":"0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef"}""";
            using var key = System.Security.Cryptography.ECDsa.Create();
            var sig = Convert.ToBase64String(key.SignData(ReleaseInfo.SigningPayload(json),
                System.Security.Cryptography.HashAlgorithmName.SHA256));
            var keys = new List<System.Security.Cryptography.ECDsa> { key };

            Upgrade.VerifyOrWarn(json, sig, false, "测试", keys);

            var tampered = Assert.Throws<OpException>(() =>
                Upgrade.VerifyOrWarn(json.Replace("1.0.0", "1.0.1"), sig, false, "测试", keys));
            Assert.Contains("签名无效", tampered.Message);

            var noKey = Assert.Throws<OpException>(() =>
                Upgrade.VerifyOrWarn(json, sig, false, "测试", new List<System.Security.Cryptography.ECDsa>()));
            Assert.Contains("没法验签", noKey.Message);
        });
    }

    // ---------- 安装：应用包跟着 CLI 一起落地 ----------

    private static void DistributionPacksTests()
    {
        Run("安装：apps\\ 搬到状态目录，不进 app\\，升级时删掉源里没有的旧包", () =>
        {
            var root = Path.Combine(Path.GetTempPath(), "hta-install-" + Guid.NewGuid().ToString("N")[..8]);
            var oldInstall = Environment.GetEnvironmentVariable("HTA_INSTALL_DIR");
            try
            {
                var src = Path.Combine(root, "dist");
                Directory.CreateDirectory(src);
                File.WriteAllText(Path.Combine(src, "hta.dll"), "cli");
                var excel = Path.Combine(src, "apps", "excel");
                Directory.CreateDirectory(excel);
                File.WriteAllText(Path.Combine(excel, "hta.app.json"), "{\"id\":\"excel\"}");
                File.WriteAllText(Path.Combine(excel, "Hta.Excel.dll"), "x");

                Environment.SetEnvironmentVariable("HTA_INSTALL_DIR", Path.Combine(root, "home"));
                Assert.True(Distribution.AppsDir.StartsWith(Path.Combine(root, "home"), StringComparison.OrdinalIgnoreCase),
                    "HTA_INSTALL_DIR 应该同时挪走 apps 目录");

                var manifest = Distribution.Install(src, "1.0.0", updatePath: false);
                Assert.False(Directory.Exists(Path.Combine(Distribution.BinDir, "apps")), "apps 不该被塞进 app\\");
                Assert.True(File.Exists(Path.Combine(Distribution.AppsDir, "excel", "Hta.Excel.dll")),
                    "应用包要落到 <RootDir>\\apps\\excel");
                Assert.False(manifest.Files.Any(f => f.Path.StartsWith("apps", StringComparison.OrdinalIgnoreCase)),
                    "清单只记 CLI 文件，装包不算完整性检查的一部分");

                // 升级：新发布目录里只剩 word，excel 得删掉
                var src2 = Path.Combine(root, "dist2");
                Directory.CreateDirectory(src2);
                File.WriteAllText(Path.Combine(src2, "hta.dll"), "cli2");
                var word = Path.Combine(src2, "apps", "word");
                Directory.CreateDirectory(word);
                File.WriteAllText(Path.Combine(word, "hta.app.json"), "{\"id\":\"word\"}");
                File.WriteAllText(Path.Combine(word, "Hta.Word.dll"), "y");
                Distribution.Install(src2, "1.1.0", updatePath: false);

                Assert.True(File.Exists(Path.Combine(Distribution.AppsDir, "word", "Hta.Word.dll")), "新包要装上");
                Assert.False(Directory.Exists(Path.Combine(Distribution.AppsDir, "excel")), "源里没有的旧包要删掉");
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_INSTALL_DIR", oldInstall);
                try { if (Directory.Exists(root)) Directory.Delete(root, recursive: true); } catch { }
            }
        });

        Run("发布链：publish 打应用包，pack 支持 -NoSign，MSI 把 apps 装到状态目录", () =>
        {
            var publish = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "publish.ps1"));
            Assert.Contains("pack.ps1", publish);
            Assert.Contains("-NoSign", publish);
            Assert.Contains("apps", publish);
            var pack = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "pack.ps1"));
            Assert.Contains("$noSign", pack);
            var msi = File.ReadAllText(Path.Combine(RepoRoot(), "scripts", "build-msi.py"));
            // CI 的 stdout 是 cp1252，脚本里中文 print 必须先把流切成 UTF-8，否则打包那步必挂
            Assert.Contains("reconfigure(encoding=", msi);

            Assert.Contains("(\"AppsDir\", \"HtaDir\", \"apps\")", msi);
        });
    }

    private static void CliSurfaceTests()
    {
        Run("CLI 表面：hta --version 真能跑，帮助与文档说的是同一件事", () =>
        {
            var cli = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Cli", "Program.cs"));
            Assert.Contains("\"version\" or \"--version\" or \"-v\" => CmdVersion()", cli);
            Assert.Contains("hta --version            只报版本", cli);

            // 文档里已经让用户敲这个命令（bug 报告模板也要他们贴），实现不能缺
            foreach (var rel in new[] { "README.md", "README.zh-CN.md", "SECURITY.md", "docs/install-from-release.md" })
            {
                Assert.Contains("hta --version", File.ReadAllText(Path.Combine(RepoRoot(), rel)));
            }
        });
    }

    // ---------- 对象模型目录与 discover ----------

    private static ObjectModel LoadCatalog() =>
        ObjectModel.LoadEmbedded(typeof(Program).Assembly, "Hta.Tests.object-model.json");

    private static void ObjectModelTests()
    {
        Run("对象模型：目录可加载，Range 有 Value/AutoFit", () =>
        {
            var model = LoadCatalog();
            Assert.True(model.Types.Count >= 650, $"类型数只有 {model.Types.Count}");
            var range = model.Find("Range");
            Assert.True(range is not null, "找不到 Range 类型");
            Assert.True(range!.Members.Any(member => member.Name == "Value"), "Range 缺 Value");
            Assert.True(range.Members.Any(member => member.Name == "AutoFit"), "Range 缺 AutoFit");
        });

        Run("对象模型：样板成员、RHS、Dummy、下划线名字都剪掉了", () =>
        {
            var model = LoadCatalog();
            var bad = new List<string>();
            foreach (var type in model.Types)
            {
                if (type.Name.StartsWith('_')) { bad.Add("type " + type.Name); }
                foreach (var member in type.Members)
                {
                    if (member.Name.StartsWith('_')) { bad.Add(type.Name + "." + member.Name); }
                    if (member.Name is "RHS" or "QueryInterface" or "AddRef" or "Release" or "Invoke")
                    {
                        bad.Add(type.Name + "." + member.Name);
                    }
                    if (member.Name.StartsWith("Dummy", StringComparison.OrdinalIgnoreCase))
                    {
                        bad.Add(type.Name + "." + member.Name);
                    }
                }
            }
            Assert.True(bad.Count == 0, $"还有 {bad.Count} 个没剪掉：{string.Join("、", bad.Take(5))}");
        });

        Run("对象模型：签名带参数与返回类型（Range.Value / Chart.ChartType）", () =>
        {
            var model = LoadCatalog();
            var value = model.Find("Range")!.Members.First(member => member.Name == "Value");
            Assert.Equal("Value(RangeValueDataType, lcid)", value.Signature);
            Assert.Equal("variant", value.Returns);

            var chartType = model.Find("Chart")!.Members.First(member => member.Name == "ChartType");
            Assert.Equal("XlChartType", chartType.Returns);
        });

        Run("对象模型：枚举常量带值（XlChartType.xlColumnClustered = 51）", () =>
        {
            var model = LoadCatalog();
            var chartType = model.Find("XlChartType");
            Assert.True(chartType is not null, "找不到 XlChartType 枚举");

            var column = chartType!.Members.FirstOrDefault(member => member.Name == "xlColumnClustered");
            Assert.True(column is not null, "XlChartType 缺 xlColumnClustered");
            Assert.Equal("const", column!.Kind);
            Assert.Equal("51", column.Returns);
            Assert.Equal("xlColumnClustered = 51", column.Signature);
            Assert.Equal("常量", column.KindText);

            // 值是真的从 VARIANT 里读出来的，不是占位串
            var pie = chartType.Members.First(member => member.Name == "xlPie");
            Assert.Equal("5", pie.Returns);
        });

        Run("discover：中文别名能落到枚举常量（柱状图 → xlColumnClustered）", () =>
        {
            var model = LoadCatalog();
            var result = model.Discover(new[] { "XlChartType.xlColumnClustered", "Chart.ChartType" }, "柱状图", 5);

            Assert.True(
                result.Hits.Any(hit => hit.TypeName == "XlChartType" && hit.Member == "xlColumnClustered" && hit.Kind == "const"),
                "没落到 XlChartType.xlColumnClustered");
            Assert.True(
                result.Hits.Any(hit => hit.TypeName == "Chart" && hit.Member == "ChartType"),
                "丢了 Chart.ChartType");
        });

        Run("别名表：每个词条都能解析到类型或成员", () =>
        {
            var model = LoadCatalog();
            using var stream = typeof(Program).Assembly.GetManifestResourceStream("Hta.Tests.aliases.json")!;
            using var doc = JsonDocument.Parse(stream);

            var terms = new List<string>();
            foreach (var property in doc.RootElement.EnumerateObject())
            {
                if (property.Name.StartsWith('_')) { continue; }
                foreach (var term in property.Value.EnumerateArray())
                {
                    var text = term.GetString();
                    if (!string.IsNullOrWhiteSpace(text)) { terms.Add(text!); }
                }
            }

            Assert.True(terms.Count >= 170, $"别名词条只有 {terms.Count} 条");
            var dead = terms.Where(term => !model.Resolve(term).Any()).ToList();
            Assert.True(dead.Count == 0, $"解析不了：{string.Join("、", dead.Take(5))}");
        });

        Run("discover：按类型分组，limit 数的是类型不是行", () =>
        {
            var model = LoadCatalog();
            var result = model.Discover(new[] { "Chart" }, "图表", 1);
            var groups = ObjectModel.Grouped(result.Hits).ToList();

            Assert.Equal(1, groups.Count);
            Assert.True(groups[0].Count >= 2, "类型命中应该带几条样例方法");
            Assert.True(groups[0].All(hit => hit.TypeName == "Chart"), "一组里混进了别的类型");
        });
    }

// ---------- 最近邻提示 ----------

    private static void SuggestTests()
    {
        Run("Suggest：编辑距离与最近邻 op 提示", () =>
        {
            Assert.Equal(1, Suggest.Distance("write", "writ"));
            Assert.Equal(0, Suggest.Distance("open", "open"));

            var hint = Suggest.For("writ", new[] { "write", "open", "read" });
            Assert.True(hint.Contains("write"), $"应提示 write，实际：{hint}");

            Assert.Equal("", Suggest.For("write", new[] { "write" }));
            Assert.Equal("", Suggest.For("zzzzz", new[] { "write" }));
        });

        Run("Suggest：前缀（write_formula → write）也算近邻", () =>
        {
            var hint = Suggest.For("write_f", new[] { "write", "write_formula", "read" });
            Assert.True(hint.Contains("write_formula"), $"应提示 write_formula，实际：{hint}");
        });

        Run("Suggest：从报错里认出拼错的参数名", () =>
        {
            var hint = Suggest.ForWrongArg("缺少参数 rang", new[] { "range", "values" });
            Assert.True(hint.Contains("range"), $"应提示 range，实际：{hint}");
        });
    }

    private static void ArgsTests()
    {
        Run("Args.Str：数字与布尔转成文本", () =>
        {
            var args = new Args(Json("""{"i":42,"d":1.5,"t":true,"f":false,"s":"x","e":""}"""));
            Assert.Equal("42", args.Str("i"));
            Assert.Equal("1.5", args.Str("d"));
            Assert.Equal("true", args.Str("t"));
            Assert.Equal("false", args.Str("f"));
            Assert.Equal("x", args.Str("s"));
            Assert.Equal("", args.Str("e"));
        });

        Run("Args.Str：缺失、null、数组、对象都走回退", () =>
        {
            var args = new Args(Json("""{"n":null,"arr":[1],"obj":{"a":1}}"""));
            Assert.Equal(null, args.Str("missing"));
            Assert.Equal("fb", args.Str("missing", "fb"));
            Assert.Equal("fb", args.Str("n", "fb"));
            Assert.Equal("fb", args.Str("arr", "fb"));
            Assert.Equal("fb", args.Str("obj", "fb"));
        });

        Run("Args.StrReq：缺参数报出参数名", () =>
        {
            var args = new Args(Json("""{"v":"ok"}"""));
            Assert.Equal("ok", args.StrReq("v"));
            var ex = Assert.Throws<OpException>(() => args.StrReq("need"));
            Assert.Contains("缺少参数 need", ex.Message);
        });

        Run("Args.Int：数字、数字串、小数、越界", () =>
        {
            var args = new Args(Json("""{"n":12,"s":"34","neg":-5,"d":3.9,"big":1e12}"""));
            Assert.Equal(12, args.Int("n"));
            Assert.Equal(34, args.Int("s"));
            Assert.Equal(-5, args.Int("neg"));
            Assert.Equal(5, args.Int("d", 5));
            Assert.Equal(7, args.Int("big", 7));
        });

        Run("Args.Int：非法串与缺失走回退", () =>
        {
            var args = new Args(Json("""{"s":"abc","t":true}"""));
            Assert.Equal(3, args.Int("s", 3));
            Assert.Equal(4, args.Int("t", 4));
            Assert.Equal(9, args.Int("missing", 9));
        });

        Run("Args.Bool：只认布尔与布尔串", () =>
        {
            var args = new Args(Json("""{"t":true,"f":false,"s":"TRUE","y":"yes","n":1}"""));
            Assert.True(args.Bool("t"), "true 应为真");
            Assert.False(args.Bool("f"), "false 应为假");
            Assert.True(args.Bool("s"), "\"TRUE\" 应解析为真");
            Assert.False(args.Bool("y"), "\"yes\" 不是布尔串");
            Assert.True(args.Bool("n", true), "数字走回退");
            Assert.True(args.Bool("missing", true), "缺失走回退");
        });

        Run("Args.Has/Raw：缺失时是 Undefined", () =>
        {
            var args = new Args(Json("""{"v":0}"""));
            Assert.True(args.Has("v"), "有 v");
            Assert.False(args.Has("zz"), "没有 zz");
            Assert.Equal(JsonValueKind.Undefined, args.Raw("zz").ValueKind);
            Assert.Equal(JsonValueKind.Number, args.Raw("v").ValueKind);
        });

        Run("Args：非对象根当空参数", () =>
        {
            var args = new Args(Json("[1,2]"));
            Assert.False(args.Has("0"), "数组根没有属性");
            Assert.Equal("d", args.Str("0", "d"));
            Assert.Equal(1, args.Int("0", 1));
        });

        Run("Args.Matrix：单值当 1x1", () =>
        {
            var args = new Args(Json("""{"m":"x"}"""));
            var rows = args.Matrix("m")!;
            Assert.Equal(1, rows.Length);
            Assert.Equal(1, rows[0].Length);
            Assert.Equal("x", rows[0][0]);
        });

        Run("Args.Matrix：null 与空数组", () =>
        {
            Assert.Equal(null, new Args(Json("""{"m":null}""")).Matrix("m"));
            Assert.Equal(null, new Args(Json("{}")).Matrix("m"));
            Assert.Equal(0, new Args(Json("""{"m":[]}""")).Matrix("m")!.Length);
        });

        Run("Args.Matrix：一维单行、二维多行", () =>
        {
            var oneRow = new Args(Json("""{"m":[1,2,3]}""")).Matrix("m")!;
            Assert.Equal(1, oneRow.Length);
            Assert.Equal(3, oneRow[0].Length);

            var grid = new Args(Json("""{"m":[[1,2],[3,4]]}""")).Matrix("m")!;
            Assert.Equal(2, grid.Length);
            Assert.Equal(2, grid[0].Length);
            Assert.Equal(1d, (double)grid[0][0]!);
            Assert.Equal(4d, (double)grid[1][1]!);
        });

        Run("Args：Root 原样、ScalarOf 转 CLR 值", () =>
        {
            var args = new Args(Json("""{"i":42}"""));
            Assert.Equal(JsonValueKind.Object, args.Root.ValueKind);
            Assert.Equal(42, args.Root.GetProperty("i").GetInt32());

            Assert.Equal(true, Args.ScalarOf(Json("true")));
            Assert.Equal(null, Args.ScalarOf(Json("null")));
            Assert.Equal("s", Args.ScalarOf(Json("\"s\"")));
            Assert.Equal(3d, Args.ScalarOf(Json("3")));
        });

        Run("Args.Empty：读什么都拿回退", () =>
        {
            Assert.False(Args.Empty.Has("x"), "空参数没有属性");
            Assert.Equal("d", Args.Empty.Str("x", "d"));
            Assert.Equal(2, Args.Empty.Int("x", 2));
            Assert.True(Args.Empty.Bool("x", true), "空参数走回退");
            Assert.Equal(null, Args.Empty.Matrix("x"));
        });
    }

    // ---------- 能力包规则 ----------

    private static string PackWith(string extra) =>
        "{\"app\":\"t\",\"ops\":{\"a\":{\"tier\":\"read\",\"layer\":\"L0\"}}," + extra + "}";

    private static void PackRulesTests()
    {
        Run("能力包：transport 默认 uia、可自定义", () =>
        {
            Assert.Equal("uia", CapabilityPack.Parse(PackWith("\"title\":\"T\"")).Transport);
            Assert.Equal("com", CapabilityPack.Parse(PackWith("\"transport\":\"com\"")).Transport);
        });

        Run("能力包：JSON 语法错误报解析失败", () =>
        {
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse("{"));
            Assert.Contains("解析失败", ex.Message);
        });

        Run("能力包：null 解析结果报空", () =>
        {
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse("null"));
            Assert.Contains("解析结果为空", ex.Message);
        });

        Run("能力包：未知名能力被拒", () =>
        {
            var json = "{\"app\":\"t\",\"ops\":{\"a\":{\"tier\":\"read\",\"layer\":\"L0\",\"caps\":[\"nope\"]}}}";
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse(json));
            Assert.Contains("nope", ex.Message);
        });

        Run("能力包：recipe 引用不存在的 op 会列出本包 op", () =>
        {
            var ex = Assert.Throws<OpException>(() =>
                CapabilityPack.Parse(PackWith("\"recipes\":[{\"task\":\"做点事\",\"ops\":[\"zzz\"]}]")));
            Assert.Contains("引用了不存在的 op zzz", ex.Message);
            Assert.Contains("本包有", ex.Message);
        });

        Run("能力包：recipe 缺 task 或 ops", () =>
        {
            var noTask = Assert.Throws<OpException>(() =>
                CapabilityPack.Parse(PackWith("\"recipes\":[{\"task\":\"  \",\"ops\":[\"a\"]}]")));
            Assert.Contains("没有 task", noTask.Message);

            var noOps = Assert.Throws<OpException>(() =>
                CapabilityPack.Parse(PackWith("\"recipes\":[{\"task\":\"做点事\",\"ops\":[]}]")));
            Assert.Contains("没有 ops", noOps.Message);
        });

        Run("能力包：recipe 的 steps 也要校验 op，并留下参数", () =>
        {
            var pack = CapabilityPack.Parse(PackWith(
                "\"recipes\":[{\"task\":\"t\",\"steps\":[{\"op\":\"t.a\",\"args\":{\"x\":1}}]}]"));
            Assert.Equal(1, pack.Recipes[0].Steps!.Count);
            Assert.Contains("\"op\":\"a\"", pack.Recipes[0].Steps![0].GetRawText());

            var bad = Assert.Throws<OpException>(() => CapabilityPack.Parse(PackWith(
                "\"recipes\":[{\"task\":\"t\",\"steps\":[{\"op\":\"nope\"}]}]")));
            Assert.Contains("引用了不存在的 op nope", bad.Message);

            var noOp = Assert.Throws<OpException>(() => CapabilityPack.Parse(PackWith(
                "\"recipes\":[{\"task\":\"t\",\"steps\":[{\"args\":{\"x\":1}}]}]")));
            Assert.Contains("第 1 步缺少 op", noOp.Message);
        });

        Run("能力包：word/ppt/clipboard 的配方带能跑的 steps", () =>
        {
            foreach (var (dir, app) in new[] { ("Hta.Word", "word"), ("Hta.Ppt", "ppt"), ("Hta.Clipboard", "clipboard") })
            {
                var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", dir, "pack.json"));
                Assert.True(pack.Recipes.Count > 0, $"{app} 应当有配方");
                foreach (var recipe in pack.Recipes)
                {
                    Assert.True(recipe.Steps is { Count: > 0 }, $"{app} 的「{recipe.Task}」应当带 steps（否则一条命令跑不起来）");
                    foreach (var step in recipe.Steps!)
                    {
                        var op = step.GetProperty("op").GetString();
                        Assert.True(pack.Ops.ContainsKey(op!), $"{app} 的「{recipe.Task}」引用了不存在的 op {op}");
                    }
                }
            }
        });

        Run("宏：按 recipe 跑 steps 配方，args 能覆盖默认参数", () =>
        {
            const string pack = """
            {
              "app": "fake",
              "ops": {
                "read":  { "tier": "read",   "layer": "L0" },
                "write": { "tier": "mutate", "layer": "L0" }
              },
              "recipes": [{
                "task": "写一段再读回",
                "ops": ["write", "read"],
                "steps": [
                  { "op": "write", "id": "w", "args": { "v": "默认文案" } },
                  { "op": "read", "args": { "v": "${w.echo}" } }
                ],
                "args": { "write": { "v": "默认文案" } }
              }]
            }
            """;

            var byDefault = new FakeAdapter(pack);
            var first = RunOps(byDefault, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = Json("""{"recipe":"fake.写一段"}""") });
            Assert.True(first.Ok, $"配方应当一把跑完：{first.Results[0].Error}");
            Assert.Equal(2, byDefault.Calls);
            Assert.Contains("默认文案", Wire.Serialize(first.Results[0].Data));

            var overridden = new FakeAdapter(pack);
            var second = RunOps(overridden, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = Json("""{"recipe":"fake.写一段","args":{"write":{"v":"调用方文案"}}}""") });
            Assert.True(second.Ok, $"覆盖默认参数后也应当成功：{second.Results[0].Error}");
            Assert.Contains("调用方文案", Wire.Serialize(second.Results[0].Data));
        });

        Run("宏：只有 ops 的配方缺参数时给出可操作的报错", () =>
        {
            var fake = new FakeAdapter("""
            {
              "app": "fake",
              "ops": { "read": { "tier": "read", "layer": "L0" }, "write": { "tier": "mutate", "layer": "L0" } },
              "recipes": [{ "task": "只有步骤没有参数", "ops": ["write", "read"] }]
            }
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = Json("""{"recipe":"fake.只有步骤"}""") });

            Assert.False(response.Ok, "没参数的配方不该硬跑");
            var error = response.Results[0].Error ?? "";
            Assert.Contains("只列了 op", error);
            Assert.Contains("args", error);
            Assert.Equal(0, fake.Calls);
        });

        Run("宏：带 steps 的配方也要过 apps 白名单", () =>
        {
            var fake = new FakeAdapter("""
            {
              "app": "fake",
              "ops": { "read": { "tier": "read", "layer": "L0" } },
              "recipes": [{ "task": "读一下", "steps": [{ "op": "read" }] }]
            }
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = Json("""{"recipe":"fake.读一下","apps":["exec"]}""") });

            Assert.False(response.Ok, "声明只碰 exec 却跑了 fake，应当被拒");
            var error = response.Results[0].Error ?? "";
            Assert.Contains("脚本声明只碰", error);
            Assert.Equal(0, fake.Calls);
        });

        Run("示例脚本：examples/scripts 里每条 op 与变量引用都成立", () =>
        {
            var packs = new Dictionary<string, CapabilityPack>(StringComparer.OrdinalIgnoreCase);
            foreach (var (dir, app) in new[]
                     {
                         ("Hta.Excel", "excel"), ("Hta.Word", "word"), ("Hta.Ppt", "ppt"),
                         ("Hta.Clipboard", "clipboard"), ("Hta.Browser", "browser"),
                         ("Hta.Photoshop", "ps"), ("Hta.Uia", "uia"),
                     })
                packs[app] = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", dir, "pack.json"));

            var dirs = Path.Combine(RepoRoot(), "examples", "scripts");
            var scripts = Directory.GetFiles(dirs, "*.json");
            Assert.True(scripts.Length >= 3, "examples/scripts 至少要有三条脚本");

            foreach (var file in scripts)
            {
                var name = Path.GetFileName(file);
                var doc = Json(File.ReadAllText(file));
                var steps = doc.GetProperty("ops")[0].GetProperty("args").GetProperty("steps");
                var known = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var index = 0;

                foreach (var step in steps.EnumerateArray())
                {
                    index++;
                    var op = step.GetProperty("op").GetString()!;
                    var dot = op.IndexOf('.');
                    Assert.True(dot > 0, $"{name} 第 {index} 步的 op 要写成 app.command：{op}");
                    var app = op[..dot];
                    Assert.True(packs.ContainsKey(app), $"{name} 第 {index} 步用了未知的包 {app}");
                    Assert.True(packs[app].Ops.ContainsKey(op[(dot + 1)..]), $"{name} 第 {index} 步的 {op} 在包里不存在");

                    // 变量引用只能指向前面已经跑过的步骤
                    foreach (System.Text.RegularExpressions.Match m in
                             System.Text.RegularExpressions.Regex.Matches(step.GetRawText(), @"\$\{([^}.]+)"))
                    {
                        var target = m.Groups[1].Value;
                        Assert.True(known.Contains(target), $"{name} 第 {index} 步引用了还没跑过的 ${target}");
                    }

                    Assert.False(step.GetRawText().Contains("${", StringComparison.Ordinal) &&
                                 System.Text.RegularExpressions.Regex.IsMatch(step.GetRawText(), @"\$\{[^}]*\.length"),
                        $"{name} 第 {index} 步用了 .length（宏只支持字段与下标）");

                    if (step.TryGetProperty("id", out var idEl)) known.Add(idEl.GetString()!);
                    known.Add(index.ToString());
                }
            }
        });

        Run("能力包：gotchas 空条目报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse(PackWith("\"gotchas\":[\"ok\",\"  \"]")));
            Assert.Contains("gotchas 里有空条目", ex.Message);
        });

        Run("能力包：limits 空条目报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse(PackWith("\"limits\":[\"\"]")));
            Assert.Contains("limits 里有空条目", ex.Message);
        });

        Run("能力包：空 op 名报错", () =>
        {
            var json = "{\"app\":\"t\",\"ops\":{\"\":{\"tier\":\"read\",\"layer\":\"L0\"}}}";
            var ex = Assert.Throws<OpException>(() => CapabilityPack.Parse(json));
            Assert.Contains("空 op 名", ex.Message);
        });

        Run("能力包：Summary 拼出配方/注意/边界", () =>
        {
            var pack = CapabilityPack.Parse(PackWith(
                "\"recipes\":[{\"task\":\"做点事\",\"ops\":[\"a\"]}]," +
                "\"gotchas\":[\"先算再存\"],\"limits\":[\"不支持刷新\"]"));
            Assert.Equal("1 条配方、1 条注意、1 条边界", PackDocs.Summary(pack));
        });

        Run("能力包：没有自描述时 Summary 为空", () =>
        {
            Assert.Equal("", PackDocs.Summary(CapabilityPack.Parse(PackWith("\"title\":\"T\""))));
        });

        Run("能力包：recipe 里的 app 前缀被去掉", () =>
        {
            var pack = CapabilityPack.Parse(PackWith("\"recipes\":[{\"task\":\"做点事\",\"ops\":[\"t.a\"]}]"));
            Assert.Equal("a", pack.Recipes[0].Ops[0]);
        });

        Run("仓内 5 个能力包自洽", () =>
        {
            var dir = Path.Combine(RepoRoot(), "src");
            var files = Directory.EnumerateFiles(dir, "pack.json", SearchOption.AllDirectories)
                .Where(f => !f.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}")
                         && !f.Contains($"{Path.DirectorySeparatorChar}obj{Path.DirectorySeparatorChar}"))
                .ToList();
            Assert.True(files.Count >= 5, $"应有至少 5 个能力包，实际 {files.Count}");

            var total = 0;
            foreach (var file in files)
            {
                var pack = CapabilityPack.LoadFile(file);
                Assert.True(pack.Ops.Count > 0, $"{file} 一个 op 都没有");
                foreach (var (name, spec) in pack.Ops)
                {
                    Assert.True(spec.Layer is "L0" or "L1" or "L2", $"{file} 的 {name} layer={spec.Layer}");
                    Assert.True(Tiers.Parse(spec.Tier) <= Tier.Destructive, $"{file} 的 {name} tier={spec.Tier}");
                }
                total += pack.Ops.Count;
            }
            Assert.True(total >= 45, $"全仓 op 合计应至少 45，实际 {total}");
        });
    }

    // ---------- 引擎规则 ----------

    private static void EngineRulesTests()
    {
        Run("引擎：未知 op 报错并列出可用 op", () =>
        {
            var fake = new FakeAdapter();
            var response = RunOps(fake, new RequestOptions(), new OpCall { Op = "fake.nope" });
            Assert.False(response.Ok, "未知 op 应当失败");
            Assert.Equal(1, response.Results.Count);
            Assert.Equal("error", response.Results[0].Status);
            Assert.Contains("没有 op", response.Results[0].Error ?? "");
            Assert.Contains("read", response.Results[0].Error ?? "");
            Assert.Equal(0, fake.Calls);
        });

        Run("引擎：拼错的 op 名给最近邻（你是不是要）", () =>
        {
            var response = RunOps(new FakeAdapter(), new RequestOptions(), new OpCall { Op = "fake.reed" });
            Assert.Contains("你是不是要：read", response.Results[0].Error ?? "");
        });

        Run("引擎：参数错误的报错自动附可用参数清单", () =>
        {
            var response = RunOps(new FakeAdapter(), new RequestOptions(), new OpCall { Op = "fake.argfail" });
            var error = response.Results[0].Error ?? "";
            Assert.Contains("可用参数", error);
            Assert.Contains("path（目标路径）", error);
            Assert.Contains("range（区域）", error);
            Assert.Contains("你是不是要：path", error);
        });

        Run("宏：exec.script 按序跑 steps，后一步能引用前一步结果", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[
              {"id":"r1","op":"fake.read","args":{"v":"hi"}},
              {"op":"fake.write","args":{"v":"${1.echo}"}}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, $"宏应当成功：{response.Results[0].Error}");
            Assert.Equal(2, fake.Calls);
            Assert.Equal("hi", fake.LastArgs.Str("v"));
            Assert.Contains("\"step\":1", Wire.Serialize(response.Results[0].Data));
        });

        Run("宏：args 里有嵌套对象/数组时不报「节点已有父节点」", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[
              {"id":"r1","op":"fake.write","args":{"v":"x","values":[["a"],[1]],"nest":{"k":"v"}}},
              {"op":"fake.read","args":{"v":"${1.echo}"}}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, $"嵌套 args 应当能跑：{response.Results[0].Error}");
            Assert.Equal(2, fake.Calls);
        });

        Run("宏：某步失败就停住，报错点名第几步", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[{"op":"fake.boom"},{"op":"fake.read"}]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.False(response.Ok, "宏里有失败步骤应当失败");
            Assert.Contains("第 1 步 fake.boom 失败", response.Results[0].Error ?? "");
            Assert.Equal(1, fake.Calls);
        });

        Run("宏：continueOnError 跳过失败步，failed 计数如实", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[
              {"op":"fake.boom","continueOnError":true},
              {"op":"fake.read","args":{"v":"ok"}}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, "跳过失败步后整条宏应当成功");
            Assert.Equal(2, fake.Calls);   // 失败步 + 后一步都跑了
            var data = Wire.Serialize(response.Results[0].Data);
            Assert.Contains("\"failed\":1", data);
            Assert.Contains("故意失败", data);
        });

        Run("宏：onError=continue 对全部步骤生效", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"onError":"continue","steps":[
              {"op":"fake.boom"},
              {"op":"fake.read"}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, $"onError=continue 应当跳过失败步：{response.Results[0].Error}");
            Assert.Equal(2, fake.Calls);
            Assert.Contains("\"failed\":1", Wire.Serialize(response.Results[0].Data));
        });

        Run("宏：变量引用支持 [下标] 与对象字段（${m.rows[0][1]}）", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[
              {"id":"m","op":"fake.matrix"},
              {"op":"fake.write","args":{"v":"${m.rows[0][1]}"}},
              {"op":"fake.read","args":{"v":"${m.name}"}}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, $"下标引用应当能跑：{response.Results[0].Error}");
            var data = Wire.Serialize(response.Results[0].Data);
            Assert.Contains("\"echo\":\"2\"", data);   // rows[0][1] = 2，数字按文本进 args
            Assert.Equal("m", fake.LastArgs.Str("v"));
        });

        Run("宏：允许嵌套 exec.script（内层独立作用域）", () =>
        {
            var fake = new FakeAdapter();
            var steps = Json("""
            {"steps":[
              {"op":"exec.script","args":{"steps":[{"op":"fake.read","args":{"v":"inner"}}]}},
              {"op":"fake.write","args":{"v":"after"}}
            ]}
            """);
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = steps });

            Assert.True(response.Ok, $"嵌套宏应当能跑：{response.Results[0].Error}");
            Assert.Equal(2, fake.Calls);
            Assert.Equal("after", fake.LastArgs.Str("v"));
        });

        Run("宏：嵌套超过 3 层直接报错；dry-run 不真跑", () =>
        {
            var fake = new FakeAdapter();
            var leaf = """{"op":"fake.read"}""";
            for (var i = 0; i < 4; i++)
                leaf = """{"op":"exec.script","args":{"steps":[""" + leaf + "]}}";
            var response = RunOps(fake, new RequestOptions { Consent = "mutate" },
                new OpCall { Op = "exec.script", Args = Json("""{"steps":[""" + leaf + "]}") });
            Assert.Contains("最多嵌套", response.Results[0].Error ?? "");

            var dry = RunOps(fake, new RequestOptions { Consent = "mutate", DryRun = true },
                new OpCall { Op = "exec.script", Args = Json("""{"steps":[{"op":"fake.read"}]}""") });
            Assert.Equal("dry", dry.Results[0].Status);
            Assert.Equal(0, fake.Calls);
        });

        Run("引擎：空 ops 直接成功", () =>
        {
            var response = RunOps(new FakeAdapter(), new RequestOptions());
            Assert.True(response.Ok, "没有 op 也算成功");
            Assert.Equal(0, response.Results.Count);
        });

        Run("引擎：AllowedApps 之外的应用被拒", () =>
        {
            var options = new RequestOptions { AllowedApps = new List<string> { "word" } };
            var response = RunOps(new FakeAdapter(), options, new OpCall { Op = "fake.read" });
            Assert.False(response.Ok, "未开放的应用应当失败");
            Assert.Contains("未开放应用 fake", response.Results[0].Error ?? "");
        });

        Run("策略：AtLeast 只抬不降", () =>
        {
            var policy = new Policy();
            Assert.Equal("mutate", policy.MaxTier);

            policy.AtLeast("read");
            Assert.Equal("mutate", policy.MaxTier);

            policy.AtLeast("destructive");
            Assert.Equal("destructive", policy.MaxTier);

            policy.AtLeast(null);
            Assert.Equal("destructive", policy.MaxTier);
        });

        Run("引擎：上限不够时 destructive op 被拒", () =>
        {
            var engine = NewEngine(new FakeAdapter(), new Policy());
            var response = engine.RunAsync(
                new OpRequest
                {
                    Ops = new List<OpCall> { new() { Op = "fake.wipe" } },
                    Opts = new RequestOptions { Consent = "destructive" },
                },
                CancellationToken.None).GetAwaiter().GetResult();

            Assert.False(response.Ok, "策略上限是 mutate 时不该放行 destructive");
            Assert.Contains("需要 destructive 授权", response.Results[0].Error ?? "");
        });

        Run("引擎：命令行授权抬高上限后 destructive op 放行", () =>
        {
            var fake = new FakeAdapter();
            var engine = NewEngine(fake, new Policy().AtLeast("destructive"));
            var response = engine.RunAsync(
                new OpRequest
                {
                    Ops = new List<OpCall> { new() { Op = "fake.wipe" } },
                    Opts = new RequestOptions { Consent = "destructive" },
                },
                CancellationToken.None).GetAwaiter().GetResult();

            Assert.True(response.Ok, "抬高上限后 destructive op 应当放行");
            Assert.Equal(1, fake.Calls);
        });
    }

    // ---------- UIA 规格补充 ----------

    private static void UiaExtraTests()
    {
        Run("按键：重复修饰键去重", () =>
        {
            var combos = KeySeq.Parse("ctrl+ctrl+a");
            Assert.Equal(1, combos.Count);
            Assert.Equal(1, combos[0].Modifiers.Count);
            Assert.Equal((ushort)0x41, combos[0].Key);
        });

        Run("按键：修饰键写在主键之后报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => KeySeq.Parse("a+ctrl"));
            Assert.Contains("修饰键要写在前面", ex.Message);
        });

        Run("按键：两个主键报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => KeySeq.Parse("ctrl+a+b"));
            Assert.Contains("只能有一个主键", ex.Message);
        });

        Run("按键：只有修饰键报错", () =>
        {
            var ex = Assert.Throws<OpException>(() => KeySeq.Parse("ctrl+shift"));
            Assert.Contains("只有修饰键、没有主键", ex.Message);
        });

        Run("按键：分号分隔多组", () =>
        {
            var combos = KeySeq.Parse("ctrl+a; del");
            Assert.Equal(2, combos.Count);
            Assert.Equal((ushort)0x2E, combos[1].Key);
            Assert.Equal(0, combos[1].Modifiers.Count);
        });

        Run("按键：f24 与 enter 的 VK", () =>
        {
            Assert.Equal((ushort)0x87, KeySeq.Parse("f24")[0].Key);
            Assert.Equal((ushort)0x0D, KeySeq.Parse("enter")[0].Key);
        });

        Run("菜单：数组里的非字符串被忽略", () =>
        {
            var parts = MenuPath.Parse(new Args(Json("""{"path":["文件",1,"另存为"]}""")));
            Assert.Equal("文件|另存为", string.Join("|", parts));
        });

        Run("菜单：> 分隔的字符串", () =>
        {
            var parts = MenuPath.Parse(new Args(Json("""{"menu":"文件 > 另存为"}""")));
            Assert.Equal("文件|另存为", string.Join("|", parts));
        });

        Run("按键守卫：alt+f4 危险、ctrl+esc 安全", () =>
        {
            Assert.Contains("alt+f4", KeyGuard.Reason(KeySeq.Parse("alt+f4")[0]) ?? "");
            Assert.Equal(null, KeyGuard.Reason(KeySeq.Parse("ctrl+esc")[0]));
        });
    }

    // ---------- 线上协议 ----------

    private static void WireTests()
    {
        Run("Wire：camelCase、null 省略、中文不转义", () =>
        {
            var json = Wire.Serialize(new { AppName = "中文", Note = (string?)null, Count = 1 });
            Assert.Contains("\"appName\":\"中文\"", json);
            Assert.False(json.Contains("note"), "null 字段应被省略");
            Assert.False(json.Contains("\\u"), "中文不应转成 \\uXXXX");
            Assert.Contains("\"count\":1", json);
        });

        Run("Wire.Line：以换行结尾", () =>
        {
            var line = Wire.Line(new { a = 1 });
            Assert.True(line.EndsWith("\n"), "每行以 \\n 结尾");
            Assert.Equal("{\"a\":1}", line.TrimEnd('\n'));
        });

        Run("OpOutcome：默认没有 diff", () =>
        {
            Assert.Equal(null, OpOutcome.Of(new { a = 1 }).Diff);
            Assert.Equal("改好了", OpOutcome.Of(null, "改好了").Diff);
        });

        Run("WireRequest：默认 run 命令、无 ops", () =>
        {
            var request = new WireRequest();
            Assert.Equal("run", request.Command);
            Assert.Equal(null, request.Ops);
            Assert.Equal(null, request.Opts);
        });
    }

    // ---------- 状态目录 ----------

    private static void HtaPathsTests()
    {
        Run("HtaPaths：文件都落在 Root 下", () =>
        {
            Assert.True(HtaPaths.TokenFile.StartsWith(HtaPaths.Root, StringComparison.OrdinalIgnoreCase), "token 在 Root 下");
            Assert.True(HtaPaths.AuditFile.StartsWith(HtaPaths.Root, StringComparison.OrdinalIgnoreCase), "audit 在 Root 下");
            Assert.True(HtaPaths.PolicyFile.StartsWith(HtaPaths.Root, StringComparison.OrdinalIgnoreCase), "policy 在 Root 下");
            HtaPaths.Ensure();
            Assert.True(Directory.Exists(HtaPaths.Root), "Ensure 建出目录");
        });

        Run("审计：记参数、敏感字段脱敏、脱敏或截断的记录不许重放", () =>
        {
            var home = Path.Combine(Path.GetTempPath(), "hta-audit-" + Guid.NewGuid().ToString("N"));
            var before = Environment.GetEnvironmentVariable("HTA_HOME");
            Environment.SetEnvironmentVariable("HTA_HOME", home);
            HtaPaths.Reset();
            try
            {
                void Write(string op, string args)
                {
                    var request = new OpRequest
                    {
                        Ops = new List<OpCall> { new() { Op = op, Args = Json(args) } },
                        Opts = new RequestOptions { Consent = "read" },
                    };
                    var response = new OpResponse
                    {
                        Ok = true,
                        Results = new List<OpResult> { new() { Op = op, Status = "ok", Ms = 3 } },
                    };
                    Audit.Write(request, response);
                }

                Write("clipboard.read", "{\"format\":\"text\",\"token\":\"super-secret\"}");
                var sensitive = File.ReadAllLines(HtaPaths.AuditFile).Last();
                Assert.Contains("\"token\":\"***\"", sensitive);
                Assert.Contains("\"format\":\"text\"", sensitive);
                Assert.Contains("\"redacted\":true", sensitive);
                Assert.False(sensitive.Contains("super-secret"), "明文 token 不能进日志");

                var refused = false;
                try { Audit.ReadReplay(1); }
                catch (OpException ex)
                {
                    refused = true;
                    Assert.Contains("脱敏", ex.Message);
                }
                Assert.True(refused, "脱敏的记录要拒绝重放，不能拿 *** 去调接口");

                Write("clipboard.read", "{\"format\":\"text\"}");
                var replay = Audit.ReadReplay(1);
                Assert.True(replay is not null, "干净记录要能还原");
                Assert.Equal("clipboard.read", replay!.Ops[0].Op);
                Assert.Contains("\"format\":\"text\"", replay.Ops[0].Args!.Value.GetRawText());
                Assert.Equal("read", replay.Opts.Consent);
                Assert.Contains("\"redacted\":false", File.ReadAllLines(HtaPaths.AuditFile).Last());

                var longArgs = "{\"text\":\"" + new string('x', 9000) + "\"}";
                Write("clipboard.write", longArgs);
                Assert.Contains("已截断", File.ReadAllLines(HtaPaths.AuditFile).Last());

                var tooLong = false;
                try { Audit.ReadReplay(1); }
                catch (OpException ex)
                {
                    tooLong = true;
                    Assert.Contains("截断", ex.Message);
                }
                Assert.True(tooLong, "截断的记录要拒绝重放，不能拿半截参数去执行");
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_HOME", before);
                HtaPaths.Reset();
                try { Directory.Delete(home, true); } catch { }
            }
        });
    }

    // ---------- 浏览器规格层 ----------

    private static void BrowserSpecTests()
    {
        Run("浏览器地址规范化：补协议、认已知 scheme、空地址报错", () =>
        {
            Assert.Equal("https://example.com/a", BrowserSpec.NormalizeUrl("example.com/a"));
            Assert.Equal("https://example.com", BrowserSpec.NormalizeUrl("  example.com  "));
            Assert.Equal("https://a.com/x", BrowserSpec.NormalizeUrl("//a.com/x"));
            Assert.Equal("http://a.com/x", BrowserSpec.NormalizeUrl("http://a.com/x"));
            Assert.Equal("about:blank", BrowserSpec.NormalizeUrl("about:blank"));
            Assert.Equal("file:///C:/tmp/a.html", BrowserSpec.NormalizeUrl("file:///C:/tmp/a.html"));

            var ex = Assert.Throws<OpException>(() => BrowserSpec.NormalizeUrl("   "));
            Assert.Contains("url 不能为空", ex.Message);
            Assert.Throws<OpException>(() => BrowserSpec.NormalizeUrl(null));
        });

        Run("浏览器关标签：等目标真的从列表里消失，再报 remaining", () =>
        {
            // closeTarget 是异步的：发完立刻查 /json/list 还能看到那张正在关的页，
            // 于是紧接着的 pages 会多一张、remaining 也不准（基准 343 就是被这个坑过）。
            var session = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Browser", "BrowserSession.cs"));
            Assert.Contains("Target.closeTarget 是异步的", session);
            Assert.Contains("after.All(p => !string.Equals(p.Id, page.Id, StringComparison.OrdinalIgnoreCase))", session);
            Assert.Contains("remaining = after.Count;", session);
        });

        Run("浏览器地址规范化：本机文件路径转 file://，路径不存在当场报错", () =>
        {
            // 真建一个文件：绝对路径、相对路径、只写文件名三种写法都要落到同一个 file:// URI。
            var dir = Path.Combine(Path.GetTempPath(), "hta-spec-" + Guid.NewGuid().ToString("N")[..8]);
            Directory.CreateDirectory(dir);
            var file = Path.Combine(dir, "a.html");
            File.WriteAllText(file, "<html><body>hi</body></html>");
            try
            {
                var expected = new Uri(file).AbsoluteUri;
                Assert.Equal(expected, BrowserSpec.NormalizeUrl(file));
                Assert.Contains("file:///", expected);

                var cwd = Directory.GetCurrentDirectory();
                Directory.SetCurrentDirectory(dir);
                try
                {
                    Assert.Equal(expected, BrowserSpec.NormalizeUrl("a.html"));
                    Assert.Equal(expected, BrowserSpec.NormalizeUrl(@".\a.html"));
                }
                finally { Directory.SetCurrentDirectory(cwd); }

                // %VAR% 写法：把前缀换成变量名再展开，应该回到同一个 URI
                var temp = Path.GetTempPath().TrimEnd('\\');
                if (file.StartsWith(temp, StringComparison.OrdinalIgnoreCase))
                    Assert.Equal(expected, BrowserSpec.NormalizeUrl("%TEMP%" + file[temp.Length..]));
            }
            finally { try { Directory.Delete(dir, true); } catch { } }

            var bad = Assert.Throws<OpException>(() => BrowserSpec.NormalizeUrl(@"artifacts\tmp\没有这个文件.html"));
            Assert.Contains("找不到本机文件", bad.Message);
        });

        Run("浏览器可执行文件：显式指定要校验，自动探测按顺序取第一个", () =>
        {
            var explicitPath = BrowserSpec.ResolveExe(@"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
                p => p.EndsWith(@"Google\Chrome\Application\chrome.exe", StringComparison.OrdinalIgnoreCase));
            Assert.Contains("Google", explicitPath);
            Assert.False(explicitPath.Contains('%'), "返回的路径要展开过环境变量");

            var missing = Assert.Throws<OpException>(() => BrowserSpec.ResolveExe(@"C:\nope\x.exe", _ => false));
            Assert.Contains("找不到浏览器可执行文件", missing.Message);

            var candidates = BrowserSpec.CandidateExes();
            Assert.True(candidates.Count >= 3, "至少要有 Edge 与 Chrome 的候选路径");
            var picked = BrowserSpec.CandidateExes()[2];
            var wanted = BrowserSpec.Expand(picked);
            Assert.Equal(wanted, BrowserSpec.ResolveExe(null, p => p == wanted));

            var none = Assert.Throws<OpException>(() => BrowserSpec.ResolveExe(null, _ => false));
            Assert.Contains("没找到 Edge / Chrome", none.Message);
        });

        Run("环境变量展开：认 %VAR%、未知变量原样保留、没有百分号原样返回", () =>
        {
            Environment.SetEnvironmentVariable("HTA_TEST_DIR", @"C:\hta");
            try
            {
                Assert.Equal(@"C:\hta\bin\x.exe", BrowserSpec.Expand(@"%HTA_TEST_DIR%\bin\x.exe"));
                Assert.Equal(@"%HTA_TEST_NOPE%\x.exe", BrowserSpec.Expand(@"%HTA_TEST_NOPE%\x.exe"));
                Assert.Equal(@"C:\plain\x.exe", BrowserSpec.Expand(@"C:\plain\x.exe"));
            }
            finally
            {
                Environment.SetEnvironmentVariable("HTA_TEST_DIR", null);
            }
        });

        Run("启动参数：调试端口、独立 profile、窗口尺寸、headless、url 收尾", () =>
        {
            var options = new LaunchOptions
            {
                Exe = "msedge.exe",
                Port = 9333,
                Profile = @"C:\tmp\profile",
                Headless = true,
                UserAgent = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/126.0.0.0",
                Url = "https://example.com",
                Width = 800,
                Height = 600,
            };

            var args = BrowserSpec.LaunchArgs(options);
            Assert.True(args.Contains("--remote-debugging-port=9333"), "要带调试端口");
            Assert.True(args.Contains(@"--user-data-dir=C:\tmp\profile"), "要带独立 profile");
            Assert.True(args.Contains("--window-size=800,600"), "要带窗口尺寸");
            Assert.True(args.Contains("--headless=new"), "headless=true 要加开关");
            Assert.True(args.Contains("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) Chrome/126.0.0.0"),
                "显式给 ua 要覆盖默认 UA（headless 默认 UA 会被 drivethelife 这类站点 403）");
            Assert.True(args.Contains("--no-first-run"), "不要首启向导");
            Assert.True(args.Contains("--remote-allow-origins=*"), "Chromium 111+ 的 ws 要放行 Origin");
            Assert.Equal("https://example.com", args[^1]);   // url 永远是最后一项

            var minimal = BrowserSpec.LaunchArgs(new LaunchOptions { Port = 0, Profile = "", Url = "" });
            Assert.True(minimal.Contains("--remote-debugging-port=0"), "端口 0 表示让浏览器自己挑");   // 0 = 让浏览器自己挑
            Assert.Equal("about:blank", minimal[^1]);
            Assert.False(minimal.Contains("--headless=new"), "默认不开无头");
            Assert.False(minimal.Any(a => a.StartsWith("--user-agent=", StringComparison.Ordinal)), "没给 ua 就别加覆盖");

            var tiny = BrowserSpec.LaunchArgs(new LaunchOptions { Width = 10, Height = 10 });
            Assert.True(tiny.Contains("--window-size=320,240"), "窗口尺寸有下限保护");          // 有下限保护
        });

        Run("浏览器包声明：launch 收 ua、download 收 selector 并会 HTTP 兜底", () =>
        {
            var pack = CapabilityPack.LoadFile(Path.Combine(RepoRoot(), "src", "Hta.Browser", "pack.json"));
            var launch = pack.Ops["launch"];
            Assert.True(launch.Params!.ContainsKey("ua"), "launch 要有 ua 覆盖参数（headless UA 会被站点 403）");
            Assert.True(launch.Params["ua"].Contains("403"), "ua 的说明要写清为什么要覆盖");

            var download = pack.Ops["download"];
            Assert.True(download.Params!.ContainsKey("selector"), "download 要能按 CSS 选择器点按钮");
            Assert.True(download.Params.ContainsKey("path"), "download 要能指定目录");
            Assert.True(download.Params.ContainsKey("limit"), "download 要能只取前 N 字节（大文件验证链路用）");
            Assert.True(download.Params["limit"].Contains("truncated"), "limit 的说明要提 truncated");
            Assert.True(download.Params.ContainsKey("wait"), "download 要能调「浏览器静默多久就转 HTTP」");
            Assert.True(download.Params["wait"].Contains("500"), "wait 的默认值 500 要写在说明里");
            Assert.True(download.Desc!.Contains("how"), "描述里要说明返回值里的 how（browser/http）");
            Assert.True(download.Desc.Contains("HTTP"), "描述里要说明浏览器不落盘时走 HTTP 兜底");
            Assert.True(download.Desc.Contains("file://"), "描述里要说明 file:// 页面走本地复制兜底");
            Assert.True(download.Params["url"].Contains("绕过浏览器"),
                "绝对 http(s) 的 url 要写明绕过浏览器直接取（扩展会劫持下载）");
            Assert.True(download.Params["url"].Contains("http"), "url 说明要限定是 http(s) 地址");

            var fill = pack.Ops["fill"];
            Assert.True(fill.Params!.ContainsKey("text"), "fill 的主参数是 text");
            Assert.True(fill.Params["text"].Contains("value"), "fill 的说明要提 value 也接受（和 select 一致）");
        });

        Run("浏览器填表：开焦点模拟，InsertText 不生效时退回直接赋值", () =>
        {
            var session = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Browser", "BrowserSession.cs"));
            Assert.True(session.Contains("Emulation.setFocusEmulationEnabled"),
                "握手要开焦点模拟，否则无头窗口里 Input.insertText 会静默丢字");
            Assert.True(session.Contains("Input.insertText"), "正常路径仍是 insertText");
            Assert.True(session.Contains("dispatchEvent(new Event('change'"),
                "兜底路径要发 change 事件，页面脚本才知道值变了");
            Assert.True(session.Contains("how = \"js\""), "兜底时 how 要标成 js，让调用方看得见走了哪条路");
        });

        Run("浏览器下载：安静窗口可配，兜底失败会回浏览器继续等", () =>
        {
            var session = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Browser", "BrowserSession.cs"));
            Assert.True(session.Contains("WaitForLandedAsync"),
                "等待逻辑要能跑两轮：先按安静窗口提前转 HTTP，取不到再回来等满 timeout");
            Assert.True(session.Contains("回到浏览器等到 timeout 为止"),
                "HTTP 直取失败（登录态 / POST 型下载）时必须回浏览器继续等，不能直接判死");
            Assert.True(session.Contains("Math.Clamp(quietMs, 200,"), "wait 的下界是 200 ms");
        });
        Run("浏览器下载：浏览器把文件写到用户默认目录时要搬回来，HTTP 取到后清掉重复副本", () =>
        {
            var session = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Browser", "BrowserSession.cs"));
            Assert.True(session.Contains("DefaultDownloadsFolder()"),
                "Edge 会忽略 Browser.setDownloadBehavior 的 downloadPath，要能找到用户默认下载目录");
            Assert.True(session.Contains("User Shell Folders"),
                "默认下载目录优先从注册表 Known Folder 读（用户可能改到 D:\\Downloads）");
            Assert.True(session.Contains("TryMoveInto"), "默认目录里稳定下来的文件要搬回调用方给的目录");
            Assert.True(session.Contains("CleanupAltCopies"), "HTTP 已经拿到成品时，默认目录里的同一份要清掉");
            Assert.True(session.Contains("SameBaseName"), "清理只认同名（去序号）文件，别碰用户自己的下载");
            Assert.True(session.Contains("未确认"), "Edge 的未完成文件叫「未确认 NNNN.crdownload」，要当临时文件看待");

            var pack = File.ReadAllText(Path.Combine(RepoRoot(), "src", "Hta.Browser", "pack.json"));
            Assert.True(pack.Contains("默认下载目录"),
                "download 的说明要讲清：浏览器写进用户默认目录时会被搬回 path");
        });
        Run("DevToolsActivePort 解析：第一行端口、非法与越界都算没读到", () =>
        {
            Assert.Equal(9333, BrowserSpec.PortFromFile("9333\n/devtools/browser/abc"));
            Assert.Equal(9222, BrowserSpec.PortFromFile(" 9222 "));
            Assert.Equal(null, BrowserSpec.PortFromFile(null));
            Assert.Equal(null, BrowserSpec.PortFromFile(""));
            Assert.Equal(null, BrowserSpec.PortFromFile("\n/devtools/browser/abc"));
            Assert.Equal(null, BrowserSpec.PortFromFile("0\n/devtools/browser/abc"));
            Assert.Equal(null, BrowserSpec.PortFromFile("70000"));
            Assert.Equal(null, BrowserSpec.PortFromFile("abc"));
        });

        Run("ref 编号：e12 / E3 / 7 / #9 都认，越界与垃圾返回 null", () =>
        {
            Assert.Equal("e1", BrowserSpec.RefName(1));
            Assert.Equal("e42", BrowserSpec.RefName(42));

            Assert.Equal(12, BrowserSpec.ParseRef("e12"));
            Assert.Equal(3, BrowserSpec.ParseRef(" E3 "));
            Assert.Equal(7, BrowserSpec.ParseRef("7"));
            Assert.Equal(9, BrowserSpec.ParseRef("#9"));

            Assert.Equal(null, BrowserSpec.ParseRef(null));
            Assert.Equal(null, BrowserSpec.ParseRef(""));
            Assert.Equal(null, BrowserSpec.ParseRef("e"));
            Assert.Equal(null, BrowserSpec.ParseRef("0"));
            Assert.Equal(null, BrowserSpec.ParseRef("-1"));
            Assert.Equal(null, BrowserSpec.ParseRef("e7x"));
            Assert.Equal(null, BrowserSpec.ParseRef("e#7"));
        });

        Run("AX 树拍平：丢噪音/无名字/ignored/无 backend，ref 连续，值取 properties", () =>
        {
            var tree = Json("""
            {"nodes":[
              {"role":{"value":"button"},"name":{"value":"  提交 \n 订单 "},"backendDOMNodeId":11},
              {"role":{"value":"generic"},"name":{"value":"容器"},"backendDOMNodeId":12},
              {"role":{"value":"textbox"},"name":{"value":""},"backendDOMNodeId":13,
               "properties":[{"name":"value","value":{"value":"abc"}}]},
              {"role":{"value":"link"},"name":{"value":"帮助"}},
              {"role":{"value":"StaticText"},"name":{"value":"在噪音里"},"backendDOMNodeId":14},
              {"ignored":true,"role":{"value":"button"},"name":{"value":"隐藏的"},"backendDOMNodeId":15},
              {"role":{"value":"button"},"name":{"value":"无名按钮"},"backendDOMNodeId":16}
            ]}
            """);

            var nodes = BrowserSpec.Flatten(tree);
            Assert.Equal(3, nodes.Count);

            Assert.Equal("e1", nodes[0].Ref);
            Assert.Equal("button", nodes[0].Role);
            Assert.Equal("提交 订单", nodes[0].Name);
            Assert.Equal(11, nodes[0].BackendId);

            Assert.Equal("textbox", nodes[1].Role);   // 没名字但属于 AlwaysKeep
            Assert.Equal("", nodes[1].Name);
            Assert.Equal("abc", nodes[1].Value);

            Assert.Equal("e3", nodes[2].Ref);
            Assert.Equal("无名按钮", nodes[2].Name);

            Assert.Equal(1, BrowserSpec.Flatten(tree, max: 1).Count);
            Assert.Equal(3, BrowserSpec.Flatten(tree, max: -5).Count);   // 非法上限退回默认值
            Assert.Equal(0, BrowserSpec.Flatten(Json("[]")).Count);
            Assert.Equal(0, BrowserSpec.Flatten(Json("\"nope\"")).Count);
        });

        Run("快照文本压缩：折叠空白、超长截断到 120 字", () =>
        {
            Assert.Equal("a b c", BrowserSpec.Collapse("a  b\r\n\tc "));
            Assert.Equal("", BrowserSpec.Collapse("   "));

            var longText = new string('x', 300);
            var collapsed = BrowserSpec.Collapse(longText);
            Assert.Equal(120, collapsed.Length);
            Assert.True(collapsed.EndsWith("..."), "截断后应以 ... 结尾");
        });

        Run("页面 target 选择：只要 page 且带 ws 地址，优先 url 匹配的那一个", () =>
        {
            var targets = Json("""
            [
              {"type":"other","webSocketDebuggerUrl":"ws://other"},
              {"type":"page","url":"about:blank","webSocketDebuggerUrl":"ws://1"},
              {"type":"page","url":"https://example.com","webSocketDebuggerUrl":"ws://2"},
              {"type":"page","url":"https://example.com"}
            ]
            """);

            Assert.Equal("ws://2", BrowserSpec.PickPageTarget(targets, "https://example.com"));
            Assert.Equal("ws://1", BrowserSpec.PickPageTarget(targets));       // 没有偏好就取第一个可用的
            Assert.Equal(null, BrowserSpec.PickPageTarget(Json("[]")));
            Assert.Equal(null, BrowserSpec.PickPageTarget(Json("{}")));
            Assert.Equal(null, BrowserSpec.PickPageTarget(Json("""[{"type":"page","url":"about:blank"}]""")));
        });
        Run("页面列表：只留 page、标出活动页", () =>
        {
            var targets = Json("""
            [
              {"id":"A1","type":"page","url":"https://a.com","title":"A"},
              {"id":"B2","type":"page","url":"https://b.com","title":"B"},
              {"id":"X9","type":"other","url":"https://x.com","title":"X"},
              {"type":"page","url":"https://c.com","title":"没有 id"}
            ]
            """);

            var pages = BrowserSpec.DescribePages(targets, "B2");
            Assert.Equal(2, pages.Count);
            Assert.Equal("A1", pages[0].Id);
            Assert.False(pages[0].Active, "A1 不是活动页");
            Assert.True(pages[1].Active, "B2 应标成活动页");
            Assert.Equal("B", pages[1].Title);
            Assert.Equal(0, BrowserSpec.DescribePages(Json("[]")).Count);
            Assert.Equal(0, BrowserSpec.DescribePages(Json("{}")).Count);
        });

        Run("选页：序号（从 1 起）/ id 前缀 / 地址或标题片段，缺失、越界、多命中都要报清楚", () =>
        {
            var pages = new[]
            {
                new BrowserSpec.PageTarget("AAA111", "https://a.com/list", "列表", false),
                new BrowserSpec.PageTarget("BBB222", "https://a.com/detail", "详情", true),
                new BrowserSpec.PageTarget("CCC333", "https://b.com/x", "详情", false),
            };

            // 不给页码就落到"活动页"（列表里 B 标着 active），不是第一个
            Assert.Equal(1, BrowserSpec.ChoosePage(pages, null));
            Assert.Equal(0, BrowserSpec.ChoosePage(pages, "1"));
            Assert.Equal(0, BrowserSpec.ChoosePage(pages, "#1"));
            Assert.Equal(2, BrowserSpec.ChoosePage(pages, "3"));
            Assert.Equal(1, BrowserSpec.ChoosePage(pages, "BBB"));
            Assert.Equal(0, BrowserSpec.ChoosePage(pages, "aaa111"));
            Assert.Equal(1, BrowserSpec.ChoosePage(pages, "detail"));
            Assert.Equal(0, BrowserSpec.ChoosePage(pages, "列表"));

            var ambiguous = Assert.Throws<OpException>(() => BrowserSpec.ChoosePage(pages, "详情"));
            Assert.Contains("匹配到", ambiguous.Message);

            var missing = Assert.Throws<OpException>(() => BrowserSpec.ChoosePage(pages, "没有这个"));
            Assert.Contains("没有匹配", missing.Message);

            var range = Assert.Throws<OpException>(() => BrowserSpec.ChoosePage(pages, "9"));
            Assert.Contains("越界", range.Message);

            var empty = Assert.Throws<OpException>(() => BrowserSpec.ChoosePage(Array.Empty<BrowserSpec.PageTarget>(), null));
            Assert.Contains("没有任何页面", empty.Message);
        });

        Run("调试端点规范化：空→9222、纯端口补主机、非法端口/协议拒绝", () =>
        {
            Assert.Equal("http://127.0.0.1:9222", BrowserSpec.NormalizeEndpoint(null));
            Assert.Equal("http://127.0.0.1:9222", BrowserSpec.NormalizeEndpoint("  "));
            Assert.Equal("http://127.0.0.1:9333", BrowserSpec.NormalizeEndpoint("9333"));
            Assert.Equal("http://127.0.0.1:9222", BrowserSpec.NormalizeEndpoint("http://127.0.0.1:9222/"));
            Assert.Equal("http://localhost:9222", BrowserSpec.NormalizeEndpoint("localhost:9222"));

            var port = Assert.Throws<OpException>(() => BrowserSpec.NormalizeEndpoint("70000"));
            Assert.Contains("不合法", port.Message);

            var scheme = Assert.Throws<OpException>(() => BrowserSpec.NormalizeEndpoint("ftp://x"));
            Assert.Contains("http", scheme.Message);
        });

        Run("返回值截断：超长保留前缀并标出总字数", () =>
        {
            Assert.Equal("", BrowserSpec.Truncate(null, 10));
            Assert.Equal("abc", BrowserSpec.Truncate("abc", 10));
            Assert.Equal("abc", BrowserSpec.Truncate("abc", 0));

            var cut = BrowserSpec.Truncate(new string('x', 30), 10);
            Assert.True(cut.StartsWith("xxxxxxxxxx", StringComparison.Ordinal), "保留前 10 字");
            Assert.Contains("共 30 字", cut);
        });

        Run("上传文件清单：字符串（分号分隔）与数组都认，空值丢弃", () =>
        {
            Assert.Equal("C:/data/a.csv", BrowserSpec.FileList(Json("\"C:/data/a.csv\""))[0]);
            var two = BrowserSpec.FileList(Json("\"C:/a.csv; D:/b.csv\""));
            Assert.Equal(2, two.Count);
            Assert.Equal("D:/b.csv", two[1]);
            Assert.Equal(2, BrowserSpec.FileList(Json("[\"C:/a.csv\",\"D:/b.csv\"]")).Count);
            Assert.Equal(0, BrowserSpec.FileList(Json("[\"  \",\"\"]")).Count);
            Assert.Equal(0, BrowserSpec.FileList(Json("42")).Count);
            Assert.Equal(0, BrowserSpec.FileList(null).Count);
        });
    }

    // ---------- MCP 服务端 ----------

    private static McpServer NewMcpServer() => new(
        new[]
        {
            new McpTool("echo", "把 text 原样回显", new JsonObject { ["type"] = "object" }, args =>
                McpToolResult.Json(new { got = args.TryGetProperty("text", out var text) ? text.GetString() : null })),
            new McpTool("boom", "总是失败", new JsonObject { ["type"] = "object" }, _ => McpToolResult.Fail("故意失败")),
            new McpTool("crash", "抛异常", new JsonObject { ["type"] = "object" }, _ => throw new OpException("参数不对")),
        },
        "hta",
        "0.1.0",
        "先调 hta_apps");

    private static JsonElement McpCall(McpServer server, string line)
    {
        var reply = server.HandleLine(line) ?? throw new Exception("应该有回包，实际是 null");
        using var document = JsonDocument.Parse(reply);
        return document.RootElement.Clone();
    }

    private static void McpTests()
    {
        var server = NewMcpServer();

        Run("MCP：initialize 回协议版本、工具能力与说明", () =>
        {
            var reply = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"initialize\",\"params\":{}}");
            var result = reply.GetProperty("result");
            Assert.Equal(McpServer.ProtocolVersion, result.GetProperty("protocolVersion").GetString()!);
            Assert.False(result.GetProperty("capabilities").GetProperty("tools").GetProperty("listChanged").GetBoolean(), "工具列表是固定的，不该声明会变");
            Assert.Equal("hta", result.GetProperty("serverInfo").GetProperty("name").GetString()!);
            Assert.False(string.IsNullOrWhiteSpace(result.GetProperty("instructions").GetString()!), "要有给模型的引导说明");
            Assert.Equal(1, reply.GetProperty("id").GetInt32());
        });

        Run("MCP：tools/list 给出名字、说明与入参 schema", () =>
        {
            var reply = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":2,\"method\":\"tools/list\"}");
            var tools = reply.GetProperty("result").GetProperty("tools");
            Assert.Equal(3, tools.GetArrayLength());
            Assert.Equal("echo", tools[0].GetProperty("name").GetString()!);
            Assert.Equal("object", tools[0].GetProperty("inputSchema").GetProperty("type").GetString()!);
            Assert.False(string.IsNullOrWhiteSpace(tools[1].GetProperty("description").GetString()!), "每个工具都要有给人看的说明");
        });

        Run("MCP：tools/call 回 content 文本，中文不转义", () =>
        {
            var line = "{\"jsonrpc\":\"2.0\",\"id\":3,\"method\":\"tools/call\",\"params\":{\"name\":\"echo\",\"arguments\":{\"text\":\"你好\"}}}";
            var reply = server.HandleLine(line)!;
            Assert.Contains("你好", reply);          // 中文按原样写出去，不变成 \uXXXX
            var result = McpCall(server, line).GetProperty("result");
            Assert.False(result.GetProperty("isError").GetBoolean(), "成功调用不该标成错误");
            Assert.Contains("你好", result.GetProperty("content")[0].GetProperty("text").GetString()!);
        });

        Run("MCP：工具报错与抛异常都回 isError，不让连接断", () =>
        {
            var failed = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":4,\"method\":\"tools/call\",\"params\":{\"name\":\"boom\",\"arguments\":{}}}")
                .GetProperty("result");
            Assert.True(failed.GetProperty("isError").GetBoolean(), "工具主动报错要标 isError");
            Assert.Contains("故意失败", failed.GetProperty("content")[0].GetProperty("text").GetString()!);

            var crashed = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":5,\"method\":\"tools/call\",\"params\":{\"name\":\"crash\",\"arguments\":{}}}")
                .GetProperty("result");
            Assert.True(crashed.GetProperty("isError").GetBoolean(), "工具抛异常也转成 isError");
            Assert.Contains("参数不对", crashed.GetProperty("content")[0].GetProperty("text").GetString()!);
        });

        Run("MCP：未知方法/坏 JSON/通知/批量请求都有规矩", () =>
        {
            var unknown = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":6,\"method\":\"nope\"}");
            Assert.Equal(-32601, unknown.GetProperty("error").GetProperty("code").GetInt32());

            var broken = McpCall(server, "{不是 JSON");
            Assert.Equal(-32700, broken.GetProperty("error").GetProperty("code").GetInt32());

            var batch = McpCall(server, "[{\"jsonrpc\":\"2.0\",\"id\":7,\"method\":\"ping\"}]");
            Assert.Equal(-32600, batch.GetProperty("error").GetProperty("code").GetInt32());

            Assert.True(server.HandleLine("{\"jsonrpc\":\"2.0\",\"method\":\"notifications/initialized\"}") is null, "通知不该回包");
            Assert.True(server.HandleLine("   ") is null, "空行直接跳过");

            var missTool = McpCall(server, "{\"jsonrpc\":\"2.0\",\"id\":8,\"method\":\"tools/call\",\"params\":{\"name\":\"没有这个\"}}");
            Assert.Equal(-32602, missTool.GetProperty("error").GetProperty("code").GetInt32());
            Assert.Contains("未知工具", missTool.GetProperty("error").GetProperty("message").GetString()!);
        });
    }


}

internal static class Assert
{
    public static void True(bool condition, string message)
    {
        if (!condition) throw new Exception(message);
    }

    public static void False(bool condition, string message) => True(!condition, message);

    public static void Equal<T>(T expected, T actual)
    {
        if (!EqualityComparer<T>.Default.Equals(expected, actual))
            throw new Exception($"期望 {Format(expected)}，实际 {Format(actual)}");
    }

    public static void Contains(string needle, string haystack)
    {
        if (!haystack.Contains(needle, StringComparison.Ordinal))
            throw new Exception($"没找到「{needle}」，实际是「{haystack}」");
    }

    public static TException Throws<TException>(Action action) where TException : Exception
    {
        try
        {
            action();
        }
        catch (TException ex)
        {
            return ex;
        }
        catch (Exception ex)
        {
            throw new Exception($"期望 {typeof(TException).Name}，实际 {ex.GetType().Name}: {ex.Message}");
        }

        throw new Exception($"期望 {typeof(TException).Name}，但没有抛异常");
    }

    private static string Format<T>(T value) => value switch
    {
        null => "null",
        string s => $"\"{s}\"",
        _ => value.ToString() ?? "null",
    };


}
