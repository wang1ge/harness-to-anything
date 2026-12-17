using System.Diagnostics;
using System.Runtime.InteropServices;
using Hta.Core;
using Microsoft.Win32;

namespace Hta.Ppt;

/// <summary>
/// PowerPoint 适配器（L0：COM）。和 Excel/Word 一条路子：先 ROT 找活实例，找不到再起进程、
/// 等它登记进 ROT；文稿操作走 Presentations / Slides / Shapes 这一套，不碰像素。
/// </summary>
public sealed class PptAdapter : IAppAdapter
{
    public const string ProgId = "PowerPoint.Application";
    private const string ProcessName = "POWERPNT";

    private object? _app;
    private object? _pres;
    private bool _created;

    /// <summary>
    /// 当前这份演示文稿是不是本次运行打开的（我们拉起的实例里的、或我们用 Open 打开的）。
    /// 用户本来就开着的文稿只附着、收尾不关——和 Word 的 _docOurs、Excel 的 _openedBooks 一个道理。
    /// </summary>
    private bool _presOurs;

    private int? _launchedPid;
    private int _attachBudgetMs = 45_000;

    public string Name => "ppt";
    public CapabilityPack Pack { get; }
    public string Layer => "L0";

    static PptAdapter() => Com.Trace = message => TraceLine(message);

    public PptAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
        if (int.TryParse(Environment.GetEnvironmentVariable("HTA_ATTACH_MS"), out var ms) && ms > 0)
        {
            _attachBudgetMs = Math.Min(ms, 120_000);
        }
    }

    private static string LoadPackJson()
    {
        using var stream = typeof(PptAdapter).Assembly.GetManifestResourceStream("Hta.Ppt.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Ppt.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    private static void TraceLine(string message)
    {
        try
        {
            Console.Error.WriteLine($"[{DateTime.Now:HH:mm:ss.fff}] {message}");
        }
        catch
        {
            // 关掉控制台/管道断了的时候别把业务弄挂
        }
    }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        return Task.FromResult(Guarded(op, () => op switch
        {
            "open" => Open(args),
            "info" => Info(),
            "read" => Read(args),
            "add_slide" => AddSlide(args),
            "delete_slide" => DeleteSlide(args),
            "fill" => Fill(args),
            "export" => Export(args),
            "save" => Save(args),
            _ => throw new OpException($"ppt 适配器没有 op {op}"),
        }));
    }

    private OpOutcome Guarded(string op, Func<OpOutcome> run)
    {
        try
        {
            // 和 Word 一样：刚登记进 ROT 的实例还在忙初始化，头几百毫秒会弹 RPC_E_CALL_REJECTED。
            return Retry(run, 30_000);
        }
        catch (Exception ex) when (ComErrors.IsStale(ComErrors.Unwrap(ex)))
        {
            // PowerPoint 关掉最后一份文稿会自己退出；守护进程手里的 RCW 就成了"分离对象"，
            // 之后每个 op 都在几毫秒内失败。丢掉缓存重新附着（没有就拉起）一次再跑。
            TraceLine($"ppt.{op} 时连接断了（{ComErrors.Unwrap(ex).Message.Trim()}），丢掉缓存重连一次");
            DropConnection();
            try
            {
                return Retry(run, 30_000);
            }
            catch (Exception ex2) when (ComErrors.IsStale(ComErrors.Unwrap(ex2)))
            {
                throw new OpException(
                    $"ppt.{op} 时 PowerPoint 连接断了，重连后仍然失败。多半是 PowerPoint 进程正在崩溃——" +
                    "看一眼系统里有没有挂住的 POWERPNT.EXE（或没关的弹窗），处理掉再重试。", ex2);
            }
        }
        catch (OpException)
        {
            throw;
        }
        catch (COMException ex)
        {
            throw new OpException($"ppt.{op} 失败：{OpEngine.Describe(ex)}");
        }
        catch (InvalidCastException ex)
        {
            throw new OpException($"ppt.{op} 失败（类型不匹配）：{ex.Message}");
        }
    }

    /// <summary>丢掉缓存的 PowerPoint RCW 和文稿；下次 App() 会重新附着/拉起。</summary>
    private void DropConnection()
    {
        _created = false;
        _launchedPid = null;
        _presOurs = false;
        if (_pres is not null)
        {
            try { Marshal.ReleaseComObject(_pres); } catch { }
            _pres = null;
        }

        if (_app is not null)
        {
            var app = _app;
            _app = null;
            try { Marshal.ReleaseComObject(app); } catch { }
        }
    }

    // ---------------- 连接 ----------------

    private object App()
    {
        if (_app is not null) return _app;

        if (Integrity.IsLow())
        {
            throw new OpException("当前进程是低完整性：PowerPoint 无法创建临时文件。"
                                  + "请用 scripts\\hta.cmd 在普通 PowerShell 里运行（Medium）。");
        }

        var active = Com.TryGetActive(ProgId, quiet: true);
        if (active is not null)
        {
            TraceLine("复用已在运行的 PowerPoint（ROT 命中）");
            _app = active;
            _created = false;
            QuietDialogs(_app);
            return _app;
        }

        // 有进程但 ROT 没命中：多半是停在启动画面/对话框上。给它 5 秒，别急着重开第二个实例。
        if (Process.GetProcessesByName(ProcessName).Length > 0)
        {
            TraceLine("检测到 PowerPoint 进程，但 ROT 未命中；先等 5 s，避免重复拉起");
            var grace = Environment.TickCount64 + 5_000;
            while (Environment.TickCount64 < grace)
            {
                Thread.Sleep(200);
                var again = Com.TryGetActive(ProgId, quiet: true);
                if (again is not null)
                {
                    TraceLine("等到了：复用已在运行的 PowerPoint");
                    _app = again;
                    _created = false;
                    QuietDialogs(_app);
                    return _app;
                }
            }

            throw new OpException("检测到 PowerPoint 已在运行，但它没有登记进 ROT（可能停在启动画面或对话框上）。"
                                  + "请先手动关掉多余的 PowerPoint 窗口，或打开任意文稿后再试。");
        }

        var pidsBefore = Pids(ProcessName);
        var exe = LocatePowerPointExe();
        if (exe is null)
        {
            throw new OpException("找不到 POWERPNT.EXE，请确认装了 PowerPoint（或先手动打开一次）");
        }

        TraceLine($"PowerPoint 没在跑，拉起 {exe}");
        using (var spawned = Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
        {
            spawned?.Dispose();
        }

        var pid = FirstNewPid(pidsBefore, ProcessName);
        _launchedPid = pid;
        _created = true;
        TraceLine($"这次拉起的 PowerPoint pid={pid?.ToString() ?? "?"}，等它登记进 ROT（最多 {_attachBudgetMs} ms）");

        var watch = Stopwatch.StartNew();
        var deadline = Environment.TickCount64 + _attachBudgetMs;
        while (Environment.TickCount64 < deadline)
        {
            Thread.Sleep(150);

            // 上次 PowerPoint 被过早退出时，它会弹「上次启动失败，是否安全模式启动」。
            // 这个框不点掉永远等不到 ROT；语义明确，直接选「否」（正常启动）。
            var dialog = pid is null ? null : Com.DialogText(pid.Value);
            if (dialog is not null)
            {
                if (dialog.Contains("安全模式") || dialog.Contains("Safe Mode", StringComparison.OrdinalIgnoreCase))
                {
                    TraceLine($"PowerPoint 弹了「安全模式」提示，自动选「否」：{dialog}");
                    Com.ClickDialogButton(pid!.Value, "否", "No");
                    Thread.Sleep(300);
                    continue;
                }

                // 加载项（本机是 msofficeplus）崩溃后 PowerPoint 会弹
                // 「…加载项出现问题…是否要立即禁用它?」，选「是」禁用，后续就不会再弹。
                if (dialog.Contains("加载项") && (dialog.Contains("禁用") || dialog.Contains("disable", StringComparison.OrdinalIgnoreCase)))
                {
                    TraceLine($"PowerPoint 提示加载项出错，自动选「是」（禁用）：{dialog}");
                    Com.ClickDialogButton(pid!.Value, "是", "Yes", "Y");
                    Thread.Sleep(500);
                    continue;
                }

                throw new OpException($"PowerPoint 启动后被对话框挡住：{dialog}");
            }

            var target = Com.TryGetActive(ProgId, quiet: true);
            if (target is not null)
            {
                _app = target;
                Retry(() => Com.Prop(target, "Version"), 20_000);
                QuietDialogs(target);
                TraceLine($"ROT 命中，附着成功（{watch.ElapsedMilliseconds} ms）");
                return _app;
            }
        }

        throw new OpException($"等了 {_attachBudgetMs} ms 也没等到 PowerPoint 登记进 ROT；可能被对话框或「受保护的视图」挡住了。"
                              + "手动点掉提示后重试。");
    }

    private static void QuietDialogs(object app)
    {
        try { Com.Set(app, "DisplayAlerts", 1); } catch { /* 有的版本不认，忽略 */ }
        try { Com.Set(app, "Visible", -1); } catch { /* 已经是可见的 */ }
    }

    // ---------------- op 实现 ----------------

    private OpOutcome Open(Args args)
    {
        var path = Path.GetFullPath(args.StrReq("path"));
        var create = args.Bool("create");
        var overwrite = args.Bool("overwrite");

        // template：用户自己的模板（放在 Templates.Dir 里，按名字取），先落成一份实体文件再打开。
        // 模板即「新建」的一种，所以 create 自动为 true；目标已存在时必须显式 overwrite。
        string? templatePath = null;
        if (args.Str("template") is { Length: > 0 } template)
        {
            templatePath = Templates.Resolve(template, "ppt");
            create = true;
            if (File.Exists(path) && !overwrite)
                throw new OpException($"目标已存在：{path}（要用模板覆盖请加 overwrite=true）");
        }

        var app = App();
        var existing = FindOpen(app, path);

        if (create && overwrite && File.Exists(path))
        {
            if (existing is not null)
            {
                try { Call(existing, "Close", 0); } catch (Exception ex) { TraceLine($"关闭旧文稿失败：{ex.Message}"); }
                try { Marshal.ReleaseComObject(existing); } catch { }
                existing = null;
            }

            File.Delete(path);
        }

        if (templatePath is not null)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.Copy(templatePath, path, overwrite: true);
        }
        else if (create && !File.Exists(path))
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllBytes(path, BlankPptx());
        }

        if (!File.Exists(path))
        {
            throw new OpException($"文件不存在：{path}（要新建请加 create=true）");
        }

        if (existing is not null)
        {
            _pres = existing;
            // 我们自己拉起的 PowerPoint 里的文稿就是这次开的；用户原有的实例只附着。
            _presOurs = _created;
            return OpOutcome.Of(new { pres = Com.Text(Com.Prop(_pres, "Name")), path, opened = "attached" },
                diff: $"附着已打开的演示文稿 {Path.GetFileName(path)}");
        }

        // Presentations.Open(FileName, ReadOnly, Untitled, WithWindow)
        _pres = Call(Com.Prop(app, "Presentations")!, "Open", 4, path, 0, 0, -1);
        _presOurs = true;
        var name = Com.Text(Com.Prop(_pres, "Name")) ?? Path.GetFileName(path);
        var opened = templatePath is not null ? "template" : overwrite ? "recreated" : "open";
        return OpOutcome.Of(
            new { pres = name, path, opened, template = templatePath is null ? null : Path.GetFileName(templatePath) },
            diff: templatePath is null ? $"打开演示文稿 {name}" : $"按模板 {Path.GetFileName(templatePath)} 新建演示文稿 {name}");
    }

    private OpOutcome Info()
    {
        var pres = Pres();
        var setup = Com.Prop(pres, "PageSetup")!;
        return OpOutcome.Of(new
        {
            pres = Com.Text(Com.Prop(pres, "Name")),
            path = Com.Text(Com.Prop(pres, "FullName")),
            slides = Com.Int(Com.Prop(Com.Prop(pres, "Slides")!, "Count")),
            width = Com.Int(Com.Prop(setup, "SlideWidth")),
            height = Com.Int(Com.Prop(setup, "SlideHeight")),
        });
    }

    private OpOutcome Read(Args args)
    {
        var pres = Pres();
        var only = args.Int("slide", 0);
        var slides = Com.Prop(pres, "Slides")!;
        var count = Com.Int(Com.Prop(slides, "Count"));
        var pages = new List<object>();
        for (var i = 1; i <= count; i++)
        {
            if (only > 0 && i != only) continue;
            object? slide = null;
            try
            {
                slide = Call(slides, "Item", 1, i);
                pages.Add(new { slide = i, shapes = ReadShapes(slide!) });
            }
            finally
            {
                if (slide is not null) { try { Marshal.ReleaseComObject(slide); } catch { } }
            }
        }

        return OpOutcome.Of(new { slides = count, pages });
    }

    private static List<object> ReadShapes(object slide)
    {
        var result = new List<object>();
        var shapes = Com.Prop(slide, "Shapes")!;
        var count = Com.Int(Com.Prop(shapes, "Count"));
        for (var i = 1; i <= count; i++)
        {
            object? shape = null;
            try
            {
                shape = Call(shapes, "Item", 1, i);
                if (Com.Bool(Com.Prop(shape!, "HasTextFrame")) != true) continue;
                var frame = Com.Prop(shape!, "TextFrame");
                if (frame is null || Com.Bool(Com.Prop(frame, "HasText")) != true) continue;
                var text = Com.Text(Com.Prop(Com.Prop(frame, "TextRange")!, "Text")) ?? "";
                if (text.Trim().Length == 0) continue;
                result.Add(new { name = Com.Text(Com.Prop(shape!, "Name")), text });
            }
            finally
            {
                if (shape is not null) { try { Marshal.ReleaseComObject(shape); } catch { } }
            }
        }

        return result;
    }

    private OpOutcome AddSlide(Args args)
    {
        var pres = Pres();
        var slides = Com.Prop(pres, "Slides")!;
        var count = Com.Int(Com.Prop(slides, "Count"));
        var index = args.Int("index", 0);
        if (index <= 0 || index > count + 1) index = count + 1;

        var layout = (args.Str("layout") ?? "title_content").Trim().ToLowerInvariant() switch
        {
            "title" => 1,       // ppLayoutTitle
            "blank" => 12,      // ppLayoutBlank
            _ => 2,             // ppLayoutText：标题 + 正文
        };

        var slide = Call(slides, "Add", 2, index, layout);
        var title = args.Str("title");
        var body = args.Str("body");
        if (!string.IsNullOrEmpty(title)) SetTextOfPlaceholder(slide!, 1, title, out _);
        if (!string.IsNullOrEmpty(body)) SetTextOfPlaceholder(slide!, 2, body, out _);

        return OpOutcome.Of(new { slide = index, total = Com.Int(Com.Prop(slides, "Count")) },
            diff: $"新增第 {index} 页{(title is null ? "" : $"：{title}")}");
    }

    private OpOutcome DeleteSlide(Args args)
    {
        var pres = Pres();
        var slides = Com.Prop(pres, "Slides")!;
        var count = Com.Int(Com.Prop(slides, "Count"));
        var index = args.Int("index");
        if (index < 1 || index > count)
        {
            throw new OpException($"页号 {index} 超出范围（当前 {count} 页）");
        }

        object? slide = null;
        try
        {
            slide = Call(slides, "Item", 1, index);
            Call(slide!, "Delete", 0);
        }
        finally
        {
            if (slide is not null) { try { Marshal.ReleaseComObject(slide); } catch { } }
        }

        return OpOutcome.Of(new { deleted = index, total = Com.Int(Com.Prop(slides, "Count")) },
            diff: $"删除第 {index} 页");
    }

    private OpOutcome Fill(Args args)
    {
        var pres = Pres();
        var slides = Com.Prop(pres, "Slides")!;
        var count = Com.Int(Com.Prop(slides, "Count"));
        var slideNo = args.Int("slide");
        if (slideNo < 1 || slideNo > count)
        {
            throw new OpException($"页号 {slideNo} 超出范围（当前 {count} 页）");
        }

        var text = args.StrReq("text");
        var which = args.Int("placeholder", 1);
        object? slide = null;
        try
        {
            slide = Call(slides, "Item", 1, slideNo);
            var applied = SetTextOfPlaceholder(slide!, which, text, out var via);
            return OpOutcome.Of(new { slide = slideNo, placeholder = which, applied, via },
                diff: $"第 {slideNo} 页第 {which} 个占位符写入 {text.Length} 字");
        }
        finally
        {
            if (slide is not null) { try { Marshal.ReleaseComObject(slide); } catch { } }
        }
    }

    /// <summary>
    /// 把文字写进第 which 个占位符；没有占位符就新建一个文本框。
    /// 返回是否写进去了，via 说明走的是哪条路（placeholder / textbox）——空白版式没有占位符
    /// 时 applied 也是 true，只是 via=textbox，别把"新建文本框"当成"没写"。
    /// </summary>
    private static bool SetTextOfPlaceholder(object slide, int which, string text, out string via)
    {
        var shapes = Com.Prop(slide, "Shapes")!;
        var placeholders = Com.Prop(shapes, "Placeholders");
        var count = placeholders is null ? 0 : Com.Int(Com.Prop(placeholders, "Count"));
        if (which >= 1 && which <= count)
        {
            object? shape = null;
            try
            {
                shape = Call(placeholders!, "Item", 1, which);
                var frame = Com.Prop(shape!, "TextFrame");
                if (frame is not null)
                {
                    var area = Com.Prop(frame, "TextRange");
                    if (area is not null)
                    {
                        Com.Set(area, "Text", text);
                        via = "placeholder";
                        return true;
                    }
                }
            }
            finally
            {
                if (shape is not null) { try { Marshal.ReleaseComObject(shape); } catch { } }
            }
        }

        // 没有占位符（空白版式）：新建一个文本框，位置给个稳妥的默认值
        var box = Call(shapes, "AddTextbox", 5, 1, 60, 120, 800, 100);
        var tf = Com.Prop(box!, "TextFrame");
        Com.Set(Com.Prop(tf!, "TextRange")!, "Text", text);
        via = "textbox";
        return true;
    }

    private OpOutcome Export(Args args)
    {
        var path = Path.GetFullPath(args.StrReq("out"));
        if (!path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) path += ".pdf";
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var pres = Pres();

        // PowerPoint 的 PDF 导出这条路在不同版本上签名不一样（ExportAsFixedFormat 文档是 16 参、
        // 实测 16/11 参都报 DISP_E_TYPEMISMATCH；SaveCopyAs/SaveAs 文档是 3 参）。按成功率从高到低试，
        // 哪个先成功就用哪个；每次失败只记日志，不改变演示文稿的当前保存路径（SaveAs 只在最后兜底）。
        var attempts = new List<(string Member, object?[] Args)>
        {
            ("ExportAsFixedFormat", Pad(path, 16, 7)),
            ("ExportAsFixedFormat", Pad(path, 16, -1)),
            ("SaveCopyAs", new object?[] { path, 32, 0 }),
            ("SaveCopyAs", new object?[] { path, 32 }),
            ("SaveAs", new object?[] { path, 32, 0 }),
        };

        var failures = new List<string>();
        foreach (var (member, argv) in attempts)
        {
            try
            {
                Com.Run(pres, member, argv);
                if (!File.Exists(path))
                {
                    failures.Add($"{member}({argv.Length}): 调用成功但没生成文件");
                    continue;
                }

                var size = new FileInfo(path).Length;
                if (failures.Count > 0) TraceLine($"导出 PDF 用 {member}({argv.Length}) 成功；先失败的是：{string.Join("；", failures)}");
                return OpOutcome.Of(new { path, bytes = size, method = $"{member}/{argv.Length}" },
                    diff: $"导出 PDF {Path.GetFileName(path)}（{size} 字节）");
            }
            catch (Exception ex)
            {
                failures.Add($"{member}({argv.Length}): {OpEngine.Describe(ex)}");
            }
        }

        throw new OpException("导出 PDF 全部尝试失败：" + string.Join("；", failures));
    }

    /// <summary>构造 [path, PDF类型, Missing...]，可把某个位置替换成 null（Nothing）。</summary>
    private static object?[] Pad(string path, int total, int nullAt)
    {
        var argv = new object?[total];
        argv[0] = path;
        argv[1] = 2; // ppFixedFormatTypePDF / ppSaveAsPDF
        for (var i = 2; i < total; i++) argv[i] = i == nullAt ? null : Type.Missing;
        return argv;
    }

    private OpOutcome Save(Args args)
    {
        var pres = Pres();
        var path = args.Str("path");
        if (!string.IsNullOrWhiteSpace(path))
        {
            var full = Path.GetFullPath(path!);
            var dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            // 用 SaveAs 而不是 SaveCopyAs：save{path} 之后的 info 和后续 op 都应该落在新文件上，和 Word 一致。
            // 第二参 24 = ppSaveAsOpenXMLPresentation（.pptx）；32 是 ppSaveAsPDF，写成 32 会存出
            // 一个名字叫 .pptx 的 PDF（甚至被 PowerPoint 改名为 .pptx.pdf）。第三参 EmbedTrueTypeFonts
            // 留给缺省——PowerPoint 的 SaveAs 各版本签名差异大，只传确定的两参（参考 PDF 导出那段的教训）。
            Call(pres, "SaveAs", 2, full, 24);
            return OpOutcome.Of(new { pres = Com.Text(Com.Prop(pres, "Name")), path = full, saved = true },
                diff: $"另存为 {Path.GetFileName(full)}");
        }

        Call(pres, "Save", 0);
        return OpOutcome.Of(new { pres = Com.Text(Com.Prop(pres, "Name")), saved = true }, diff: "保存演示文稿");
    }

    // ---------------- 生命周期 ----------------

    public void Prewarm()
    {
        try
        {
            if (Process.GetProcessesByName(ProcessName).Length > 0) return;
            var exe = LocatePowerPointExe();
            if (exe is null)
            {
                TraceLine("预热失败：找不到 POWERPNT.EXE");
                return;
            }

            using (Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
            {
            }

            TraceLine("预热：已拉起 POWERPNT.EXE");
        }
        catch (Exception ex)
        {
            TraceLine($"预热失败（不影响后续请求）：{ex.Message}");
        }
    }

    public Task WarmUpAsync()
    {
        try
        {
            _ = App();
        }
        catch (Exception ex)
        {
            TraceLine($"预热失败（不影响后续请求）：{ex.Message}");
        }

        return Task.CompletedTask;
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        throw new OpException($"ppt 适配器暂不支持探针 {kind}（用 ppt.info / ppt.read 代替）");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var names = new List<string>();
        var borrowed = _app is null;
        var app = _app ?? Com.TryGetActive(ProgId, quiet: true);
        if (app is null) return Task.FromResult<IReadOnlyList<string>>(names);

        object? presentations = null;
        try
        {
            presentations = Com.Prop(app, "Presentations");
            var count = presentations is null ? 0 : Com.Int(Com.Prop(presentations, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? pres = null;
                try
                {
                    pres = Call(presentations!, "Item", 1, i);
                    names.Add(Com.Text(Com.Prop(pres, "Name")) ?? $"演示文稿{i}");
                }
                finally
                {
                    if (pres is not null) { try { Marshal.ReleaseComObject(pres); } catch { } }
                }
            }
        }
        catch (Exception ex)
        {
            TraceLine($"枚举 PowerPoint 文稿失败：{OpEngine.Describe(ex)}");
        }
        finally
        {
            if (presentations is not null) { try { Marshal.ReleaseComObject(presentations); } catch { } }
            if (borrowed && app is not null) { try { Marshal.ReleaseComObject(app); } catch { } }
        }

        return Task.FromResult<IReadOnlyList<string>>(names);
    }

    /// <summary>
    /// 每个请求结束时的收尾：本次打开的演示文稿关掉，PowerPoint 实例留着复用（用户原有的文稿不动）。
    /// 守护进程里适配器常驻，<see cref="DisposeAsync"/> 只在进程退出时跑一次，所以这项必须挂在 EndOfRun 上。
    /// </summary>
    public void EndOfRun(bool keepOpen)
    {
        if (keepOpen)
        {
            // --keep-open：连本次打开的文稿也留着，下次请求继续用。
            _presOurs = false;
            return;
        }

        if (!_presOurs || _pres is null) return;

        _presOurs = false;
        try
        {
            // 直接 Close 遇到改动过的文稿会弹「是否保存对此文件所做的更改?」，请求会卡在模态框上。
            // 先标记已保存、把提示压掉再关；中间产物本来就不该落盘。
            try { Com.Set(_pres, "Saved", true); } catch { }
            if (_app is not null) { try { Com.Set(_app, "DisplayAlerts", 1); } catch { } }
            Call(_pres, "Close", 0);
            TraceLine("已关闭本次运行打开的演示文稿（用户的实例不动）");
        }
        catch (Exception ex)
        {
            TraceLine($"收尾关演示文稿失败：{ex.Message}");
        }
        finally
        {
            try { Marshal.ReleaseComObject(_pres); } catch { }
            _pres = null;
            if (_app is not null) { try { Com.Set(_app, "DisplayAlerts", 2); } catch { } }
        }
    }

    public async ValueTask DisposeAsync()
    {
        if (_pres is not null)
        {
            try { Marshal.ReleaseComObject(_pres); } catch { }
            _pres = null;
        }

        _presOurs = false;

        if (_app is not null)
        {
            var app = _app;
            _app = null;
            if (_created)
            {
                var quit = false;
                try
                {
                    Call(app, "Quit", 0);
                }
                catch (Exception ex)
                {
                    // 0x80010108 RPC_E_DISCONNECTED = PowerPoint 已经在退，对象先断了。
                    TraceLine($"Quit 调用返回：{ex.Message}");
                }

                // 以进程是否还活着为准，不信 HRESULT。
                quit = !IsAlive(_launchedPid);

                if (!quit)
                {
                    // PowerPoint 偶尔会拒绝 Quit（有文稿没关干净/还在等某个消息）。
                    // 退一步：先把残留文稿逐个关掉，再退一次。
                    try
                    {
                        var presentations = Com.Prop(app, "Presentations");
                        var count = presentations is null ? 0 : Com.Int(Com.Prop(presentations, "Count"));
                        for (var i = count; i >= 1; i--)
                        {
                            object? pres = null;
                            try
                            {
                                pres = Call(presentations!, "Item", 1, i);
                                Call(pres, "Close", 0);
                            }
                            catch (Exception ex)
                            {
                                TraceLine($"关闭第 {i} 个文稿失败：{ex.Message}");
                            }
                            finally
                            {
                                if (pres is not null) { try { Marshal.ReleaseComObject(pres); } catch { } }
                            }
                        }

                        Call(app, "Quit", 0);
                        quit = !IsAlive(_launchedPid);
                    }
                    catch (Exception ex)
                    {
                        TraceLine($"退出 PowerPoint 失败：{ex.Message}");
                    }
                }

                if (!quit) TraceLine("PowerPoint 没退掉，留在后台；下次运行会复用这个实例");
            }

            try { Marshal.ReleaseComObject(app); } catch { }
        }

        await Task.CompletedTask;
    }

    // ---------------- 工具 ----------------

    private object Pres() => _pres ?? throw new OpException("当前没有打开的演示文稿，先用 ppt.open 打开一个");
    private static bool IsAlive(int? pid)
    {
        if (pid is not int value) return false;
        try { using var p = Process.GetProcessById(value); return !p.HasExited; }
        catch { return false; }
    }


    private static object? FindOpen(object app, string fullPath)
    {
        object? presentations = null;
        try
        {
            presentations = Com.Prop(app, "Presentations");
            if (presentations is null) return null;
            var count = Com.Int(Com.Prop(presentations, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? pres = null;
                try
                {
                    pres = Call(presentations, "Item", 1, i);
                    var name = Com.Text(Com.Prop(pres, "FullName"));
                    if (name is not null && string.Equals(Path.GetFullPath(name), fullPath, StringComparison.OrdinalIgnoreCase))
                    {
                        return pres;
                    }

                    Marshal.ReleaseComObject(pres);
                }
                catch
                {
                    if (pres is not null) { try { Marshal.ReleaseComObject(pres); } catch { } }
                }
            }
        }
        finally
        {
            if (presentations is not null) { try { Marshal.ReleaseComObject(presentations); } catch { } }
        }

        return null;
    }

    private static object? Call(object target, string name, int total, params object?[] args)
    {
        var all = new object?[total];
        for (var i = 0; i < total; i++) all[i] = i < args.Length ? args[i] : Type.Missing;
        return Com.Run(target, name, all);
    }

    private static T Retry<T>(Func<T> action, int budgetMs)
    {
        var deadline = Environment.TickCount64 + budgetMs;
        while (true)
        {
            try
            {
                return action();
            }
            catch (Exception ex) when (IsBusy(ex))
            {
                if (Environment.TickCount64 >= deadline) throw;
                Thread.Sleep(200);
            }
        }
    }

    private static bool IsBusy(Exception ex) => ex is COMException com
        && (unchecked((uint)com.HResult) is 0x80010001 or 0x8001010A or 0x800AC472);

    private static string? LocatePowerPointExe()
    {
        foreach (var root in new[] { Registry.LocalMachine, Registry.CurrentUser })
        {
            try
            {
                using var key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\POWERPNT.EXE");
                if (key?.GetValue(null) is string path && path.Length > 0 && File.Exists(path)) return path;
            }
            catch
            {
                // 读不到就试下一个根
            }
        }

        foreach (var root in new[] { @"C:\Program Files\Microsoft Office\root\Office16", @"C:\Program Files (x86)\Microsoft Office\root\Office16" })
        {
            var candidate = Path.Combine(root, "POWERPNT.EXE");
            if (File.Exists(candidate)) return candidate;
        }

        return null;
    }

    private static HashSet<int> Pids(string processName)
    {
        var set = new HashSet<int>();
        foreach (var process in Process.GetProcessesByName(processName))
        {
            try
            {
                set.Add(process.Id);
            }
            finally
            {
                process.Dispose();
            }
        }

        return set;
    }

    private static int? FirstNewPid(HashSet<int> before, string processName)
    {
        foreach (var process in Process.GetProcessesByName(processName))
        {
            try
            {
                if (!before.Contains(process.Id)) return process.Id;
            }
            finally
            {
                process.Dispose();
            }
        }

        return null;
    }

    private static byte[] BlankPptx()
    {
        using var stream = typeof(PptAdapter).Assembly.GetManifestResourceStream("Hta.Ppt.blank.pptx")
                           ?? throw new OpException("内嵌空白模板丢失：Hta.Ppt.blank.pptx");
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }
}
