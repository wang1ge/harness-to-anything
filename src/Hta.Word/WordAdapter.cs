using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using Hta.Core;
using Microsoft.Win32;

namespace Hta.Word;

/// <summary>
/// Word 适配器（L0：COM）。一条通路同时吃"已经开着的 Word"和"我们自己拉起来的 Word"：
/// 先按 ROT 找活实例，找不到再起进程、等它登记进 ROT，最后才退回 CoCreate。
/// 文档操作走 Documents.Open / Content / Find 这一套，不碰像素。
/// </summary>
public sealed class WordAdapter : IAppAdapter
{
    public const string ProgId = "Word.Application";
    private const string ProcessName = "WINWORD";

    private object? _app;
    private object? _doc;
    private bool _created;

    /// <summary>这个文档是本次由我们打开的（不是用户本来就开着的）。收尾时只关这种。</summary>
    private bool _docOurs;
    private int _attachBudgetMs = 45_000;

    public string Name => "word";
    public CapabilityPack Pack { get; }
    public string Layer => "L0";

    static WordAdapter() => Com.Trace = message => TraceLine(message);

    public WordAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
        if (int.TryParse(Environment.GetEnvironmentVariable("HTA_ATTACH_MS"), out var ms) && ms > 0)
        {
            _attachBudgetMs = Math.Min(ms, 120_000);
        }
    }

    private static string LoadPackJson()
    {
        using var stream = typeof(WordAdapter).Assembly.GetManifestResourceStream("Hta.Word.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Word.pack.json");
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
            "read" => Read(),
            "write" => Write(args),
            "find" => FindOp(args),
            "replace" => ReplaceOp(args),
            "export" => Export(args),
            "save" => Save(args),
            _ => throw new OpException($"word 适配器没有 op {op}"),
        }));
    }

    private OpOutcome Guarded(string op, Func<OpOutcome> run)
    {
        try
        {
            // Word 刚登记进 ROT 时还在忙初始化，头几百毫秒的调用会被 RPC_E_CALL_REJECTED 弹回来；
            // 这类"对方忙"是明确没执行，重试安全。
            return Retry(run, 30_000);
        }
        catch (Exception ex) when (ComErrors.IsStale(ComErrors.Unwrap(ex)))
        {
            // 守护进程会长期拿着 Word 的 RCW，而 Word 随时可能被用户关掉或自己崩掉。
            // 这时本地 RCW 已经分离，所有调用几毫秒内就失败；丢掉缓存重新附着一次再跑。
            TraceLine($"word.{op} 时连接断了（{ComErrors.Unwrap(ex).Message.Trim()}），丢掉缓存重连一次");
            DropConnection();
            try
            {
                return Retry(run, 30_000);
            }
            catch (Exception ex2) when (ComErrors.IsStale(ComErrors.Unwrap(ex2)))
            {
                throw new OpException(
                    $"word.{op} 时 Word 连接断了，重连后仍然失败。多半是 Word 进程正在崩溃——" +
                    "看一眼系统里有没有挂住的 WINWORD.EXE（或没关的弹窗），处理掉再重试。", ex2);
            }
        }
        catch (OpException)
        {
            throw;
        }
        catch (COMException ex)
        {
            throw new OpException($"word.{op} 失败：{OpEngine.Describe(ex)}");
        }
        catch (InvalidCastException ex)
        {
            throw new OpException($"word.{op} 失败（类型不匹配）：{ex.Message}");
        }
    }

    /// <summary>丢掉缓存的 Word RCW 和文档；下次 App() 会重新附着到活着的实例，没有就拉起一个。</summary>
    private void DropConnection()
    {
        _created = false;
        if (_doc is not null)
        {
            try { Marshal.ReleaseComObject(_doc); } catch { /* 对端已死，释放失败无所谓 */ }
            _doc = null;
        }

        if (_app is not null)
        {
            var app = _app;
            _app = null;
            try { Marshal.ReleaseComObject(app); } catch { }
        }
    }

    // ---------------- 连接 ----------------

    /// <summary>
    /// ROT 里的对象不一定能用：上一个 hta 进程留下的 Word 可能正在退出，拿到的 RCW 连
    /// IDispatch 都没有（"COM target does not implement IDispatch"）。读一次 Version 探活。
    /// </summary>
    private static bool Healthy(object app)
    {
        try
        {
            _ = Com.Prop(app, "Version");
            return true;
        }
        catch (Exception ex)
        {
            TraceLine($"附着的 Word 实例不健康（{ex.Message}），忽略它");
            return false;
        }
    }

    private object App()
    {
        if (_app is not null) return _app;

        // 低完整性进程拉起的 Word 建不了临时文件，会弹「Word 无法创建工作文件，请检查临时环境变量」
        if (Integrity.IsLow())
        {
            throw new OpException("当前进程是低完整性：Word 无法创建临时文件（会弹「Word 无法创建工作文件」）。"
                                  + "请用 scripts\\hta.cmd 在普通 PowerShell 里运行（Medium）。");
        }

        var active = Com.TryGetActive(ProgId, quiet: true);
        if (active is not null && Healthy(active))
        {
            TraceLine("复用已在运行的 Word（ROT 命中）");
            _app = active;
            _created = false;
            return _app;
        }

        if (active is not null)
        {
            TraceLine("ROT 里的 Word 不可用，改为新起一个");
            try { Marshal.ReleaseComObject(active); } catch { }
        }

        var pidsBefore = Pids(ProcessName);
        var exe = LocateWordExe();
        if (exe is null)
        {
            throw new OpException("找不到 WINWORD.EXE，请确认装了 Word（或先手动打开一次 Word）");
        }

        TraceLine($"Word 没在跑，拉起 {exe}");
        using (var spawned = Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
        {
            spawned?.Dispose();
        }

        var pid = FirstNewPid(pidsBefore, ProcessName);
        _created = true;
        TraceLine($"这次拉起的 Word pid={pid?.ToString() ?? "?"}，等它登记进 ROT（最多 {_attachBudgetMs} ms）");

        var watch = Stopwatch.StartNew();
        var deadline = Environment.TickCount64 + _attachBudgetMs;
        var delay = 150;
        while (Environment.TickCount64 < deadline)
        {
            Thread.Sleep(delay);
            var target = Com.TryGetActive(ProgId, quiet: true);
            if (target is not null)
            {
                _app = target;
                // 登记进 ROT ≠ 初始化完；先探一个无害属性，等它真正接活
                Retry(() => Com.Prop(target, "Version"), 20_000);
                var dialog = pid is null ? null : Com.DialogText(pid.Value);
                if (dialog is not null)
                {
                    throw new OpException($"Word 启动后被对话框挡住：{dialog}");
                }

                TraceLine($"ROT 命中，附着成功（{watch.ElapsedMilliseconds} ms）");
                return _app;
            }
        }

        throw new OpException($"等了 {_attachBudgetMs} ms 也没等到 Word 登记进 ROT；可能被对话框或「受保护的视图」挡住了。"
                              + "手动点掉提示后重试，或加 --force 走 CoCreate");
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
            templatePath = Templates.Resolve(template, "word");
            create = true;
            if (File.Exists(path) && !overwrite)
                throw new OpException($"目标已存在：{path}（要用模板覆盖请加 overwrite=true）");
        }

        var app = App();
        var existing = FindOpen(app, path);

        // overwrite：先把 Word 里开着的副本关掉（不保存），清盘后用空白文档重建，保证重跑结果一致
        if (create && overwrite && File.Exists(path))
        {
            if (existing is not null)
            {
                try { Call(existing, "Close", 3, 0, Type.Missing, Type.Missing); } catch (Exception ex) { TraceLine($"关闭旧文档失败：{ex.Message}"); }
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
            File.WriteAllBytes(path, BlankDocx());
        }

        if (!File.Exists(path))
        {
            throw new OpException($"文件不存在：{path}（要新建请加 create=true）");
        }

        if (existing is not null)
        {
            _doc = existing;
            _docOurs = false;   // 用户本来就开着：只附着，收尾不关
            return OpOutcome.Of(new { doc = Com.Text(Com.Prop(_doc, "Name")), path, opened = "attached" }, diff: $"附着已打开的文档 {Path.GetFileName(path)}");
        }

        _doc = Call(Com.Prop(app, "Documents")!, "Open", 16, path);
        _docOurs = true;        // 我们打开的：收尾关掉，别在用户桌面留窗口
        var name = Com.Text(Com.Prop(_doc, "Name")) ?? Path.GetFileName(path);
        var opened = templatePath is not null ? "template" : overwrite ? "recreated" : "open";
        return OpOutcome.Of(
            new { doc = name, path, opened, template = templatePath is null ? null : Path.GetFileName(templatePath) },
            diff: templatePath is null ? $"打开文档 {name}" : $"按模板 {Path.GetFileName(templatePath)} 新建文档 {name}");
    }

    private OpOutcome Info()
    {
        var doc = Doc();
        return OpOutcome.Of(new
        {
            doc = Com.Text(Com.Prop(doc, "Name")),
            path = Com.Text(Com.Prop(doc, "FullName")),
            saved = Com.Bool(Com.Prop(doc, "Saved")),
            pages = Com.Int(Call(doc, "ComputeStatistics", 1, 2)),
            words = Com.Int(Call(doc, "ComputeStatistics", 1, 0)),
        });
    }

    private OpOutcome Read()
    {
        var doc = Doc();
        var text = Com.Text(Com.Prop(Com.Prop(doc, "Content")!, "Text")) ?? "";
        return OpOutcome.Of(new { text, chars = text.Length });
    }

    private OpOutcome Write(Args args)
    {
        var text = args.StrReq("text");
        var at = args.Str("at", "end")!.Trim().ToLowerInvariant();
        var content = Com.Prop(Doc(), "Content")!;
        if (at == "start")
        {
            Call(content, "InsertBefore", 1, text);
            return OpOutcome.Of(new { at = "start", chars = text.Length }, diff: $"文档开头插入 {text.Length} 字");
        }

        Call(content, "InsertAfter", 1, text);
        return OpOutcome.Of(new { at = "end", chars = text.Length }, diff: $"文档末尾插入 {text.Length} 字");
    }

    private OpOutcome FindOp(Args args)
    {
        var text = args.StrReq("text");
        var found = ExecuteFind(Doc(), text, null, all: true, matchCase: args.Bool("case"));
        return OpOutcome.Of(new { found });
    }

    private OpOutcome ReplaceOp(Args args)
    {
        var find = args.StrReq("find");
        var replace = args.StrReq("replace");
        var all = args.Bool("all", true);
        var replaced = ExecuteFind(Doc(), find, replace, all, args.Bool("case"));
        return OpOutcome.Of(new { replaced, find, replace, all },
            diff: replaced ? $"{(all ? "全部" : "第一处")}把 {find} 替换成 {replace}" : $"没找到 {find}");
    }

    private bool ExecuteFind(object doc, string find, string? replace, bool all, bool matchCase)
    {
        var range = Com.Prop(doc, "Content")!;
        var finder = Com.Prop(range, "Find")!;
        Com.Set(finder, "MatchCase", matchCase);
        var replaceMode = replace is null ? 0 : all ? 2 : 1;
        return Com.Bool(Call(finder, "Execute", 15,
            find, false, false, false, false, false, true, 1, false,
            replace ?? "", replaceMode, Type.Missing, Type.Missing, Type.Missing, Type.Missing)) ?? false;
    }

    private OpOutcome Export(Args args)
    {
        var path = Path.GetFullPath(args.StrReq("path"));
        if (!path.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase)) path += ".pdf";
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var doc = Doc();
        Call(doc, "ExportAsFixedFormat", 15, path, 17, Type.Missing, Type.Missing, Type.Missing,
            Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
            Type.Missing, Type.Missing, Type.Missing, Type.Missing);
        var size = new FileInfo(path).Length;
        return OpOutcome.Of(new { path, bytes = size }, diff: $"导出 PDF {Path.GetFileName(path)}（{size} 字节）");
    }

    private OpOutcome Save(Args args)
    {
        var doc = Doc();
        var path = args.Str("path");
        if (!string.IsNullOrWhiteSpace(path))
        {
            var full = Path.GetFullPath(path!);
            Call(doc, "SaveAs", 11, full, Type.Missing, Type.Missing, Type.Missing, Type.Missing,
                Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing);
            return OpOutcome.Of(new { doc = Com.Text(Com.Prop(doc, "Name")), path = full, saved = true },
                diff: $"另存为 {Path.GetFileName(full)}");
        }

        Call(doc, "Save", 0);
        return OpOutcome.Of(new { doc = Com.Text(Com.Prop(doc, "Name")), saved = true }, diff: "保存文档");
    }

    // ---------------- 生命周期 ----------------

    /// <summary>只起进程、不建 COM 对象；Word 已经在跑就什么都不做。</summary>
    public void Prewarm()
    {
        try
        {
            if (Process.GetProcessesByName(ProcessName).Length > 0) return;
            var exe = LocateWordExe();
            if (exe is null)
            {
                TraceLine("预热失败：找不到 WINWORD.EXE");
                return;
            }

            using (Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true }))
            {
            }

            TraceLine("预热：已拉起 WINWORD.EXE");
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
        throw new OpException($"word 适配器暂不支持探针 {kind}（用 word.info / word.read 代替）");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var names = new List<string>();
        var borrowed = _app is null;
        var app = _app ?? Com.TryGetActive(ProgId, quiet: true);
        if (app is null) return Task.FromResult<IReadOnlyList<string>>(names);

        object? docs = null;
        try
        {
            docs = Com.Prop(app, "Documents");
            var count = docs is null ? 0 : Com.Int(Com.Prop(docs, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? doc = null;
                try
                {
                    doc = Call(docs!, "Item", 1, i);
                    names.Add(Com.Text(Com.Prop(doc, "Name")) ?? $"文档{i}");
                }
                finally
                {
                    if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
                }
            }
        }
        catch (Exception ex)
        {
            TraceLine($"枚举 Word 文档失败：{OpEngine.Describe(ex)}");
        }
        finally
        {
            if (docs is not null) { try { Marshal.ReleaseComObject(docs); } catch { } }
            if (borrowed) { try { Marshal.ReleaseComObject(app); } catch { } }
        }

        return Task.FromResult<IReadOnlyList<string>>(names);
    }

    /// <summary>
    /// 每个请求结束时收尾：这次由我们打开的文档关掉；用户的 Word 实例和文档都不动。
    /// </summary>
    /// <remarks>
    /// 守护进程里适配器常驻（Word 实例留着复用），DisposeAsync 只在退出时跑；
    /// 没有这个钩子，基准每跑一条任务就在桌面上多留一个文档窗口。
    /// keepOpen 时只清归属，文档留给下一次当作"本来就开着"。
    /// </remarks>
    public void EndOfRun(bool keepOpen)
    {
        if (_doc is null) return;

        if (keepOpen)
        {
            if (_docOurs) TraceLine("本次打开的 Word 文档保持打开（--keep-open）");
            _docOurs = false;
            return;
        }

        if (!_docOurs) return;   // 用户自己开的文档：不动

        try
        {
            // Close 之前必须先压住两个弹窗来源，否则请求会被模态框卡死（实测：写了一半没保存的文档
            // 直接 Close 会弹「保存对此文件所做的更改?」，宿主一直等下去，整个请求挂在那里）。
            // Saved=true 告诉 Word「没有未保存的改动」；DisplayAlerts 关掉其它确认框。
            try { Com.Set(_doc, "Saved", true); } catch { }
            try { Com.Set(_app!, "DisplayAlerts", 0); } catch { }

            _ = Call(_doc, "Close", 0);   // SaveChanges=0：中间产物不落盘
            TraceLine("已关闭本次运行打开的 Word 文档（用户的实例不动）");
        }
        catch (Exception ex)
        {
            TraceLine($"关闭本次打开的文档失败：{ex.Message}");
        }
        finally
        {
            try { Com.Set(_app!, "DisplayAlerts", -1); } catch { }   // 恢复默认（wdAlertsAll）
        }

        try { Marshal.ReleaseComObject(_doc); } catch { }
        _doc = null;
        _docOurs = false;
    }

    public async ValueTask DisposeAsync()
    {
        if (_doc is not null)
        {
            // 附着到用户的 Word 时，Quit 不能碰——但这次是我们打开的文档，收尾要关掉，
            // 不然每跑一次就多一个窗口堆在用户桌面上。我们自己拉起的实例交给 Quit 一并关。
            if (_docOurs && !_created)
            {
                try
                {
                    // 同 EndOfRun：先压住「是否保存」的模态框，否则退出时也会卡住。
                    try { Com.Set(_doc, "Saved", true); } catch { }
                    try { Com.Set(_app!, "DisplayAlerts", 0); } catch { }

                    _ = Call(_doc, "Close", 0);   // SaveChanges=0：中间产物不落盘
                    TraceLine("已关闭本次运行打开的 Word 文档（用户的实例不动）");
                }
                catch (Exception ex)
                {
                    TraceLine($"关闭本次打开的文档失败：{ex.Message}");
                }
                finally
                {
                    try { Com.Set(_app!, "DisplayAlerts", -1); } catch { }
                }
            }

            try { Marshal.ReleaseComObject(_doc); } catch { }
            _doc = null;
        }

        _docOurs = false;

        if (_app is not null)
        {
            var app = _app;
            _app = null;
            if (_created)
            {
                try
                {
                    Retry<object?>(() =>
                    {
                        Call(app, "Quit", 3, 0, 0, false);
                        return null;
                    }, 10_000);
                }
                catch (Exception ex)
                {
                    TraceLine($"退出 Word 失败：{ex.Message}");
                }
            }

            try { Marshal.ReleaseComObject(app); } catch { }
        }

        await Task.CompletedTask;
    }

    // ---------------- 工具 ----------------

    /// <summary>脚本里要引用的带引号路径（没引号时路径里有空格会变成两个参数）。</summary>
    public static string Quote(string path) => "\"" + path.Replace("\"", "\\\"") + "\"";

    private object Doc() => _doc ?? throw new OpException("当前没有打开的文档，先用 word.open 打开一个");

    private static object? FindOpen(object app, string fullPath)
    {
        object? docs = null;
        try
        {
            docs = Com.Prop(app, "Documents");
            if (docs is null) return null;
            var count = Com.Int(Com.Prop(docs, "Count"));
            for (var i = 1; i <= count; i++)
            {
                object? doc = null;
                try
                {
                    doc = Call(docs, "Item", 1, i);
                    var name = Com.Text(Com.Prop(doc, "FullName"));
                    if (name is not null && string.Equals(Path.GetFullPath(name), fullPath, StringComparison.OrdinalIgnoreCase))
                    {
                        return doc;
                    }

                    Marshal.ReleaseComObject(doc);
                }
                catch
                {
                    if (doc is not null) { try { Marshal.ReleaseComObject(doc); } catch { } }
                }
            }
        }
        finally
        {
            if (docs is not null) { try { Marshal.ReleaseComObject(docs); } catch { } }
        }

        return null;
    }

    /// <summary>IDispatch 不接受"少传几个参数"，缺的必须显式补 Type.Missing。</summary>
    private static object? Call(object target, string name, int total, params object?[] args)
    {
        var all = new object?[total];
        for (var i = 0; i < total; i++) all[i] = i < args.Length ? args[i] : Type.Missing;
        return Com.Run(target, name, all);
    }

    /// <summary>Word 忙的时候会回 RPC_E_CALL_REJECTED / SERVERCALL_RETRYLATER，重试到预算用完。</summary>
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

    private static string? LocateWordExe()
    {
        foreach (var root in new[]
                 {
                     Registry.LocalMachine, Registry.CurrentUser,
                 })
        {
            try
            {
                using var key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE");
                if (key?.GetValue(null) is string path && path.Length > 0 && File.Exists(path)) return path;
            }
            catch
            {
                // 读不到就试下一个根
            }
        }

        foreach (var root in new[] { @"C:\Program Files\Microsoft Office\root\Office16", @"C:\Program Files (x86)\Microsoft Office\root\Office16" })
        {
            var candidate = Path.Combine(root, "WINWORD.EXE");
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

    /// <summary>一个 1.3KB 的最小 docx，够 Word 直接打开。</summary>
    private static byte[] BlankDocx()
    {
        using var buffer = new MemoryStream();
        using (var zip = new ZipArchive(buffer, ZipArchiveMode.Create, leaveOpen: true))
        {
            Write(zip, "[Content_Types].xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """);
            Write(zip, "_rels/.rels",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """);
            Write(zip, "word/document.xml",
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body><w:p/></w:body>
                </w:document>
                """);
        }

        return buffer.ToArray();
    }

    private static void Write(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name, CompressionLevel.Fastest);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(content);
    }
}