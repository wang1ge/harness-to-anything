using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text.Json;
using Hta.Core;
using Microsoft.Win32;

namespace Hta.Excel;

/// <summary>Excel 适配器：全部走 COM(Value2 整块读写)，不碰 UI。</summary>
public sealed class ExcelAdapter : IAppAdapter, IDiscoverable
{
    private const string ProgId = "Excel.Application";
    private const int XlTypePdf = 0;

    private object? _app;
    private bool _created;
    private bool _alertsChanged;
    private object? _alertsBackup;

    /// <summary>我们自己拉起来的那个 EXCEL.EXE 的 pid：退出时只关它，绝不去动用户自己的实例。</summary>
    private int? _launchedPid;

    /// <summary>预热用的工作簿（带文档启动比裸启动快一个数量级，代价是第一次 open 前要把它关掉）。</summary>
    private string? _scratchPath;

    /// <summary>本次由我们打开的工作簿（全路径）。附着到用户的实例时，收尾只关这些，不动用户自己开的。</summary>
    private readonly List<string> _openedBooks = new();

    /// <summary>
    /// 诊断日志出口。守护进程把它接到 serve.log；进程内模式默认没人订阅，等于静默。
    /// 这里要记的是"这次到底附着到了哪个 Excel、还是新起了一个"——冷启动那几十秒全靠这个定位。
    /// </summary>
    public static Action<string>? Trace;

    internal static void TraceLine(string message) => Trace?.Invoke(message);

    static ExcelAdapter() => Com.Trace = message => TraceLine(message);

    public string Name => "excel";
    public string Layer => "L0";

    /// <summary>对象模型检索：<c>hta discover excel 数据标签</c>。</summary>
    public DiscoverResult Discover(string query, int limit) => ExcelDiscover.Search(query, limit);

    /// <summary>诊断输出：HTA_TRACE=1 时把"新起/附着"打到 stderr。</summary>
    public void SetTrace(Action<string>? sink) => Trace = sink;
    public CapabilityPack Pack { get; } = CapabilityPack.Parse(LoadPackJson());

    private static string LoadPackJson()
    {
        using var stream = typeof(ExcelAdapter).Assembly.GetManifestResourceStream("Hta.Excel.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Excel.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    /// <summary>内置的空白工作簿（一个 1.5KB 的最小 xlsx），用于 create=true 时避开 Workbooks.Add。</summary>
    private static byte[] BlankWorkbook()
    {
        using var stream = typeof(ExcelAdapter).Assembly.GetManifestResourceStream("Hta.Excel.blank.xlsx")
                           ?? throw new OpException("内嵌空白工作簿丢失：Hta.Excel.blank.xlsx");
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (op == "export_pdf") return ExportPdfAsync(args, ct);

        return Task.FromResult(Guarded(op, () => op switch
        {
            "open" => Open(args),
            "info" => Info(args),
            "read" => Read(args),
            "write" => Write(args),
            "com" => ComOp(args),
            "sort" => Sort(args),
            "dedupe" => Dedupe(args),
            "sheet" => SheetAction(args),
            "calc" => Calc(args),
            "format" => Format(args),
            "condformat" => CondFormat(args),
            "chart" => Chart(args),
            "width" => Width(args),
            "freeze" => Freeze(args),
            "pivot" => Pivot(args),
            "filter" => Filter(args),
            "name" => NameOp(args),
            "validation" => Validation(args),
            "merge" => Merge(args),
            "comment" => Comment(args),
            "hyperlink" => Hyperlink(args),
            "picture" => Picture(args),
            "print" => PrintSetup(args),
            "save" => Save(args),
            _ => throw new OpException($"excel 没有 op：{op}"),
        }));
    }

    /// <summary>
    /// 守护进程会长期持有 Excel 的 RCW，而 Excel 是个随时可能被用户关掉、自己崩掉、
    /// 甚至重启的独立进程。它一旦没了，所有调用都会在几毫秒内失败并报 RPC_S_SERVER_UNAVAILABLE。
    /// 这里对"连接断了"这类错误丢掉缓存的 RCW、重新附着（或重新拉起）一次，然后重跑本 op。
    /// 只重试连接层错误：业务错误（对象模型不认参数之类）重试没有意义。
    /// </summary>
    private T Guarded<T>(string what, Func<T> body)
    {
        try
        {
            return body();
        }
        catch (Exception ex) when (ComErrors.IsStale(ComErrors.Unwrap(ex)))
        {
            TraceLine($"{what} 时连接断了（{ComErrors.Unwrap(ex).Message.Trim()}），丢掉缓存重连一次");
            ResetCom();
            try
            {
                return body();
            }
            catch (Exception ex2) when (ComErrors.IsStale(ComErrors.Unwrap(ex2)))
            {
                throw new OpException(
                    $"{what} 时 Excel 连接断了，重连后仍然失败。多半是 Excel 进程正在崩溃——" +
                    "看一眼系统里有没有挂住的 EXCEL.EXE（或没关的弹窗），处理掉再重试。", ex2);
            }
        }
    }

    /// <summary>丢掉缓存的 Excel RCW；下次 App() 会重新附着到运行中的实例，没有就拉起一个。</summary>
    private void ResetCom()
    {
        _alertsChanged = false;
        _alertsBackup = null;
        _created = false;
        _launchedPid = null;
        _openedBooks.Clear();
        if (_app is null) return;
        try { Marshal.ReleaseComObject(_app); } catch { /* 对端已死，释放失败无所谓 */ }
        _app = null;
    }

    /// <summary>ROT 里可能还留着一个已经死掉的实例，读一个便宜属性确认真活着才用它。</summary>
    private static bool IsAlive(object app)
    {
        try
        {
            _ = Com.Prop(app, "Version");
            return true;
        }
        catch (Exception ex) when (ComErrors.IsStale(ComErrors.Unwrap(ex)))
        {
            return false;
        }
        catch
        {
            return true; // 别的错误不影响附着，交给真正的调用去报
        }
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        if (kind == "cell")
        {
            return Task.FromResult<object?>(Guarded("probe cell", () =>
            {
                var sheet = Sheet(args);
                var range = Range(sheet, args.StrReq("cell"));
                // 断言的 cell 期望写的是 Excel 显示的错误文字，这里也要把错误码翻译过去，
                // 否则 read 已经回了 "#DIV/0!"，断言却拿 -2146826281 去比。
                return ExcelErrors.Map(Com.Prop(range, "Value2"));
            }));
        }
        throw new OpException($"excel 不支持探测类型：{kind}");
    }

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var app = Com.TryGetActive(ProgId);
        if (app is null) return Task.FromResult<IReadOnlyList<string>>(Array.Empty<string>());

        var names = new List<string>();
        try
        {
            var books = Com.Prop(app, "Workbooks");
            if (books is not null)
            {
                var count = Com.Int(Com.Prop(books, "Count"));
                for (var i = 1; i <= count; i++)
                {
                    var book = Com.Prop(books, "Item", i);
                    var name = Com.Text(Com.Prop(book!, "Name"));
                    if (!string.IsNullOrEmpty(name)) names.Add(name!);
                }
            }
        }
        catch (Exception ex)
        {
            throw new OpException($"枚举 Excel 工作簿失败：{OpEngine.Describe(ex)}");
        }

        return Task.FromResult<IReadOnlyList<string>>(names);
    }

    // ---------- 基础设施 ----------

    /// <summary>
    /// 预先把 EXCEL.EXE 拉起来（只起进程，不碰 COM，所以任何线程都能调）。
    /// </summary>
    /// <remarks>
    /// Excel 的冷启动（这台机器实测 60–73 秒，加载项 + 版本不一致导致）没法通过代码省略，
    /// 唯一能做的就是**把这段等待挪到用户还没发请求的时候**：守护进程启动时预热一次、
    /// 每轮请求结束后再补一次（Excel 崩了下次就又冷了）。
    /// </remarks>
    /// <summary>
    /// 把 Excel 热到"能接活"：起进程只是第一步，真正要等的是它初始化完、能被附着上。
    /// 这段时间在有些机器上要几十秒（Excel 自己是慢的，跟 HTA 无关），所以要显式等。
    /// </summary>
    public Task WarmUpAsync()
    {
        var watch = System.Diagnostics.Stopwatch.StartNew();
        App();
        TraceLine($"已经可以被接管（{watch.ElapsedMilliseconds}ms）");
        return Task.CompletedTask;
    }

    public void Prewarm()
    {
        try
        {
            if (Process.GetProcessesByName("EXCEL").Length > 0) return;

            var exe = LocateExcelExe();
            if (exe is null)
            {
                TraceLine("预热失败：找不到 EXCEL.EXE");
                return;
            }

            // 带一个空白工作簿启动：裸启动的 Excel 只有 Start 界面、没有 EXCEL7 窗口，
            // 附着不上，只能干等 CoCreateInstance 的 60 秒。带文档启动实测 1.7 秒就有窗口。
            var scratch = ExcelLaunch.ScratchPath();
            var directory = Path.GetDirectoryName(scratch);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            try { File.WriteAllBytes(scratch, BlankWorkbook()); }
            catch (IOException) { /* 上一轮的预热工作簿还开着：用现成的那个就行 */ }

            Process.Start(new ProcessStartInfo(exe)
            {
                UseShellExecute = true,
                Arguments = ExcelLaunch.Quote(scratch),
            });
            _scratchPath = scratch;
            TraceLine("预热：已带文档拉起 EXCEL.EXE（冷启动的等待挪到这里了）");
        }
        catch (Exception ex)
        {
            TraceLine($"预热失败：{ex.Message}");
        }
    }

    private object App(bool forceCreate = false)
    {
        if (_app is not null) return _app;

        var watch = System.Diagnostics.Stopwatch.StartNew();

        // ROT 是按会话共享的，但 GetActiveObject 对"调用线程的套间"敏感：同一台机器上
        // PowerShell（STA）能看到、而我们看不到时，第一条要怀疑的就是这里。
        TraceLine($"App()：线程 {Thread.CurrentThread.ManagedThreadId} 套间={Thread.CurrentThread.GetApartmentState()}");

        // forceCreate：已知 ROT 里那个实例是坏的（比如它连工作簿都打不开），
        // 就别再附着回去了，直接问 Windows 要一个新的。
        if (forceCreate)
        {
            // CoCreateInstance 起的实例没有"启动 pid"这个概念：_launchedPid 必须先清掉，
            // 否则刚才那次失败的带文档启动会让 ShouldQuit 认为"不是我们的"，于是留个孤儿。
            _launchedPid = null;
            FinishAttach(Com.Create(ProgId), created: true);
            TraceLine($"按请求新起了一个 Excel 实例（pid={PidOf(_app)}, {watch.ElapsedMilliseconds}ms）");
            return _app!;
        }

        var active = Com.TryGetActive(ProgId);

        // ROT 不保证及时：Excel 起得来、窗口也画了，却可能一分钟都不往 ROT 里登记。
        // 窗口这条路不经过 ROT，先试一下，能省一次 60 秒。
        active ??= AttachToRunningWindow();
        if (active is not null && !IsAlive(active))
        {
            // ROT 里那个已经死了：不能用，也不能就这么等着后面 5ms 一次的 RPC 失败
            TraceLine("ROT 里登记的 Excel 已经不响应了，忽略它");
            try { Marshal.ReleaseComObject(active); } catch { }
            active = null;
        }

        if (active is not null)
        {
            // ROT / 窗口里捞到的对象不一定是能用的：上一个 hta 进程留下的 Excel 可能正处在
            // 受保护视图、模态框或者半死状态，这时候拿到的 RCW 连 IDispatch 都没有
            // （表现为 "COM target does not implement IDispatch"）。IsAlive 会读一次 Version，
            // 读不到就当没附着，后面会重新拉一个干净的。
            if (IsAlive(active))
            {
                // 是别人的实例：只附着，退出时绝不能关它
                FinishAttach(active, created: false);
                TraceLine($"附着到已有的 Excel 实例（pid={PidOf(_app)}, {watch.ElapsedMilliseconds}ms）");
                return _app!;
            }

            TraceLine("ROT / 窗口里那个 Excel 对象不健康，忽略它");
            try { Marshal.ReleaseComObject(active); } catch { }
        }

        var spawned = SpawnAndAttach(out var owned);
        FinishAttach(spawned, created: owned);
        TraceLine($"{(owned ? "新起了一个 Excel 实例" : "附着到已有的 Excel 实例")}（pid={PidOf(_app)}, {watch.ElapsedMilliseconds}ms）");
        return _app!;
    }

    /// <summary>把实例装进字段：关弹窗、必要时显示窗口。所有附着路径都走这里，避免行为不一致。</summary>
    private void FinishAttach(object app, bool created)
    {
        _app = app;
        _created = created;

        try
        {
            _alertsBackup = Com.Prop(app, "DisplayAlerts");
            _alertsChanged = true;
            Com.Set(app, "DisplayAlerts", false);
        }
        catch
        {
            // 关不掉弹窗就算了，别因为设置失败整体失败
        }

        if (created) Com.Set(app, "Visible", true);
    }

    /// <summary>
    /// 启动 Excel 并从 ROT 附着上去，而不是走 CoCreateInstance。
    /// </summary>
    /// <remarks>
    /// 实测（这台机器，Office 16.0.20326，用户正常会话）：直接起 <c>EXCEL.EXE</c> 冷启动到能被接管
    /// 约 11.5 秒、热启动 0.6 秒；而 <c>New-Object -ComObject Excel.Application</c>（CoCreateInstance，
    /// Excel 以 embedded/automation 方式启动）稳定 62 秒。所以"新建实例"改成"起进程 + 等它登记到 ROT"。
    /// 注意：附件里的等待预算必须盖住一次完整冷启动，否则会"放弃→CoCreate→再冷启动一遍"，反而更慢。
    /// </remarks>
    private object SpawnAndAttach(out bool owned)
    {
        var watch = Stopwatch.StartNew();
        // 记下"启动前就有的 EXCEL 进程"：启动失败要收的是本次新冒出来的那些，
        // 只按单个 pid 收会漏掉 ShellExecute 二次拉起的实例，留在桌面上就成了孤儿窗口。
        var before = ExcelProcessIds();

        // 已经有一个 Excel 在跑（多半是 hta warm / serve 预热拉起来的）：别再起第二个，
        // 耐心等它登记到 ROT。冷启动慢的机器上这段等待本来就要付，起第二个只会更糟。
        var running = Process.GetProcessesByName("EXCEL");
        if (running.Length > 0)
        {
            // 有多个实例（冷启动/上次没收干净）时优先挑已经有窗口的那个：
            // 挑到空壳会白等一整个附着预算，最后又起第三个实例，窗口越堆越多。
            var picked = running.FirstOrDefault(p => !string.IsNullOrEmpty(SafeWindowTitle(p))) ?? running[0];
            var reused = WaitForRot(picked.Id, AttachBudgetMs(), watch, "复用已在跑的 Excel");
            if (reused is not null)
            {
                owned = false;   // 是别人的实例，别关
                return reused;
            }

            // 已经在一个真实进程上等满了预算，再起第二个只会把同样的等待再来一遍。
            TraceLine($"{AttachBudgetMs() / 1000} 秒内没等到已在跑的 Excel 登记到 ROT，直接走 CoCreateInstance");
            owned = true;
            return Com.Create(ProgId);
        }

        var exe = LocateExcelExe();
        if (exe is null)
        {
            TraceLine("找不到 EXCEL.EXE，退回 CoCreateInstance（可能很慢）");
            owned = true;
            return Com.Create(ProgId);
        }

        Process? proc = null;
        try
        {
            // UseShellExecute=true 很关键：直接 CreateProcess 会继承当前进程的令牌，
            // 在受限令牌（沙箱）下 Excel 起不来、也登记不到 ROT；交给外壳启动才会用用户的正常身份。
            TraceLine($"正在启动 {exe}");
            proc = Process.Start(new ProcessStartInfo(exe) { UseShellExecute = true });
            TraceLine($"已发起启动，拿到 pid={proc?.Id.ToString() ?? "null"}");
        }
        catch (Exception ex)
        {
            TraceLine($"启动 EXCEL.EXE 失败（{ex.Message}），退回 CoCreateInstance");
            owned = true;
            return Com.Create(ProgId);
        }

        _launchedPid = proc?.Id;

        // 预算必须覆盖一次完整的冷启动。实测（这台机器，用户的正常会话）：主窗口约 30 秒才出，
// ROT 登记要到 65 秒左右。早先这里写死 10 秒，导致每次都在"差一点就绪"时放弃，
        // 转而回退 CoCreateInstance，把同样的冷启动再付一遍——那才是命令要 73 秒的真正原因。
        var attached = WaitForRot(proc?.Id, AttachBudgetMs(), watch, "启动 EXCEL.EXE");
        if (attached is not null)
        {
            owned = true;
            return attached;
        }

        TraceLine($"启动 EXCEL.EXE 后 {AttachBudgetMs() / 1000} 秒内没等到 ROT 登记（pid={proc?.Id}）");
        DiscardLaunch(proc?.Id, before);
        owned = true;
        return Com.Create(ProgId);
    }

    /// <summary>
    /// 带文档启动 Excel 并附着上去。返回 null 表示没成功，调用方自己决定退回哪条路。
    /// </summary>
    /// <remarks>
    /// 裸启动和带文档启动差着一个数量级：实测同一台机器，双击文档 1.7 秒出窗口、10 秒内可接管；
    /// 而裸启动的 Excel 只有 Start 界面，迟迟没有 EXCEL7 窗口，附着必然失败。
    /// </remarks>
    private object? LaunchAndAttach(string path)
    {
        var watch = Stopwatch.StartNew();
        var before = ExcelProcessIds();

        Process? proc;
        try
        {
            // 启动"文档"而不是 EXCEL.EXE + 参数：这就是双击走的那条 ShellExecute 路径。
            // 实测用户会话里 EXCEL.EXE+参数 要 60 秒才出窗口（并弹一个 NUIDialog），
            // 而文档关联启动 1.7 秒就出 splash。
            proc = Process.Start(new ProcessStartInfo(path)
            {
                UseShellExecute = true,
                WorkingDirectory = Path.GetDirectoryName(path) ?? Environment.CurrentDirectory,
            });
        }
        catch (Exception ex)
        {
            TraceLine($"启动文档失败（{ex.Message}）");
            return null;
        }

        // ShellExecute 可能只是把一个"壳"进程返回给我们（真正的 EXCEL.EXE 是它拉起的），
        // 所以 pid 不能只信返回值：以"新出现的 EXCEL 进程"为准。
        var pid = FindNewExcelPid(before, TimeSpan.FromSeconds(8)) ?? proc?.Id;
        _launchedPid = pid;
        TraceLine($"带文档启动（ShellExecute，pid={pid?.ToString() ?? "null"}，文档 {Path.GetFileName(path)}）");

        // 启动阶段一个 COM 调用都不要有：只等工作簿窗口（EXCEL7）出现。
        // 实测（用户 Medium 会话）如果这段时间里反复 AccessibleObjectFromWindow，
        // Excel 会从 2–4 秒拖到 60 秒并弹「内存或磁盘空间不足」。
        //
        // 同时盯一眼标题：文件带低完整性标签/MOTW 时，Excel 会把它丢进「受保护的视图」。
        // 那种工作簿在另一个沙箱进程里，附着到主实例是白等——直接换成 COM 打开。
        var bookHwnd = IntPtr.Zero;
        var protectedView = false;
        var waitUntil = DateTime.UtcNow.AddMilliseconds(Math.Min(AttachBudgetMs(), 60_000));
        var nextTitleProbe = 0L;
        while (DateTime.UtcNow < waitUntil)
        {
            bookHwnd = Com.FindWindowHandle(ExcelLaunch.WindowClasses[0], p => pid is null || p == pid);
            if (bookHwnd != IntPtr.Zero) break;

            // 每 250ms 扫一次标题（EnumWindows 很便宜；只盯启动的那个 pid 时会漏掉
            // "Excel 把文档交给另一个实例"的情况）。
            if (watch.ElapsedMilliseconds >= nextTitleProbe)
            {
                nextTitleProbe = watch.ElapsedMilliseconds + 250;
                if (AnyProtectedViewWindow(pid))
                {
                    protectedView = true;
                    break;
                }
            }

            Thread.Sleep(50);
        }

        if (protectedView)
        {
            TraceLine($"{watch.ElapsedMilliseconds}ms 时看到「受保护的视图」：工作簿在沙箱实例里，附着没有意义；改成 COM 打开");
            DiscardLaunch(pid, before);
            Thread.Sleep(300); // 让 EXCEL.EXE 真的退干净，否则接下来 Workbooks.Open 会撞上文件锁
            return null;
        }

        if (bookHwnd != IntPtr.Zero)
        {
            TraceLine($"工作簿窗口出现：EXCEL7（hwnd=0x{bookHwnd:X}，{watch.ElapsedMilliseconds}ms）");
            var byWindow = Com.AttachToHandle(bookHwnd, ExcelLaunch.WindowClasses[0]);
            if (byWindow is not null && IsAlive(byWindow))
            {
                FinishAttach(byWindow, created: true);
                return byWindow;
            }

            TraceLine("拿到 EXCEL7 但取不到对象模型，退回 ROT");
        }
        else
        {
            TraceLine($"{watch.ElapsedMilliseconds}ms 内没等到 EXCEL7，退回 ROT");
        }

        var attached = WaitForRot(pid, AttachBudgetMs(), watch, "带文档启动", abandonOnProtectedView: true);
        if (attached is null)
        {
            TraceLine($"带文档启动后 {AttachBudgetMs() / 1000} 秒内没等到可以附着的 Excel");
            DiscardLaunch(pid, before);
            return null;
        }

        FinishAttach(attached, created: true);
        return attached;
    }

    private static HashSet<int> ExcelProcessIds() =>
        Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToHashSet();

    /// <summary>进程的主窗口标题；读不到（进程刚退出/权限不足）就当空串。</summary>
    private static string SafeWindowTitle(Process p)
    {
        try { return p.MainWindowTitle ?? ""; }
        catch { return ""; }
    }

    private static int? FindNewExcelPid(HashSet<int> before, TimeSpan timeout)
    {
        var deadline = DateTime.UtcNow + timeout;
        while (DateTime.UtcNow < deadline)
        {
            var fresh = Process.GetProcessesByName("EXCEL").FirstOrDefault(p => !before.Contains(p.Id));
            if (fresh is not null) return fresh.Id;
            Thread.Sleep(100);
        }

        return null;
    }

    /// <summary>
    /// 带文档启动失败时，把这个（我们起的、多半卡在对话框上的）进程收掉。
    /// 只收"启动前不存在"的进程，别碰用户自己开的 Excel。
    /// </summary>
    private void DiscardLaunch(int? pid, HashSet<int>? before = null)
    {
        _launchedPid = null;

        var victims = Process.GetProcessesByName("EXCEL")
            .Where(p => before is null ? p.Id == pid : !before.Contains(p.Id))
            .ToList();

        foreach (var victim in victims)
        {
            try
            {
                if (victim.HasExited) continue;
                victim.Kill();
                TraceLine($"收掉没能附着的 EXCEL.EXE（pid={victim.Id}）");
            }
            catch (Exception ex)
            {
                TraceLine($"收掉 pid={victim.Id} 失败：{ex.Message}");
            }
        }
    }

    /// <summary>等 Excel 登记到 ROT 的预算：默认 25 秒，可用 HTA_ATTACH_MS 覆盖。超过就回退 CoCreateInstance。</summary>
    private static int AttachBudgetMs()
    {
        var raw = Environment.GetEnvironmentVariable("HTA_ATTACH_MS");
        return int.TryParse(raw, out var ms) && ms > 0 ? ms : 25_000;
    }

    /// <summary>
    /// 所有 Excel 进程里有没有「受保护的视图」窗口。
    /// <para>有就说明"带文档启动"把工作簿丢进了 PV 实例：附着上去也看不到那个工作簿，
    /// 而且这段初始化很慢（实测 1.5 秒出窗口、11.8 秒才给对象模型，基准里还会拖成 30 秒）。
    /// 立刻放弃这条路径、改用 COM 打开即可（实测 0.47 秒，且不进 PV）。</para>
    /// </summary>
    private static bool AnyProtectedViewWindow(int? onlyPid = null)
    {
        int[] pids;
        if (onlyPid is int one)
        {
            pids = new[] { one };
        }
        else
        {
            try { pids = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray(); }
            catch { return false; }
        }

        foreach (var pid in pids)
        {
            try
            {
                if (Com.WindowTitlesOf(pid).Any(ExcelLaunch.IsProtectedViewTitle)) return true;
            }
            catch
            {
                // 进程刚退出 / 枚举窗口失败：不算
            }
        }

        return false;
    }

    /// <summary>轮询 ROT，直到能拿到一个活着的 Excel.Application，或预算用完。</summary>
    private object? WaitForRot(int? pid, int budgetMs, Stopwatch watch, string what, bool abandonOnProtectedView = false)
    {
        var deadline = watch.ElapsedMilliseconds + budgetMs;
        var nextReport = 0L;
        var nextDump = 0L;
        string? lastDialog = null;
        var nextWindowProbe = 0L;
        var windowProbeFailures = 0;
        string? firstWindow = null;
        while (watch.ElapsedMilliseconds < deadline)
        {
            var app = Com.TryGetActive(ProgId, quiet: true);
            if (app is not null && IsAlive(app))
            {
                // ROT 是全机器一张表：同时有两个 EXCEL 实例时，GetActiveObject 给的是先登记的那个，
                // 不一定是我们刚拉起的。冷启动实测就会有两个（带文档启动那个被收掉、CoCreate 又起一个），
                // 附错了的后果是工作簿开进别人的实例，收尾时 bench 关的是另一个实例里的簿，旧窗口留在桌面。
                if (pid is int wantPid && PidOf(app) is int actual && actual != 0 && actual != wantPid)
                {
                    TraceLine($"{what}：ROT 里的实例属于 pid={actual}，不是要找的 {wantPid}，继续等");
                    try { Marshal.ReleaseComObject(app); } catch { }
                }
                else
                {
                    var who = pid is null ? "?" : pid.Value.ToString();
                    TraceLine($"{what} 后附着成功（pid={who}, {watch.ElapsedMilliseconds}ms）");
                    return app;
                }
            }

            // 「文档恢复」面板：Excel 崩过一次之后，再冷启动会先弹这个窗格，
            // 不点掉就一直不往 ROT 登记、也不建工作簿窗口。这时候干等满 90 秒没有意义
            // （实测就是这么来的 95 秒），直接放弃附着，让调用方用 CoCreateInstance 拿实例。
            if (pid is int watchPid && watch.ElapsedMilliseconds >= 5_000)
            {
                var dialog = Com.DialogText(watchPid);
                if (dialog is not null &&
                    (dialog.Contains("恢复", StringComparison.Ordinal) ||
                     dialog.Contains("Recover", StringComparison.OrdinalIgnoreCase)))
                {
                    TraceLine($"Excel 被「文档恢复」面板挡住（{dialog}），跳过等待，改用 CoCreateInstance");
                    return null;
                }
            }

            // 先做一个纯本地的便宜检测：目标的第一个顶层窗口什么时候出现。
            // 用它把"窗口出现"测到 100ms 精度——之前只有 10 秒一次的 dump，看不出是 5 秒还是 30 秒。
            if (firstWindow is null && pid is int watching)
            {
                var cls = Com.FirstWindowClass(watching);
                if (cls is not null)
                {
                    firstWindow = cls;
                    TraceLine($"目标的第一个顶层窗口出现：{cls}（{watch.ElapsedMilliseconds}ms）");
                }
            }

            // ROT 一直不登记，但主窗口可能早就有了：走窗口附着。
            // 只在"看见 EXCEL7 之后"才发 WM_GETOBJECT：反过来（先探测再判断）会在启动关键路径上敲目标。
            var byWindow = (object?)null;
            if (watch.ElapsedMilliseconds >= nextWindowProbe)
            {
                // 500ms 一次：Excel 忙完的时间点说不准（实测 1.6s 窗口就有、对象模型
                // 到 11.8s 才给），2 秒一探会把这段等待整段拉长。
                nextWindowProbe = watch.ElapsedMilliseconds + 500;
                windowProbeFailures++;

                if (abandonOnProtectedView && AnyProtectedViewWindow(pid))
                {
                    TraceLine($"{what}：{watch.ElapsedMilliseconds}ms 时看到「受保护的视图」，这条附着路径放弃（改用 COM 打开）");
                    return null;
                }

                var bookHwnd = Com.FindWindowHandle(ExcelLaunch.WindowClasses[0], p => pid is null || p == pid);
                if (bookHwnd != IntPtr.Zero)
                {
                    byWindow = Com.AttachToHandle(bookHwnd, ExcelLaunch.WindowClasses[0], quiet: windowProbeFailures > 1);
                }
                else if (watch.ElapsedMilliseconds >= 10_000)
                {
                    // 没有工作簿窗口时才退而求其次试 XLMAIN：它出现得早，但上面取不到 NATIVEOM 的概率高
                    var mainHwnd = Com.FindWindowHandle(ExcelLaunch.WindowClasses[1], p => pid is null || p == pid);
                    if (mainHwnd != IntPtr.Zero)
                        byWindow = Com.AttachToHandle(mainHwnd, ExcelLaunch.WindowClasses[1], quiet: windowProbeFailures > 1);
                }
            }

            if (byWindow is not null && IsAlive(byWindow))
            {
                var who = pid is null ? "?" : pid.Value.ToString();
                TraceLine($"{what} 后从主窗口附着成功（pid={who}, {watch.ElapsedMilliseconds}ms）");
                return byWindow;
            }

            // 每 2 秒报一次进度：光看"未命中"分不出"Excel 没起来"还是"起来了但没登记"
            if (watch.ElapsedMilliseconds >= nextReport)
            {
                nextReport = watch.ElapsedMilliseconds + 2_000;
                var count = Process.GetProcessesByName("EXCEL").Length;
                var state = pid is int id ? (Alive(id) ? "存活" : "已退出") : "未记录";
                TraceLine($"{what}：已等 {watch.ElapsedMilliseconds}ms，ROT 和主窗口都没拿到 Excel；Excel 进程 {count} 个，目标 pid={pid?.ToString() ?? "-"} {state}");

                // 每 10 秒把"我们看得见什么"打一次：分辨"没建窗口"还是"看不见窗口"
                if (watch.ElapsedMilliseconds >= nextDump)
                {
                    nextDump = watch.ElapsedMilliseconds + 10_000;
                    var handle = "?";
                    if (pid is int target)
                    {
                        try
                        {
                            using var p = Process.GetProcessById(target);
                            handle = $"0x{p.MainWindowHandle:X}";
                        }
                        catch
                        {
                            handle = "已退出";
                        }
                    }
                    TraceLine($"  Excel 的 MainWindowHandle={handle}；{Com.DescribeWindows(focusPid: pid)}");
                }

                // 卡在对话框上是 Excel 起不来最常见的样子：框里写的才是真正原因，
                // 而标题只会是"Microsoft Excel"。看到就把它念出来，省得用户去截图。
                if (pid is int dialogPid)
                {
                    var text = Com.DialogText(dialogPid);
                    if (text is not null && text != lastDialog)
                    {
                        lastDialog = text;
                        TraceLine($"  Excel 弹了对话框：{text}");
                    }
                }
            }

            Thread.Sleep(100);
        }
        return null;
    }

    /// <summary>找已经在跑的 Excel 工作簿窗口（EXCEL7，退而求其次 XLMAIN）并附着上去，不经过 ROT。</summary>
    private static object? AttachToRunningWindow(bool quiet = false, int? onlyPid = null)
    {
        var target = onlyPid;
        var app = Com.TryAttachToWindow(ExcelLaunch.WindowClasses, pid =>
        {
            if (target is int want) return pid == want;
            try
            {
                using var p = Process.GetProcessById(pid);
                return string.Equals(p.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }, quiet);

        return app;
    }

    private static bool Alive(int pid)
    {
        try
        {
            using var p = Process.GetProcessById(pid);
            return !p.HasExited;
        }
        catch
        {
            return false;
        }
    }

    /// <summary>找 EXCEL.EXE：先问 App Paths，再问 ClickToRun 的安装目录。</summary>
    public static string? FindExcelExe() => LocateExcelExe();

    private static string? LocateExcelExe() => OfficeLocator.FindExcelExe();

    [DllImport("user32.dll")]
    private static extern int GetWindowThreadProcessId(IntPtr hWnd, out int processId);

    /// <summary>Excel 主窗口的进程号；拿不到就返回 0。</summary>
    private static int PidOf(object? app)
    {
        try
        {
            if (app is null) return 0;
            var handle = Com.Int(Com.Prop(app, "Hwnd"));
            if (handle <= 0) return 0;
            GetWindowThreadProcessId(new IntPtr(handle), out var pid);
            return pid;
        }
        catch
        {
            return 0;
        }
    }

    /// <summary>
    /// 只"看一眼有没有现成实例"，不启动、不等待。
    /// 给 <see cref="Book"/> 用：没有工作簿时快速失败，而不是替用户拉一个新 Excel。
    /// </summary>
    private object? QuickAttach()
    {
        var active = Com.TryGetActive(ProgId);
        if (active is not null && IsAlive(active))
        {
            FinishAttach(active, created: false);
            return _app;
        }

        if (active is not null)
        {
            try { Marshal.ReleaseComObject(active); } catch { }
        }

        var byWindow = AttachToRunningWindow();
        return byWindow is not null && IsAlive(byWindow) ? _app : null;
    }

    private object Book(Args args)
    {
        const string noBook = "当前没有打开的工作簿，先用 excel.open 打开一个";

        // 只有 open 知道要开哪个文件。别的 op 在没有工作簿时应当立刻报错：
        // 实测如果顺手调 App() 去拉一个新 Excel，会白等 90–150 秒才报同一句 noBook。
        var app = _app ?? QuickAttach() ?? throw new OpException(noBook);
        var want = args.Str("book");
        if (string.IsNullOrWhiteSpace(want))
        {
            try
            {
                return Com.Prop(app, "ActiveWorkbook") ?? throw new OpException(noBook);
            }
            catch (COMException)
            {
                throw new OpException(noBook);
            }
        }

        var books = Com.Prop(app, "Workbooks") ?? throw new OpException(noBook);
        var count = Com.Int(Com.Prop(books, "Count"));
        for (var i = 1; i <= count; i++)
        {
            var book = Com.Prop(books, "Item", i);
            if (book is not null && Matches(book, want)) return book;
        }

        throw new OpException($"没有打开的工作簿匹配 {want}");
    }

    private static bool Matches(object book, string want)
    {
        var name = Com.Text(Com.Prop(book, "Name")) ?? "";
        var full = Com.Text(Com.Prop(book, "FullName")) ?? "";

        if (string.Equals(name, want, StringComparison.OrdinalIgnoreCase)) return true;
        if (string.Equals(full, want, StringComparison.OrdinalIgnoreCase)) return true;

        // 允许只给不带扩展名的文件名
        var bare = Path.GetFileNameWithoutExtension(name);
        return string.Equals(bare, want, StringComparison.OrdinalIgnoreCase);
    }

    private object Sheet(Args args)
    {
        var book = Book(args);
        var name = args.Str("sheet");

        if (string.IsNullOrWhiteSpace(name))
        {
            return Com.Prop(book, "ActiveSheet") ?? throw new OpException("工作簿里没有活动工作表");
        }

        var sheets = Com.Prop(book, "Worksheets") ?? throw new OpException("取不到 Worksheets");
        try
        {
            return Com.Prop(sheets, "Item", name) ?? throw new OpException($"工作表不存在：{name}");
        }
        catch (COMException)
        {
            throw new OpException($"工作表不存在：{name}");
        }
    }

    /// <summary>
    /// delete / select 的目标表：优先 <c>sheet</c>，没写就用 <c>name</c>。
    /// 用户很自然会把目标表写成 name（pack 说明里 add/rename/delete 都提到 name），
    /// 但 rename 的 name 是"新名字"，不能当目标表用——所以只有这两个动作走这里。
    /// </summary>
    private object SheetTarget(Args args)
    {
        if (!string.IsNullOrWhiteSpace(args.Str("sheet"))) return Sheet(args);
        var name = args.Str("name");
        if (string.IsNullOrWhiteSpace(name)) return Sheet(args);

        var book = Book(args);
        var sheets = Com.Prop(book, "Worksheets") ?? throw new OpException("取不到 Worksheets");
        try
        {
            return Com.Prop(sheets, "Item", name) ?? throw new OpException($"工作表不存在：{name}");
        }
        catch (COMException)
        {
            throw new OpException($"工作表不存在：{name}");
        }
    }

    private static object Range(object sheet, string address)
    {
        if (string.IsNullOrWhiteSpace(address)) throw new OpException("缺少 range");
        try
        {
            return Com.Prop(sheet, "Range", address) ?? throw new OpException($"区域无效：{address}");
        }
        catch (COMException)
        {
            throw new OpException($"区域无效：{address}（示例 A1:C10）");
        }
    }

    private static (int Rows, int Cols) RangeDims(object range) =>
        (Com.Int(Com.Prop(Com.Prop(range, "Rows")!, "Count")),
         Com.Int(Com.Prop(Com.Prop(range, "Columns")!, "Count")));

    // ---------- ops ----------

    private OpOutcome Open(Args args)
    {
        var raw = args.StrReq("path");
        var path = Path.GetFullPath(HtaPaths.Expand(raw));
        var create = args.Bool("create");
        var readOnly = args.Bool("read_only");
        var allowDirty = args.Bool("allow_dirty");

        var existed = File.Exists(path);

        // template：用户自己的模板（放在 Templates.Dir 里，按名字取），先落成一份实体工作簿再打开。
        // 只在新建时用；目标已存在必须显式 overwrite，免得把别人的簿顺手覆盖掉。
        string? templatePath = null;
        if (args.Str("template") is { Length: > 0 } template)
        {
            templatePath = Templates.Resolve(template, "excel");
            if (existed && !args.Bool("overwrite"))
                throw new OpException($"目标已存在：{path}（要用模板覆盖请加 \"overwrite\": true）");
        }

        if (!existed && !create && templatePath is null)
            throw new OpException($"文件不存在：{path}（要新建请传 \"create\": true）");

        // 从网上下载/邮件里另存的文件带「网络标记」，Excel 会把它塞进受保护的视图：
        // COM 里看不到这份工作簿，后面的 write/save 全部报「没有打开的工作簿」。
        // unblock=true 才替用户去掉标记（等于说「这个文件我信」），默认只报告不处理。
        var motw = existed && Motw.HasMark(path);
        var unblocked = false;
        if (motw && args.Bool("unblock"))
        {
            var zone = Motw.ZoneId(path);
            unblocked = Motw.Clear(path);
            TraceLine($"去掉网络标记（ZoneId={zone?.ToString() ?? "?"}）：{path}");
            motw = !unblocked;
        }

        if (templatePath is not null)
        {
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            try
            {
                File.Copy(templatePath, path, overwrite: true);
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new OpException($"写不了 {path}：{ex.Message}{Integrity.Hint()}");
            }
        }
        else if (!existed)
        {
            // 不用 Workbooks.Add()：不少机器上它会被 Office 许可状态或系统策略挡掉（典型是 0x800A03EC）。
            // 直接落一份内置空白工作簿再打开，路径确定、也不依赖用户的默认模板。
            // 注意要在启动 Excel 之前写：带文档启动时 Excel 会立刻去读这个文件。
            var directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            try
            {
                File.WriteAllBytes(path, BlankWorkbook());
            }
            catch (UnauthorizedAccessException ex)
            {
                throw new OpException($"写不了 {path}：{ex.Message}{Integrity.Hint()}");
            }
        }

        var app = Acquire(path);
        var books = WorkbooksOf(app);

        var existing = FindOpen(app, path);

        // 带文档启动时，Excel 可能把文件放进"受保护的视图"（标题栏会显示「受保护的视图」）：
        // 那种窗口里的工作簿不在 Workbooks 里，后面的 write/sort 全部会报"没有打开的工作簿"。
        // 先按文件名找到那个窗口，启用编辑，再重新找一次。
        if (existing is null && LeaveProtectedView(app, path))
            existing = FindOpen(app, path);
        if (existing is not null)
        {
            var saved = Com.Bool(Com.Prop(existing, "Saved"));
            if (saved is false && !allowDirty)
                throw new OpException($"{Path.GetFileName(path)} 已打开且有未保存改动，可能与你即将执行的操作冲突。确认无碍请加 \"allow_dirty\": true");
            // 带文档启动时这份簿就是我们自己拉起来的（_launchedPid 记着那个进程）：
            // FindOpen 命中只能说明"已经开着"，不能说明是用户开的。不登记归属的话，
            // 收尾时谁都不会关它，桌面上就多一个窗口——冷启动那条任务最容易踩到。
            if (IsFromOurLaunch(app)) TrackOwned(existing);
            Com.Run(existing, "Activate");
            return OpOutcome.Of(new { book = Com.Text(Com.Prop(existing, "Name")), path, opened = "attached" });
        }

        object? book = null;
        var retried = false;
        while (true)
        {
            try
            {
                // UpdateLinks:0 —— 不去更新外部链接。带链接的工作簿默认会弹"是否更新"或静默重算，
                // 在自动化里既可能是几秒的等待，也可能直接卡死；我们只关心单元格里的现值。
                book = Com.Run(books, "Open", path, 0, readOnly);
                break;
            }
            catch (Exception ex) when (!retried)
            {
                // 这个实例打不开工作簿（可能是低完整性进程、半死的空壳、受保护视图的空壳、
                // 或者上一次跑崩留下的）。先别怀疑文件和参数——换一个干净的实例再来一次。
                // 我们起的那个要顺手关掉，否则它就成了孤儿。
                retried = true;
                TraceLine($"Workbooks.Open 在现有实例上失败（{OpEngine.Describe(ex)}），换成新实例重试");
                QuitOwnInstance();
                ResetCom();
                app = App(forceCreate: true);
                books = Com.Prop(app, "Workbooks") ?? throw new OpException("取不到 Workbooks");
            }
        }

        if (book is null) throw new OpException($"打开失败：{path}");

        var openedFull = Com.Text(Com.Prop(book, "FullName"));
        _openedBooks.Add(string.IsNullOrEmpty(openedFull) ? path : openedFull);

        return OpOutcome.Of(
            new
            {
                book = Com.Text(Com.Prop(book, "Name")),
                path,
                opened = templatePath is not null ? "template" : existed ? "open" : "created",
                template = templatePath is null ? null : Path.GetFileName(templatePath),
                motw,
                unblocked,
            },
            diff: templatePath is not null
                ? $"按模板 {Path.GetFileName(templatePath)} 新建工作簿 {Path.GetFileName(path)}"
                : $"{(existed ? "打开" : "新建")}工作簿 {Path.GetFileName(path)}");
    }

    /// <summary>这个实例是不是"本进程带文档启动"拉起来的那一个。</summary>
    private bool IsFromOurLaunch(object app)
    {
        if (_launchedPid is not int launched || launched == 0) return false;
        var actual = PidOf(app);
        return actual != 0 && actual == launched;
    }

    /// <summary>把一份"其实是我们打开的"工作簿记进归属名单（收尾要关它）。</summary>
    private void TrackOwned(object book)
    {
        try
        {
            var full = Com.Text(Com.Prop(book, "FullName")) ?? "";
            if (full.Length == 0) return;
            if (_openedBooks.Any(x => string.Equals(x, full, StringComparison.OrdinalIgnoreCase))) return;
            _openedBooks.Add(full);
            TraceLine($"这份工作簿是本进程启动 Excel 时打开的，记进本次归属：{Path.GetFileName(full)}");
        }
        catch (Exception ex)
        {
            TraceLine($"登记工作簿归属失败：{ex.Message}");
        }
    }

    /// <summary>
    /// 取 Workbooks。附着来的实例可能是上一个 hta 进程留下的半死对象：连 IDispatch 都没有，
    /// 或者正在退出。这种时候拿 Workbooks 会直接抛，别把它当成 excel.open 的参数错误——
    /// 丢掉这个实例、新起一个再来。
    /// </summary>
    private object WorkbooksOf(object app)
    {
        try
        {
            return Com.Prop(app, "Workbooks") ?? throw new OpException("取不到 Workbooks");
        }
        catch (Exception ex) when (ex is COMException or InvalidCastException or NotSupportedException)
        {
            TraceLine($"附着的实例连 Workbooks 都取不到（{OpEngine.Describe(ex)}），换成新实例");
            QuitOwnInstance();
            ResetCom();
            return Com.Prop(App(forceCreate: true), "Workbooks") ?? throw new OpException("取不到 Workbooks");
        }
    }

    /// <summary>给这个文档拿一个 Excel 实例：优先"带文档启动"，其次复用/附着，最后 CoCreateInstance。</summary>
    private object Acquire(string path)
    {
        if (_app is not null)
        {
            CloseScratch();
            return _app;
        }

        // 内存里没有任何 Excel 实例：带文档启动是最快的一条路——Excel 自己把工作簿打开，
        // 我们只需要从它的 EXCEL7 窗口附着上去（实测 1.7 秒出窗口 vs 裸启动等 60 秒）。
        if (Process.GetProcessesByName("EXCEL").Length == 0)
        {
            var launched = LaunchAndAttach(path);
            if (launched is not null)
            {
                CloseScratch();
                return launched;
            }

            // 起的那个附着不上：别再让 App() 把同一个 90 秒预算再等一遍，直接要一个新实例兜底
            TraceLine("带文档启动没能附着，退回 CoCreateInstance");
            return App(forceCreate: true);
        }

        var app = App();
        CloseScratch();
        return app;
    }

    /// <summary>关掉预热用的工作簿（它只是为了"带着文档启动"，真正的文档由调用方打开）。</summary>
    private void CloseScratch()
    {
        var scratch = _scratchPath;
        if (scratch is null || _app is null) return;
        _scratchPath = null;

        try
        {
            var book = FindOpen(_app, scratch);
            if (book is not null)
            {
                Com.Run(book, "Close", false);
                TraceLine($"关掉预热工作簿 {Path.GetFileName(scratch)}");
            }
        }
        catch (Exception ex)
        {
            TraceLine($"关掉预热工作簿失败：{ex.Message}");
        }

        try { File.Delete(scratch); } catch { /* 文件被占着就留着，下次预热会覆盖 */ }
    }

    private object? FindOpen(object app, string path)
    {
        var books = Com.Prop(app, "Workbooks");
        if (books is null) return null;
        var count = Com.Int(Com.Prop(books, "Count"));
        for (var i = 1; i <= count; i++)
        {
            var book = Com.Prop(books, "Item", i);
            if (book is null) continue;
            var full = Com.Text(Com.Prop(book, "FullName")) ?? "";
            if (string.Equals(full, path, StringComparison.OrdinalIgnoreCase)) return book;
        }
        return null;
    }

    /// <summary>
    /// 把"受保护的视图"里的这个文件拽出来（启用编辑）。
    /// Excel 从别的程序手里打开本地文件时经常进受保护视图：那个窗口里的工作簿不在
    /// <c>Workbooks</c> 里，读写会全部失败。返回是否真的动过某个窗口。
    /// </summary>
    private bool LeaveProtectedView(object app, string path)
    {
        var changed = false;
        var wanted = Path.GetFileName(path);
        try
        {
            var windows = Com.Prop(app, "ProtectedViewWindows");
            if (windows is null) return false;
            var count = Com.Int(Com.Prop(windows, "Count"));
            if (count > 0) TraceLine($"受保护的视图里有 {count} 个窗口，找 {wanted}");
            for (var i = 1; i <= count; i++)
            {
                var window = Com.Prop(windows, "Item", i);
                if (window is null) continue;

                var source = Com.Text(Com.Prop(window, "SourceName"))
                             ?? Com.Text(Com.Prop(window, "SourcePath"))
                             ?? "";
                if (!source.Contains(wanted, StringComparison.OrdinalIgnoreCase)) continue;

                TraceLine($"受保护的视图：对 {wanted} 启用编辑");
                Com.Run(window, "Edit");
                changed = true;
            }
        }
        catch (Exception ex)
        {
            // 没有受保护视图（老版本 Excel / 已经启用过）会在这里抛，属于正常情况
            TraceLine($"检查受保护的视图失败（不影响继续）：{ex.Message}");
        }

        return changed;
    }

    private OpOutcome Info(Args args)
    {
        var book = Book(args);
        var sheets = Com.Prop(book, "Worksheets");
        var names = new List<string>();
        if (sheets is not null)
        {
            var count = Com.Int(Com.Prop(sheets, "Count"));
            for (var i = 1; i <= count; i++)
            {
                var sheet = Com.Prop(sheets, "Item", i);
                var name = Com.Text(Com.Prop(sheet!, "Name"));
                if (!string.IsNullOrEmpty(name)) names.Add(name!);
            }
        }

        return OpOutcome.Of(new
        {
            book = Com.Text(Com.Prop(book, "Name")),
            path = Com.Text(Com.Prop(book, "FullName")),
            saved = Com.Bool(Com.Prop(book, "Saved")),
            sheets = names,
            active = Com.Text(Com.Prop(Com.Prop(book, "ActiveSheet")!, "Name")),
        });
    }

    private OpOutcome Read(Args args)
    {
        var sheet = Sheet(args);
        var address = args.Str("range") ?? "A1";
        var range = Range(sheet, address);

        // Value2 把错误值读成 HRESULT 数字（#DIV/0! = -2146826281），译回 Excel 的文字再回。
        var rows = ExcelErrors.MapRows(Matrix.ToJagged(Com.Prop(range, "Value2")));
        var (r, c) = Matrix.Dims(rows);

        return OpOutcome.Of(new
        {
            sheet = Com.Text(Com.Prop(sheet, "Name")),
            range = Com.Text(Com.Prop(range, "Address")),
            dims = new[] { r, c },
            rows,
        });
    }

    private OpOutcome Write(Args args)
    {
        var values = args.Matrix("values");
        if (values is null || values.Length == 0) throw new OpException("缺少 values（二维数组）");

        var sheet = Sheet(args);
        var address = args.StrReq("range");
        var range = Range(sheet, address);

        var (wantRows, wantCols) = Matrix.Dims(values);
        var (haveRows, haveCols) = RangeDims(range);
        if (wantRows != haveRows || wantCols != haveCols)
            throw new OpException($"values 是 {wantRows}x{wantCols}，range {address} 是 {haveRows}x{haveCols}，尺寸必须一致");

        Com.Set(range, "Value2", Matrix.ToComArray(values));

        return OpOutcome.Of(
            new { range = address, rows = wantRows, cols = wantCols },
            diff: $"写入 {address} {wantRows}x{wantCols}");
    }

    /// <summary>
    /// 受控通用出口：从 Application 逐级取成员（可带参数），最后可选调一个方法或设一个属性。
    /// 规格与拒绝名单在 <see cref="ComSpec"/>，这里只负责走 COM 与把返回值转成 JSON。
    /// </summary>
    private OpOutcome ComOp(Args args)
    {
        var spec = ComSpec.Parse(args);
        const string noApp = "当前没有可用的 Excel 实例，先用 excel.open 打开一个工作簿";

        var app = _app ?? QuickAttach() ?? throw new OpException(noApp);

        object? current = app;
        foreach (var step in spec.Steps)
        {
            current = Step(current!, step)
                      ?? throw new OpException($"路径断在 {step.Get}：返回了 null（{spec.Describe()}）");
        }

        if (current is null) throw new OpException($"路径走到 null（{spec.Describe()}）");

        if (spec.Set is { } set)
        {
            Com.Set(current, set.Name, set.Value);
            TraceLine($"com：{spec.Describe()}");
            return OpOutcome.Of(
                new { path = spec.Describe(), set = set.Name, value = PlainValue(set.Value) },
                diff: $"excel.com 设置 {set.Name}");
        }

        var result = spec.Call is { } call ? InvokeMember(current, call) : current;
        TraceLine($"com：{spec.Describe()}");
        return OpOutcome.Of(new { path = spec.Describe(), value = PlainValue(result) });
    }

    /// <summary>
    /// 取一步：先按属性取，属性不存在再按方法调。
    /// <para>
    /// VBA 里不带括号的成员调用既是属性也是方法，<c>ActiveSheet.ChartObjects.Count</c> 就是这么写的；
    /// 但晚期绑定必须二选一，<c>ChartObjects</c> 只按属性取会得到 DISP_E_MEMBERNOTFOUND。
    /// </para>
    /// </summary>
    private static object? Step(object target, ComStep step)
    {
        try
        {
            return Com.Prop(target, step.Get, step.Args);
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x80020003)
        {
            return Com.Run(target, step.Get, step.Args);
        }
    }

    /// <summary>
    /// 先按方法调、再按带参属性取。<c>Range.Item(2,1)</c> / <c>Cells.Item(…)</c> 这类在 COM 里是
    /// <c>get_Item</c> 属性，按方法调会得到 DISP_E_MEMBERNOTFOUND；反过来 <c>AutoFit</c> 是方法。
    /// </summary>
    private static object? InvokeMember(object target, ComCall call)
    {
        try
        {
            return Com.Run(target, call.Name, call.Args);
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x80020003)
        {
            return Com.Prop(target, call.Name, call.Args);
        }
    }

    /// <summary>COM 返回值转成能 JSON 的形状：标量原样、数组转行优先、对象只给个名字。</summary>
    private static object? PlainValue(object? value)
    {
        if (value is null) return null;
        if (value is Array arr) return Matrix.ToJagged(arr);
        if (Marshal.IsComObject(value))
        {
            // 尽量给个能认出来的名字：Range 用 Address、Shape/Chart/Sheet 用 Name。
            foreach (var probe in new[] { "Name", "Address", "Text" })
            {
                try
                {
                    var text = Com.Text(Com.Prop(value, probe)) ?? "";
                    if (text.Length > 0) return new { comObject = text };
                }
                catch { /* 这个对象没这个属性，换下一个 */ }
            }

            return new { comObject = value.GetType().Name.Replace("__ComObject", "COM 对象") };
        }

        return value;
    }

    private OpOutcome Sort(Args args)
    {
        var sheet = Sheet(args);
        var address = args.StrReq("range");
        var range = Range(sheet, address);
        var by = args.Str("by") ?? "A";
        var descending = args.Bool("desc");
        var header = args.Bool("header", true);
        var allowFormula = args.Bool("allow_formula");

        if (Com.Bool(Com.Prop(range, "HasFormula")) != false && !allowFormula)
            throw new OpException($"{address} 含公式或混合内容，排序会把公式变成值。确认无碍请加 \"allow_formula\": true");

        var rows = Matrix.ToJagged(Com.Prop(range, "Value2"));
        if (rows.Length == 0) throw new OpException($"{address} 是空区域");

        var width = rows[0].Length;
        var column = -1;
        try { column = Matrix.ColumnIndex(by); } catch (OpException) { /* 不是列字母，按表头文字找 */ }
        if (column < 0 && header) column = ColumnByHeader(by, rows[0], width);
        if (column < 0 || column >= width)
            throw new OpException($"排序键 {by} 既不是列字母也不是表头文字（区域宽 {width} 列，表头：{string.Join(" / ", rows[0].Select(v => Convert.ToString(v) ?? ""))}）");

        object?[]? head = null;
        var body = rows;
        if (header && rows.Length > 1)
        {
            head = rows[0];
            body = rows[1..];
        }

        var sorted = Matrix.SortRows(body, column, descending);
        if (head is not null) sorted = new[] { head }.Concat(sorted).ToArray();

        Com.Set(range, "Value2", Matrix.ToComArray(sorted));

        return OpOutcome.Of(
            new { range = address, rows = sorted.Length, by, desc = descending },
            diff: $"排序 {address}（{sorted.Length} 行，按 {by} {(descending ? "降序" : "升序")}）");
    }

    /// <summary>把表头文字换成列序号（0 起）；找不到返回 -1。</summary>
    private static int ColumnByHeader(string name, object?[] header, int width)
    {
        var want = name.Trim();
        for (var i = 0; i < Math.Min(header.Length, width); i++)
            if (string.Equals((Convert.ToString(header[i]) ?? "").Trim(), want, StringComparison.OrdinalIgnoreCase))
                return i;
        return -1;
    }

    /// <summary>去重：按 keys 指定的列（字母，逗号分隔）删除重复行。返回删除后剩余行数。</summary>
    private OpOutcome Dedupe(Args args)
    {
        var sheet = Sheet(args);
        var address = args.StrReq("range");
        var range = Range(sheet, address);
        var header = args.Bool("header", true);

        var firstColumn = Com.Int(Com.Prop(range, "Column"));
        var width = Com.Int(Com.Prop(Com.Prop(range, "Columns")!, "Count"));
        var keyLetters = (args.Str("keys") ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        var headRow = Matrix.ToJagged(Com.Prop(range, "Value2")).FirstOrDefault() ?? Array.Empty<object?>();
        var keys = keyLetters
            .Select(k =>
            {
                try { return Matrix.ColumnIndex(k) - firstColumn + 2; }
                catch (OpException) { return ColumnByHeader(k, headRow, width) + 1; }
            })
            .Where(i => i >= 1 && i <= width)
            .ToArray();
        if (keys.Length == 0)
            throw new OpException($"keys 必填：按哪些列去重，例如 keys=\"A,B\"，也可以直接写表头文字（当前表头：{string.Join(" / ", headRow.Select(v => Convert.ToString(v) ?? ""))}）");

        Com.Run(range, "RemoveDuplicates", keys.Cast<object>().ToArray(), header ? 1 : 0);

        var used = Com.Int(Com.Prop(Com.Prop(Com.Prop(sheet, "UsedRange")!, "Rows")!, "Count")) - (header ? 1 : 0);
        return OpOutcome.Of(
            new { range = address, keys = string.Join(",", keyLetters), header, rows = used },
            diff: $"去重 {address}（按 {string.Join(",", keyLetters)}，剩 {used} 行数据）");
    }

    /// <summary>工作表管理：add / rename / delete / select。</summary>
    private OpOutcome SheetAction(Args args)
    {
        var action = (args.Str("action") ?? "add").Trim().ToLowerInvariant();
        var book = Book(args);
        var sheets = Com.Prop(book, "Worksheets") ?? throw new OpException("取不到 Worksheets");

        switch (action)
        {
            case "add":
            {
                var name = args.StrReq("name");
                if (SheetNames(sheets).Any(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase)))
                    throw new OpException($"工作表已存在：{name}");

                var count = Com.Int(Com.Prop(sheets, "Count"));
                var last = Com.Prop(sheets, "Item", count);
                var created = Com.Run(sheets, "Add", Type.Missing, last, Type.Missing, Type.Missing)
                              ?? throw new OpException("新增工作表失败");
                Com.Set(created, "Name", name);
                return OpOutcome.Of(new { action, sheet = name }, diff: $"新增工作表 {name}");
            }

            case "rename":
            {
                var target = Sheet(args);
                var name = args.StrReq("name");
                var old = Com.Text(Com.Prop(target, "Name"));
                Com.Set(target, "Name", name);
                return OpOutcome.Of(new { action, old, name }, diff: $"工作表 {old} 改名为 {name}");
            }

            case "delete":
            {
                var target = SheetTarget(args);
                var name = Com.Text(Com.Prop(target, "Name"));
                if (Com.Int(Com.Prop(sheets, "Count")) <= 1)
                    throw new OpException("工作簿至少保留一个工作表，不能删最后一个");

                var app = Com.Prop(book, "Application") ?? throw new OpException("取不到 Application");
                var alerts = Com.Bool(Com.Prop(app, "DisplayAlerts"));
                Com.Set(app, "DisplayAlerts", false);
                try
                {
                    Com.Run(target, "Delete");
                }
                finally
                {
                    Com.Set(app, "DisplayAlerts", alerts ?? true);
                }

                return OpOutcome.Of(new { action, sheet = name }, diff: $"删除工作表 {name}");
            }

            case "select":
            {
                var target = SheetTarget(args);
                Com.Run(target, "Activate");
                return OpOutcome.Of(
                    new { action, sheet = Com.Text(Com.Prop(target, "Name")) },
                    diff: $"切换到工作表 {Com.Text(Com.Prop(target, "Name"))}");
            }

            case "list":
            {
                var names = SheetNames(sheets);
                var active = Com.Prop(book, "ActiveSheet") is { } current
                    ? Com.Text(Com.Prop(current, "Name"))
                    : null;
                return OpOutcome.Of(
                    new { action, sheets = names, active },
                    diff: $"工作表（{names.Count}）：{string.Join("、", names)}");
            }

            default:
                throw new OpException($"sheet 的 action 只能是 add / rename / delete / select / list，实际 {action}");
        }
    }

    private static List<string> SheetNames(object sheets)
    {
        var names = new List<string>();
        var count = Com.Int(Com.Prop(sheets, "Count"));
        for (var i = 1; i <= count; i++)
        {
            var sheet = Com.Prop(sheets, "Item", i);
            var name = Com.Text(Com.Prop(sheet!, "Name"));
            if (!string.IsNullOrEmpty(name)) names.Add(name!);
        }

        return names;
    }

    /// <summary>重算工作簿；给了 range 就只重算那块并读回结果。</summary>
    private OpOutcome Calc(Args args)
    {
        var book = Book(args);
        var address = args.Str("range");
        if (string.IsNullOrWhiteSpace(address))
        {
            var app = Com.Prop(book, "Application") ?? throw new OpException("取不到 Application");
            Com.Run(app, "Calculate");
            return OpOutcome.Of(new { calculated = true, scope = "book" }, diff: "重算工作簿");
        }

        var range = Range(Sheet(args), address);
        Com.Run(range, "Calculate");
        var rows = ExcelErrors.MapRows(Matrix.ToJagged(Com.Prop(range, "Value2")));
        var (r, c) = Matrix.Dims(rows);

        return OpOutcome.Of(
            new { calculated = true, scope = "range", range = address, dims = new[] { r, c }, rows },
            diff: $"重算 {address} 并读回 {r}x{c}");
    }

    /// <summary>单元格格式：粗斜体、字号、字色、填充、数字格式、换行、对齐。</summary>
    private OpOutcome Format(Args args)
    {
        var range = Range(Sheet(args), args.StrReq("range"));
        var applied = new List<string>();

        if (args.Has("bold"))
        {
            Com.Set(Com.Prop(range, "Font")!, "Bold", args.Bool("bold"));
            applied.Add($"bold={args.Bool("bold")}");
        }

        if (args.Has("italic"))
        {
            Com.Set(Com.Prop(range, "Font")!, "Italic", args.Bool("italic"));
            applied.Add($"italic={args.Bool("italic")}");
        }

        if (args.Has("size"))
        {
            var size = args.Int("size");
            if (size is < 1 or > 409) throw new OpException($"字号超出范围：{size}");
            Com.Set(Com.Prop(range, "Font")!, "Size", size);
            applied.Add($"size={size}");
        }

        var fontColor = ExcelSpec.Color(args.Str("color"));
        if (fontColor is not null)
        {
            Com.Set(Com.Prop(range, "Font")!, "Color", fontColor.Value);
            applied.Add("color");
        }

        var fill = ExcelSpec.Color(args.Str("bg"));
        if (fill is not null)
        {
            var interior = Com.Prop(range, "Interior") ?? throw new OpException("取不到 Interior");
            Com.Set(interior, "Color", fill.Value);
            applied.Add("bg");
        }

        var numberFormat = args.Str("number_format");
        if (!string.IsNullOrWhiteSpace(numberFormat))
        {
            Com.Set(range, "NumberFormat", numberFormat);
            applied.Add($"number_format={numberFormat}");
        }

        if (args.Has("wrap"))
        {
            Com.Set(range, "WrapText", args.Bool("wrap"));
            applied.Add($"wrap={args.Bool("wrap")}");
        }

        var (h, v) = ExcelSpec.Align(args.Str("align"));
        if (h is not null)
        {
            Com.Set(range, "HorizontalAlignment", h.Value);
            applied.Add($"align_h={h}");
        }

        if (v is not null)
        {
            Com.Set(range, "VerticalAlignment", v.Value);
            applied.Add($"align_v={v}");
        }

        // 边框：thin/medium/thick/double/none，四边同款（财报表格用）
        var border = args.Str("border")?.Trim().ToLowerInvariant();
        if (!string.IsNullOrEmpty(border))
        {
            var borders = Com.Prop(range, "Borders") ?? throw new OpException("取不到 Borders");
            if (border == "none")
            {
                Com.Set(borders, "LineStyle", -4142); // xlNone
            }
            else
            {
                var weight = border switch
                {
                    "thin" => 2,      // xlThin
                    "medium" => -4138, // xlMedium
                    "thick" => 4,     // xlThick
                    "double" => -4119, // xlDouble（配 LineStyle=xlDouble 才好看）
                    _ => throw new OpException($"border 只支持 thin/medium/thick/double/none：{border}"),
                };
                Com.Set(borders, "Weight", weight);
                Com.Set(borders, "LineStyle", border == "double" ? -4119 : 1);
            }
            applied.Add($"border={border}");
        }

        if (applied.Count == 0)
            throw new OpException("format 至少给一个参数：bold/italic/size/color/bg/number_format/wrap/align/border");

        return OpOutcome.Of(
            new { range = args.Str("range"), applied },
            diff: $"格式 {args.Str("range")}（{string.Join("，", applied)}）");
    }

    /// <summary>条件格式：单元格值比较或公式表达式，套用填充/字色/加粗。</summary>
    private OpOutcome CondFormat(Args args)
    {
        var range = Range(Sheet(args), args.StrReq("range"));
        if (args.Bool("clear"))
        {
            Com.Run(Com.Prop(range, "FormatConditions")!, "Delete");
            return OpOutcome.Of(new { range = args.Str("range"), cleared = true }, diff: $"清空 {args.Str("range")} 的条件格式");
        }

        var rule = (args.Str("rule") ?? "greater").Trim().ToLowerInvariant();
        object formatCondition;
        var conditions = Com.Prop(range, "FormatConditions") ?? throw new OpException("取不到 FormatConditions");

        if (rule == "formula")
        {
            var formula = args.StrReq("formula");
            formatCondition = Com.Run(conditions, "Add", 2, Type.Missing, formula, Type.Missing)
                              ?? throw new OpException("添加条件格式失败");
        }
        else
        {
            var op = ExcelSpec.CondOperator(rule, args.Has("value2"));
            if (op is 1 or 2)
            {
                var v1 = args.Str("value") ?? throw new OpException("between 需要 value");
                var v2 = args.Str("value2") ?? throw new OpException("between 需要 value2");
                formatCondition = Com.Run(conditions, "Add", 1, op, v1, v2)
                                  ?? throw new OpException("添加条件格式失败");
            }
            else
            {
                var v1 = args.Str("value") ?? throw new OpException($"{rule} 需要 value");
                formatCondition = Com.Run(conditions, "Add", 1, op, v1, Type.Missing)
                                  ?? throw new OpException("添加条件格式失败");
            }
        }

        var fill = ExcelSpec.Color(args.Str("fill"));
        if (fill is not null)
            Com.Set(Com.Prop(formatCondition, "Interior")!, "Color", fill.Value);

        var fontColor = ExcelSpec.Color(args.Str("color"));
        if (fontColor is not null)
            Com.Set(Com.Prop(formatCondition, "Font")!, "Color", fontColor.Value);

        if (args.Has("bold"))
            Com.Set(Com.Prop(formatCondition, "Font")!, "Bold", args.Bool("bold"));

        var count = Com.Int(Com.Prop(conditions, "Count"));
        return OpOutcome.Of(
            new { range = args.Str("range"), rule, count },
            diff: $"条件格式 {args.Str("range")}（{rule}，共 {count} 条）");
    }

    /// <summary>插入图表。range 是数据源（含表头），at 是左上角单元格，type 见 ExcelSpec.ChartType。</summary>
    private OpOutcome Chart(Args args)
    {
        var sheet = Sheet(args);
        var source = Range(sheet, args.StrReq("range"));
        var at = Range(sheet, args.Str("at") ?? "H2");
        var type = ExcelSpec.ChartType(args.Str("type"));
        var width = args.Int("width", 420);
        var height = args.Int("height", 280);
        if (width is < 100 or > 4000 || height is < 80 or > 4000)
            throw new OpException($"图表尺寸不合常理：{width}x{height}");

        var left = Com.Prop(at, "Left") ?? 0;
        var top = Com.Prop(at, "Top") ?? 0;
        var shapes = Com.Prop(sheet, "Shapes") ?? throw new OpException("取不到 Shapes");

        // 新插图表偶尔会拿到半初始化的图表对象：不等一下，紧接着取 ChartTitle 会随机报
    // 「该对象无标题」或「该对象不再有效」（实测约 1/3 复现，加 trace 变慢就消失）。
    // 三重兜底：插入后稍等 → 设标题带重试 → 整张图删了重插（最多 3 次）。
    for (var attempt = 1; ; attempt++)
    {
        var shape = Com.Run(shapes, "AddChart2", -1, type, left, top, width, height)
                    ?? throw new OpException("插入图表失败");
        TraceLine($"chart: AddChart2 返回 shape，type={type}（第 {attempt} 次）");
        Thread.Sleep(250);
        var chart = Com.Prop(shape, "Chart") ?? throw new OpException("取不到 Chart 对象");
        TraceLine("chart: 拿到 Chart");

        try
        {
            // byColumns=true → SetSourceData(PlotBy:=xlColumns)，饼图必须这样才是「一个系列多个扇区」
            if (args.Bool("byColumns")) Com.Run(chart, "SetSourceData", source, 2);
            else Com.Run(chart, "SetSourceData", source);
            TraceLine("chart: SetSourceData 完成");

            var title = args.Str("title");
            if (!string.IsNullOrWhiteSpace(title))
            {
                var hasTitle = false;
                for (var t = 0; t < 4 && !hasTitle; t++)
                {
                    Com.Set(chart, "HasTitle", true);
                    hasTitle = Com.Bool(Com.Prop(chart, "HasTitle")) == true;
                    if (!hasTitle) Thread.Sleep(100 * (t + 1));
                }
                if (!hasTitle)
                {
                    // SetElement(2)=标题在图上方，能把标题对象造出来
                    Com.Run(chart, "SetElement", 2);
                    hasTitle = Com.Bool(Com.Prop(chart, "HasTitle")) == true;
                }
                if (!hasTitle) throw new OpException("图表标题没能打开（Excel 没接受 HasTitle）");

                // 回读 HasTitle=True 却仍可能「该对象无标题」：标题对象是异步造出来的
                for (var t = 1; ; t++)
                {
                    try
                    {
                        Com.Set(Com.Prop(chart, "ChartTitle")!, "Text", title);
                        break;
                    }
                    catch (COMException ex) when (t < 6)
                    {
                        TraceLine($"chart: 设标题第 {t} 次失败 {OpEngine.Describe(ex)}");
                        Thread.Sleep(150 * t);
                    }
                }
            }

            ApplyChartExtras(chart, args);

            var series = Com.Int(Com.Prop(Com.Prop(chart, "SeriesCollection")!, "Count"));
            return OpOutcome.Of(
                new { chart = title, type = args.Str("type"), at = args.Str("at") ?? "H2", series, width, height, style = args.Int("style", 0), legend = args.Str("legend"), dataLabels = args.Bool("data_labels") },
                diff: $"插入图表 {title ?? "(无标题)"}（{series} 个系列）");
        }
        catch (Exception ex) when (attempt < 3 && ex is COMException or OpException)
        {
            TraceLine($"chart: 第 {attempt} 次建图失败 {OpEngine.Describe(ex)}，删掉重来");
            try { Com.Run(shape, "Delete"); } catch { }
            Thread.Sleep(400 * attempt);
        }
    }
}

    /// <summary>列宽：autofit，或 cols + width 统一宽度，或 widths 逐列指定（{"A":22,"B":14}）。</summary>
    private OpOutcome Width(Args args)
    {
        var sheet = Sheet(args);
        var autofit = args.Bool("autofit", true);
        var widths = new List<object>();

        var raw = args.Raw("widths");
        if (raw.ValueKind == JsonValueKind.Object)
        {
            var map = ExcelSpec.WidthMap(raw);
            if (map.Count == 0) throw new OpException("widths 是空对象，至少要给一列");
            foreach (var (column, width) in map)
            {
                Com.Set(Com.Prop(Com.Prop(sheet, "Columns", column)!, "EntireColumn")!, "ColumnWidth", width);
                widths.Add($"{ExcelSpec.ColumnName(column)}={width}");
            }
            autofit = false;
        }
        else
        {
            var cols = ExcelSpec.Columns(args.Str("cols") ?? "A:Z");
            foreach (var column in cols)
            {
                var col = Com.Prop(sheet, "Columns", column);
                if (autofit)
                {
                    Com.Run(Com.Prop(col!, "EntireColumn")!, "AutoFit");
                    continue;
                }

                var width = args.Int("width", 12);
                if (width is < 1 or > 255) throw new OpException($"列宽超出范围：{width}");
                Com.Set(Com.Prop(col!, "EntireColumn")!, "ColumnWidth", width);
                widths.Add($"{column}={width}");
            }
        }

        return OpOutcome.Of(
            new { cols = args.Str("cols"), autofit, widths },
            diff: autofit ? $"列宽自适应 {args.Str("cols")}" : $"列宽 {string.Join("，", widths)}");
    }

    /// <summary>合并单元格（可选居中）。</summary>
    private OpOutcome Merge(Args args)
    {
        var sheet = Sheet(args);
        var range = Range(sheet, args.StrReq("range"));
        Com.Run(range, "Merge", args.Bool("across") ? 1 : 0);
        if (args.Bool("center"))
        {
            Com.Set(range, "HorizontalAlignment", -4108); // xlCenter
            Com.Set(range, "VerticalAlignment", -4108);
        }
        return OpOutcome.Of(
            new { sheet = Com.Text(Com.Prop(sheet, "Name")), range = args.StrReq("range") },
            diff: $"合并 {args.StrReq("range")}");
    }

    /// <summary>冻结窗格：cell=A2 冻结首行，cell=B2 冻结首行+首列。</summary>
    private OpOutcome Freeze(Args args)
    {
        var sheet = Sheet(args);
        var cell = Range(sheet, args.Str("cell") ?? "A2");
        var row = Com.Int(Com.Prop(cell, "Row"));
        var column = Com.Int(Com.Prop(cell, "Column"));

        Com.Run(sheet, "Activate");
        var book = Com.Prop(sheet, "Parent") ?? throw new OpException("取不到 Parent");
        var app = Com.Prop(book, "Application") ?? throw new OpException("取不到 Application");
        var window = Com.Prop(app, "ActiveWindow") ?? throw new OpException("取不到活动窗口");

        // 窗口没被激活时 FreezePanes 会按错误的「当前格/滚动位置」重算分割线，
        // 所以先把窗口和活动格都摆正，再设分割线。
        Com.Run(window, "Activate");
        Com.Set(window, "FreezePanes", false);
        Com.Run(app, "Goto", cell, false);
        Com.Set(window, "SplitRow", Math.Max(0, row - 1));
        Com.Set(window, "SplitColumn", Math.Max(0, column - 1));
        Com.Set(window, "FreezePanes", true);

        return OpOutcome.Of(
            new { sheet = Com.Text(Com.Prop(sheet, "Name")), cell = args.Str("cell") ?? "A2", rows = row - 1, cols = column - 1 },
            diff: $"冻结窗格 {args.Str("cell") ?? "A2"}");
    }

    private OpOutcome Pivot(Args args)
    {
        var sheet = Sheet(args);
        var book = Com.Prop(sheet, "Parent") ?? throw new OpException("取不到 Parent");

        // source 可以带工作表名（数据!A1:G101），按名字取表再取区域；
        // 不能把 "数据!A1:G101" 直接丢给 Workbook.Range（反射参数化属性会 0x80020006）。
        var sourceAddr = args.StrReq("source");
        object source;
        var bang = sourceAddr.IndexOf('!');
        if (bang > 0)
        {
            var sheetName = sourceAddr[..bang].Trim('\'');
            var sheets = Com.Prop(book, "Worksheets") ?? throw new OpException("取不到 Worksheets");
            var srcSheet = Com.Prop(sheets, "Item", sheetName) ?? throw new OpException($"工作表不存在：{sheetName}");
            source = Range(srcSheet, sourceAddr[(bang + 1)..]);
        }
        else
        {
            source = Range(sheet, sourceAddr);
        }
        var at = Range(sheet, args.Str("at") ?? "J1");
        var name = args.Str("name") ?? "透视表1";
        var rows = StrList(args, "rows") ?? throw new OpException("缺少 rows（行字段，逗号分隔）");
        var cols = StrList(args, "cols") ?? new List<string>();
        var values = StrList(args, "values") ?? throw new OpException("缺少 values（值字段，逗号分隔）");
        var agg = ExcelSpec.PivotAgg(args.Str("agg"));

        // PivotCaches / Create / CreatePivotTable 都是方法（不是属性），必须用 Run 调用。
        object caches;
        try { caches = Com.Run(book, "PivotCaches") ?? throw new OpException("取不到 PivotCaches"); }
        catch (COMException ex) { throw new OpException($"调用 PivotCaches 失败：{ex.Message}"); }

        object cache;
        try { cache = Com.Run(caches, "Create", 1, source, 6) ?? throw new OpException("创建透视缓存失败"); }
        catch (COMException ex) { throw new OpException($"调用 PivotCaches.Create 失败：{ex.Message}"); }

        object pt;
        try { pt = Com.Run(cache, "CreatePivotTable", at, name) ?? throw new OpException("创建透视表失败"); }
        catch (COMException ex) { throw new OpException($"调用 CreatePivotTable 失败：{ex.Message}"); }
        var fields = Com.Prop(pt, "PivotFields") ?? throw new OpException("取不到 PivotFields");

        object Field(string f) =>
            Com.Prop(fields, "Item", f) ?? throw new OpException($"透视源里没有字段：{f}（可用表头名）");

        foreach (var f in rows)
        {
            try { Com.Set(Field(f), "Orientation", 1); }
            catch (COMException ex) { throw new OpException($"设置行字段「{f}」失败：{ex.Message}"); }
        }
        foreach (var f in cols)
        {
            try { Com.Set(Field(f), "Orientation", 2); }
            catch (COMException ex) { throw new OpException($"设置列字段「{f}」失败：{ex.Message}"); }
        }
        foreach (var f in values)
        {
            var field = Field(f);
            try { Com.Set(field, "Orientation", 4); }        // 先转成值字段，才能设置聚合方式
            catch (COMException ex) { throw new OpException($"值字段「{f}」转数据区失败：{ex.Message}"); }
            try { Com.Set(field, "Function", agg); }
            catch (COMException ex) { throw new OpException($"值字段「{f}」设置聚合失败：{ex.Message}"); }
        }

        return OpOutcome.Of(
            new
            {
                sheet = Com.Text(Com.Prop(sheet, "Name")),
                table = Com.Text(Com.Prop(pt, "Name")),
                at = args.Str("at") ?? "J1",
                rows,
                cols,
                values,
                agg = args.Str("agg") ?? "count",
            },
            diff: $"透视表 {name}（行 {string.Join(",", rows)}；列 {string.Join(",", cols)}；值 {string.Join(",", values)}）");
    }

    private OpOutcome Filter(Args args)
    {
        var sheet = Sheet(args);
        var address = args.Str("range");
        var rng = Range(sheet, address ?? "A1");

        if (args.Bool("clear"))
        {
            if (address is null) Com.Set(sheet, "AutoFilterMode", false);
            else Com.Run(rng, "AutoFilter");
            return OpOutcome.Of(
                new { sheet = Com.Text(Com.Prop(sheet, "Name")), cleared = true },
                diff: "清除自动筛选");
        }

        var field = args.Int("field");
        if (field <= 0) throw new OpException("缺少 field（1 = 区域第一列）");
        var criteria = args.StrReq("criteria");
        var logical = ExcelSpec.FilterOperator(args.Str("operator"));

        Com.Run(rng, "AutoFilter", field, criteria, logical);

        var book = Com.Prop(sheet, "Parent") ?? throw new OpException("取不到 Parent");
        var app = Com.Prop(book, "Application") ?? throw new OpException("取不到 Application");
        var wf = Com.Prop(app, "WorksheetFunction") ?? throw new OpException("取不到 WorksheetFunction");
        var column = Com.Prop(rng, "Columns", field) ?? throw new OpException($"取不到第 {field} 列");
        var visible = Com.Int(Com.Prop(wf, "Subtotal", 103, column));   // 103 = COUNTA（只数可见单元格）

        return OpOutcome.Of(
            new
            {
                sheet = Com.Text(Com.Prop(sheet, "Name")),
                range = address ?? "A1",
                field,
                criteria,
                operator_ = args.Str("operator") ?? "and",
                visible,
                visibleRows = Math.Max(0, visible - 1),   // 去掉表头
            },
            diff: $"自动筛选 第{field}列 = {criteria}（可见 {visible} 格）");
    }

    /// <summary>取字符串列表：["a","b"] 或 "a,b"。</summary>
    private static List<string>? StrList(Args args, string name)
    {
        var raw = args.Raw(name);
        if (raw.ValueKind == JsonValueKind.Undefined || raw.ValueKind == JsonValueKind.Null) return null;
        if (raw.ValueKind == JsonValueKind.Array)
        {
            var list = new List<string>();
            foreach (var e in raw.EnumerateArray())
            {
                if (e.ValueKind != JsonValueKind.String)
                    throw new OpException($"{name} 的元素必须是字符串（如 [\"销售额\"]）；聚合方式用顶层 agg=\"sum\"，不要写成对象");
                var s = e.GetString();
                if (!string.IsNullOrWhiteSpace(s)) list.Add(s.Trim());
            }
            return list;
        }
        return (args.Str(name) ?? "")
            .Split(new[] { ',', '，' }, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            .ToList();
    }

    /// <summary>定义名称（命名公式），供动态图表 / 动态区域引用，例如 =OFFSET(数据!$A$1,...)。</summary>
    private OpOutcome NameOp(Args args)
    {
        var book = Book(args) ?? throw new OpException("当前没有打开的工作簿，先 excel.open");
        var action = (args.Str("action") ?? "define").Trim().ToLowerInvariant();
        var names = Com.Prop(book, "Names") ?? throw new OpException("取不到 Names");

        // 不用 Names.Item("名字") 判断存在性（对不存在的名字报 DISP_E_MEMBERNOTFOUND），
        // 改为按序号遍历比对 Name。
        // 取第 i 项要「先方法后属性」：名字刚 Add 完时 Names.Item(i) 按属性取会报
        // DISP_E_MEMBERNOTFOUND（同一个集合对象上 Count 却正常），按方法取才拿得到；
        // 而冷启动后第一次取，两种取法又都行。干脆两种都试。
        object? ItemAt(int index)
        {
            try { return Com.Run(names, "Item", index); }
            catch (COMException ex) when ((uint)ex.HResult == 0x80020003)
            {
                return Com.Prop(names, "Item", index);
            }
        }

        object? Find(string name)
        {
            int count = Com.Int(Com.Prop(names, "Count"));
            for (var i = 1; i <= count; i++)
            {
                var item = ItemAt(i);
                if (item is not null && Com.Text(Com.Prop(item, "Name")) == name) return item;
            }
            return null;
        }

        if (action == "list")
        {
            var rows = new List<object>();
            int count = Com.Int(Com.Prop(names, "Count"));
            for (var i = 1; i <= count; i++)
            {
                var item = ItemAt(i);
                if (item is null) continue;
                var name = Com.Text(Com.Prop(item, "Name"));
                // _FilterDatabase / _xlnm.Print_Area 这类是 Excel 自己维护的隐藏名，列出来只会干扰调用方
                if (name.StartsWith('_')) continue;
                rows.Add(new { name, refersTo = Com.Text(Com.Prop(item, "RefersTo")) });
            }
            return OpOutcome.Of(new { action = "list", count = rows.Count, names = rows }, diff: $"列出定义名称 {rows.Count} 个");
        }

        var wanted = args.StrReq("name");
        if (action == "delete")
        {
            var victim = Find(wanted) ?? throw new OpException($"没有定义名称 {wanted}");
            Com.Run(victim, "Delete");
            return OpOutcome.Of(new { name = wanted, deleted = true }, diff: $"删除定义名称 {wanted}");
        }

        if (action != "define") throw new OpException($"name 的 action 只认 define / delete / list，不认识「{action}」");

        var refers = args.StrReq("refers_to");
        if (!refers.StartsWith("=")) refers = "=" + refers;

        var existing = Find(wanted);
        var existed = existing is not null;
        if (existing is not null) Com.Set(existing, "RefersTo", refers);
        else Com.Run(names, "Add", wanted, refers);

        var actual = Com.Text(Com.Prop(Find(wanted) ?? throw new OpException($"定义名称 {wanted} 未生效"), "RefersTo"));
        return OpOutcome.Of(new { name = wanted, refersTo = actual, existed }, diff: $"定义名称 {wanted}");
    }
    /// <summary>数据有效性：action=add(默认)/read/delete。add 目前只做下拉列表，做一个可切换的动态图表参数。</summary>
    private OpOutcome Validation(Args args)
    {
        var sheet = Sheet(args);
        var where = args.Str("range") ?? "A1";
        var rng = Range(sheet, where);
        var action = (args.Str("action") ?? "add").Trim().ToLowerInvariant();

        switch (action)
        {
            case "read":
            {
                // 没有有效性时 Excel 会回 Type=0（xlValidateInputOnly），不抛异常；个别版本读属性会抛，所以兜着。
                var type = 0;
                string? formula1 = null, formula2 = null;
                var dropdown = false;
                try
                {
                    var validation = Com.Prop(rng, "Validation");
                    if (validation is not null)
                    {
                        type = Com.Int(Com.Prop(validation, "Type"));
                        if (type != 0)
                        {
                            formula1 = TryText(validation, "Formula1");
                            formula2 = TryText(validation, "Formula2");
                            dropdown = Com.Bool(Com.Prop(validation, "InCellDropdown")) == true;
                        }
                    }
                }
                catch (Exception ex)
                {
                    TraceLine($"读数据有效性失败（按没有处理）：{ex.Message}");
                }

                return OpOutcome.Of(
                    new
                    {
                        sheet = Com.Text(Com.Prop(sheet, "Name")),
                        range = where,
                        has = type != 0,
                        type,
                        formula1,
                        formula2,
                        in_cell_dropdown = dropdown,
                    },
                    diff: $"读数据有效性 {where}");
            }
            case "delete":
            {
                var validation = Com.Prop(rng, "Validation");
                if (validation is not null) Com.Run(validation, "Delete");
                return OpOutcome.Of(
                    new { sheet = Com.Text(Com.Prop(sheet, "Name")), range = where, deleted = true },
                    diff: $"删数据有效性 {where}");
            }
            case "add":
                return AddListValidation(args, sheet, rng, where);
            default:
                throw new OpException($"action 未知：{action}（可用 add/read/delete）");
        }
    }

    private OpOutcome AddListValidation(Args args, object sheet, object rng, string where)
    {
        var list = (StrList(args, "list") ?? new List<string>()).ToArray();
        var formula = list.Length >= 2 ? string.Join(",", list) : args.StrReq("source");
        if (formula.StartsWith("=")) formula = formula[1..];

        var validation = Com.Prop(rng, "Validation") ?? throw new OpException("取不到 Validation");
        Com.Run(validation, "Delete");
        Com.Run(validation, "Add", 3, 1, 1, formula);

        // 提示文本 / 下拉可见性：老版本 Excel 对个别属性支持不全，设不上就跳过，不让整条 op 挂掉。
        TrySet(validation, "InputTitle", args.Str("input_title"));
        TrySet(validation, "InputMessage", args.Str("input_message"));
        TrySet(validation, "ErrorTitle", args.Str("error_title"));
        TrySet(validation, "ErrorMessage", args.Str("error_message"));
        if (args.Has("show_input")) TrySet(validation, "ShowInput", args.Bool("show_input"));
        if (args.Has("show_error")) TrySet(validation, "ShowError", args.Bool("show_error"));
        TrySet(validation, "InCellDropdown", !args.Bool("no_dropdown"));   // 3=列表, 1=停止, 1=介于

        return OpOutcome.Of(
            new { sheet = Com.Text(Com.Prop(sheet, "Name")), range = where, formula },
            diff: "下拉列表");
    }

    /// <summary>图表外观：style=1..48、legend=right/top/left/bottom/none、data_labels=true。</summary>
    private static void ApplyChartExtras(object chart, Args args)
    {
        if (args.Has("style"))
        {
            var style = args.Int("style", 0);
            if (style is < 1 or > 48) throw new OpException($"chart.style 超出范围：{style}（1..48）");
            Com.Set(chart, "ChartStyle", style);
        }

        if (args.Has("legend"))
        {
            var position = ExcelSpec.LegendPosition(args.Str("legend"));
            if (position is null)
            {
                Com.Set(chart, "HasLegend", false);
            }
            else
            {
                Com.Set(chart, "HasLegend", true);
                Com.Set(Com.Prop(chart, "Legend") ?? throw new OpException("取不到 Legend"), "Position", position.Value);
            }
        }

        if (args.Bool("data_labels"))
        {
            object series, countObj;
            try
            {
                series = Com.Prop(chart, "SeriesCollection") ?? throw new OpException("取不到 SeriesCollection");
                countObj = Com.Prop(series, "Count") ?? throw new OpException("取不到系列数量");
            }
            catch (COMException ex)
            {
                throw new OpException($"取 SeriesCollection/Count 失败（HRESULT 0x{(uint)ex.HResult:X8}）：{ex.Message.Trim()}");
            }
            var count = Com.Int(countObj);
            for (var i = 1; i <= count; i++)
            {
                object one;
                try
                {
                    // SeriesCollection.Item 在部分 Excel 版本里是方法而不是属性，属性取不到时按方法调。
                    one = PropOrCall(series, "Item", i) ?? throw new OpException($"取不到第 {i} 个系列");
                }
                catch (COMException ex)
                {
                    throw new OpException($"取第 {i} 个系列失败（HRESULT 0x{(uint)ex.HResult:X8}）：{ex.Message.Trim()}");
                }
                try
                {
                    Com.Set(one, "HasDataLabels", true);
                }
                catch (COMException ex)
                {
                    throw new OpException($"设置第 {i} 个系列的 HasDataLabels 失败（HRESULT 0x{(uint)ex.HResult:X8}）：{ex.Message.Trim()}");
                }
            }
        }
    }

    /// <summary>单元格批注：action=add(默认)/read/delete，text 是批注正文。</summary>
    private OpOutcome Comment(Args args)
    {
        var sheet = Sheet(args);
        var wanted = args.Str("cell") ?? args.Str("range") ?? "A1";
        var range = Range(sheet, wanted);
        var action = (args.Str("action") ?? "add").Trim().ToLowerInvariant();

        switch (action)
        {
            case "add":
            {
                var text = args.StrReq("text");
                var existing = Com.Prop(range, "Comment");
                if (existing is not null) Com.Run(existing, "Delete");
                Com.Run(range, "AddComment", text);
                return OpOutcome.Of(
                    new { sheet = Com.Text(Com.Prop(sheet, "Name")), cell = wanted, text },
                    diff: $"批注 {wanted}");
            }
            case "read":
            {
                var existing = Com.Prop(range, "Comment")
                               ?? throw new OpException($"{wanted} 没有批注");
                return OpOutcome.Of(
                    new
                    {
                        sheet = Com.Text(Com.Prop(sheet, "Name")),
                        cell = wanted,
                        text = Com.Text(PropOrCall(existing, "Text")),
                        author = TryText(existing, "Author"),
                    },
                    diff: $"读批注 {wanted}");
            }
            case "delete":
            {
                Com.Run(range, "ClearComments");
                return OpOutcome.Of(
                    new { sheet = Com.Text(Com.Prop(sheet, "Name")), cell = wanted, deleted = true },
                    diff: $"删批注 {wanted}");
            }
            default:
                throw new OpException($"action 未知：{action}（可用 add/read/delete）");
        }
    }

    /// <summary>给单元格加超链接：address 是 URL/文件，text 是显示文字（默认同 address）。</summary>
    private OpOutcome Hyperlink(Args args)
    {
        var sheet = Sheet(args);
        var wanted = args.Str("cell") ?? args.Str("range") ?? "A1";
        var range = Range(sheet, wanted);
        var address = args.StrReq("address");
        var text = args.Str("text") ?? address;

        var links = Com.Prop(range, "Hyperlinks") ?? throw new OpException("取不到 Hyperlinks");
        Com.Run(links, "Add", range, address, Type.Missing, Type.Missing, text);

        return OpOutcome.Of(
            new { sheet = Com.Text(Com.Prop(sheet, "Name")), cell = wanted, address, text },
            diff: $"超链接 {text}");
    }

    /// <summary>插图：at 是左上角锚点，width/height 用像素（留空保持原图大小）。</summary>
    private OpOutcome Picture(Args args)
    {
        var sheet = Sheet(args);
        var at = Range(sheet, args.Str("at") ?? "A1");
        var path = args.StrReq("path");
        if (!File.Exists(path)) throw new OpException($"图片不存在：{path}");
        // AddPicture 自己不会解析相对路径（Excel 按“默认文件位置”找），这里先转绝对路径。
        path = Path.GetFullPath(path);

        var width = args.Has("width") ? PixelsToPoints(args.Int("width", 0)) : -1;
        var height = args.Has("height") ? PixelsToPoints(args.Int("height", 0)) : -1;
        if (args.Has("width") && (width is < 1 or > 3000)) throw new OpException($"picture.width 超出范围：{args.Int("width")} 像素（1..4000）");
        if (args.Has("height") && (height is < 1 or > 3000)) throw new OpException($"picture.height 超出范围：{args.Int("height")} 像素（1..4000）");

        var shapes = Com.Prop(sheet, "Shapes") ?? throw new OpException("取不到 Shapes");
        var left = Com.Prop(at, "Left") ?? 0;
        var top = Com.Prop(at, "Top") ?? 0;
        var shape = Com.Run(shapes, "AddPicture", path, 0, -1, left, top, width, height)
                    ?? throw new OpException("插入图片失败");

        return OpOutcome.Of(
            new
            {
                sheet = Com.Text(Com.Prop(sheet, "Name")),
                at = args.Str("at") ?? "A1",
                shape = Com.Text(Com.Prop(shape, "Name")),
                file = Path.GetFileName(path),
                width = args.Int("width", 0),
                height = args.Int("height", 0),
            },
            diff: $"插图 {Path.GetFileName(path)}");
    }

    /// <summary>页面设置：orientation/paper/zoom/fit_to_width/print_area/title_rows/center。</summary>
    private OpOutcome PrintSetup(Args args)
    {
        var sheet = Sheet(args);
        var fitWidth = args.Int("fit_to_width", 0);
        object page;
        try
        {
            page = Com.Prop(sheet, "PageSetup")
                   ?? throw new OpException("取不到 PageSetup（系统里可能没有可用的打印机）");
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x800A03EC)
        {
            // Excel 在没有打印机时连 PageSetup 都取不到（0x800A03EC）。这不是参数错误，
            // 软跳过并说明原因，让调用方自己决定要不要继续。
            return OpOutcome.Of(
                new
                {
                    sheet = Com.Text(Com.Prop(sheet, "Name")),
                    applied = false,
                    reason = $"取不到 PageSetup（{ex.Message.Trim()}）；系统里需要至少一台打印机",
                },
                diff: "页面设置跳过（没有打印机）");
        }

        try
        {
            var orientation = ExcelSpec.PrintOrientation(args.Str("orientation"));
            if (orientation is not null) Com.Set(page, "Orientation", orientation.Value);

            var paper = ExcelSpec.PaperSize(args.Str("paper"));
            if (paper is not null) TrySet(page, "PaperSize", paper.Value);

            if (fitWidth > 0)
            {
                Com.Set(page, "Zoom", false);
                Com.Set(page, "FitToPagesWide", fitWidth);
                Com.Set(page, "FitToPagesTall", Math.Max(1, args.Int("fit_to_height", 1)));
            }
            else if (args.Int("zoom", 0) is >= 10 and <= 400)
            {
                Com.Set(page, "Zoom", args.Int("zoom", 100));
            }

            if (args.Has("print_area")) Com.Set(page, "PrintArea", args.Str("print_area"));
            if (args.Has("title_rows")) Com.Set(page, "PrintTitleRows", args.Str("title_rows"));
            if (args.Bool("center"))
            {
                Com.Set(page, "CenterHorizontally", true);
                Com.Set(page, "CenterVertically", args.Bool("center_vertically", true));
            }
        }
        catch (COMException ex) when ((uint)ex.HResult == 0x800A03EC)
        {
            return OpOutcome.Of(
                new
                {
                    sheet = Com.Text(Com.Prop(sheet, "Name")),
                    applied = false,
                    reason = $"PageSetup 设不上（{ex.Message.Trim()}）；系统里需要至少一台打印机",
                },
                diff: "页面设置跳过（设置失败）");
        }

        return OpOutcome.Of(
            new
            {
                sheet = Com.Text(Com.Prop(sheet, "Name")),
                orientation = args.Str("orientation"),
                paper = args.Str("paper"),
                zoom = args.Int("zoom", 0),
                fit_to_width = fitWidth,
                print_area = args.Str("print_area"),
                title_rows = args.Str("title_rows"),
                center = args.Bool("center"),
            },
            diff: "页面设置");
    }

    /// <summary>像素 → 磅（Excel 的 Left/Top/Width/Height 用磅）。</summary>
    private static int PixelsToPoints(int pixels) => (int)Math.Round(pixels * 0.75);

    /// <summary>取属性，取不到（老版本没有/对象为空）返回 null。</summary>
    private static string? TryText(object target, string name)
    {
        try { return Com.Text(Com.Prop(target, name)); }
        catch (COMException) { return null; }
    }

    /// <summary>取属性；但个别 Excel 版本把只读属性暴露成"可调用成员"（如 Comment.Text），
    /// 属性取不到 0x80020003 时退回按方法调。</summary>
    private static object? PropOrCall(object target, string name, params object?[] args)
    {
        try { return Com.Prop(target, name, args); }
        catch (COMException ex) when ((uint)ex.HResult == 0x80020003) { return Com.Run(target, name, args); }
    }

    /// <summary>属性设不上就跳过：个别 Excel 版本没有这些属性，不应让整条 op 失败。</summary>
    private static void TrySet(object target, string name, object? value)
    {
        if (value is null) return;
        try { Com.Set(target, name, value); }
        catch (COMException) { /* 该版本不支持此属性 */ }
    }

    private OpOutcome Save(Args args)
    {
        var book = Book(args);
        var raw = args.Str("path");
        if (string.IsNullOrWhiteSpace(raw))
        {
            Com.Run(book, "Save");
            return OpOutcome.Of(new { book = Com.Text(Com.Prop(book, "Name")), saved = true }, diff: "保存工作簿");
        }

        var path = Path.GetFullPath(HtaPaths.Expand(raw));
        if (File.Exists(path) && !args.Bool("overwrite"))
            throw new OpException($"目标已存在：{path}（要覆盖请加 \"overwrite\": true）");

        var directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);

        Com.Run(book, "SaveAs", path);
        return OpOutcome.Of(
            new { book = Com.Text(Com.Prop(book, "Name")), path },
            diff: $"另存为 {Path.GetFileName(path)}");
    }

    /// <summary>
    /// 导出 PDF。默认（engine=auto）先用 Excel 自己的 ExportAsFixedFormat：它是进程内的、快，而且
    /// 支持 scope=sheet 只导一张表。只有它失败（第三方 PDF 加载项把调用挂死/打崩，或是
    /// RPC_E_DISCONNECTED 这类加载项中毒）时才退到 LibreOffice 从磁盘转一遍。
    /// engine=libreoffice 可以强制走后者（整本导，不认 scope）。
    /// </summary>
    private async Task<OpOutcome> ExportPdfAsync(Args args, CancellationToken ct)
    {
        var raw = args.StrReq("path");
        var path = Path.GetFullPath(HtaPaths.Expand(raw));
        var scope = (args.Str("scope") ?? "sheet").Trim().ToLowerInvariant();
        var engine = (args.Str("engine") ?? "auto").Trim().ToLowerInvariant();
        if (scope is not ("sheet" or "worksheet" or "book" or "workbook" or ""))
            throw new OpException($"scope 只能是 sheet 或 book，实际 {scope}");
        if (engine is not ("auto" or "excel" or "com" or "libreoffice" or "lo"))
            throw new OpException($"engine 只能是 auto / excel / libreoffice，实际 {engine}");

        var directory = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);

        if (engine is "libreoffice" or "lo")
            return await ExportViaLibreOfficeAsync(args, path, ct).ConfigureAwait(false);

        if (engine is "auto")
        {
            // 低完整性（沙箱）下 Excel 的 ExportAsFixedFormat 会卡在打印机对话框上，
            // 实测能挂 30 分钟以上，所以 auto 档在这里直接走 LibreOffice；没装就快速报错。
            // 真想硬试 Excel 的话传 engine=excel（后果自负：可能一直卡住）。
            if (Integrity.IsLow())
            {
                if (PdfConverter.Find() is null)
                    throw new OpException(
                        "低完整性进程里 Excel 导出 PDF 会卡在打印机对话框上，没法自动完成。" +
                        "请用普通 PowerShell（scripts\\hta.cmd）跑，或者装一个 LibreOffice 再试" +
                        "（engine=auto 会自动改走它）；也可以显式传 engine=excel 硬试，但不保证能返回。");
                return await ExportViaLibreOfficeAsync(args, path, ct).ConfigureAwait(false);
            }

            try
            {
                return ExportViaCom(args, path, scope);
            }
            catch (OpException) when (PdfConverter.Find() is not null)
            {
                // Excel 这条路走不通，但机器上有 LibreOffice，就再试一次（整本转，忽略 scope）。
                return await ExportViaLibreOfficeAsync(args, path, ct).ConfigureAwait(false);
            }
        }

        return ExportViaCom(args, path, scope);
    }

    private async Task<OpOutcome> ExportViaLibreOfficeAsync(Args args, string path, CancellationToken ct)
    {
        if (PdfConverter.Find() is null)
            throw new OpException("engine=libreoffice 需要机器上装了 LibreOffice（或者设置 HTA_SOFFICE 指向 soffice.exe）");

        var book = Book(args);
        var fullName = Com.Text(Com.Prop(book, "FullName"));
        if (string.IsNullOrEmpty(fullName))
            throw new OpException("这个工作簿还没保存过，先 excel.save 再导出 PDF");

        var wasDirty = Com.Bool(Com.Prop(book, "Saved")) is false;
        if (wasDirty) Com.Run(book, "Save");   // LibreOffice 转的是磁盘上的文件，内存里没落盘的内容它看不到

        var produced = await PdfConverter.ConvertAsync(fullName!, path, ct).ConfigureAwait(false);

        return OpOutcome.Of(
            new { path, scope = "book", engine = "libreoffice", bytes = new FileInfo(produced).Length, savedFirst = wasDirty },
            diff: $"导出 PDF {Path.GetFileName(path)}（LibreOffice 转换{(wasDirty ? "，导出前已保存工作簿" : "")}）");
    }

    private OpOutcome ExportViaCom(Args args, string path, string scope)
    {
        object target = scope switch
        {
            "book" or "workbook" => Book(args),
            _ => Sheet(args),
        };

        try
        {
            Com.Run(target, "ExportAsFixedFormat",
                XlTypePdf, path, Type.Missing, Type.Missing, Type.Missing, Type.Missing, Type.Missing, false, Type.Missing);
        }
        catch (Exception ex) when (IsRpcFailure(ex))
        {
            throw new OpException(
                "Excel 自己导出 PDF 时崩了（RPC 调用失败）。这通常是进程内的 PDF 加载项或虚拟打印机驱动造成的，" +
                "不是参数问题。可以试 engine=libreoffice（先装一个 LibreOffice），" +
                "或者在 Excel 里停用 Foxit / OfficePLUS 这类加载项后重试。");
        }

        if (!File.Exists(path)) throw new OpException($"导出完成但没找到文件：{path}");

        return OpOutcome.Of(
            new { path, scope, engine = "excel", bytes = new FileInfo(path).Length },
            diff: $"导出 PDF {Path.GetFileName(path)}（Excel 导出）");
    }

    private static bool IsRpcFailure(Exception ex)
    {
        if (ComErrors.Unwrap(ex) is not COMException com) return false;
        return ComErrors.IsStale(com.HResult) && com.HResult != ComErrors.NotAvailable;
    }

    // ---------- 释放 ----------

    /// <summary>
    /// 附着在用户的 Excel 实例上时，把这次由我们打开的工作簿关掉（不保存），别在桌面堆窗口。
    /// 用户自己开的工作簿一律不动；我们拉起的实例交给 Quit 一并关。
    /// </summary>
    private void CloseOwnBooks()
    {
        if (_openedBooks.Count == 0 || _app is null) return;

        object? books = null;
        try { books = Com.Prop(_app, "Workbooks"); }
        catch (Exception ex)
        {
            TraceLine($"收尾时取不到 Workbooks：{ex.Message}");
        }

        if (books is not null)
        {
            var restoreAlerts = false;
            try
            {
                Com.Set(_app, "DisplayAlerts", false);
                restoreAlerts = true;
            }
            catch (Exception)
            {
                // 恢复不了就不恢复，下面每条自己 try
            }

            try
            {
                var count = Com.Int(Com.Prop(books, "Count"));
                for (var i = count; i >= 1; i--)
                {
                    object? book = null;
                    try
                    {
                        book = Com.Prop(books, "Item", i);
                        if (book is null) continue;
                        var full = Com.Text(Com.Prop(book, "FullName")) ?? "";
                        if (!_openedBooks.Any(x => string.Equals(x, full, StringComparison.OrdinalIgnoreCase))) continue;
                        Com.Run(book, "Close", false);   // SaveChanges=false：中间产物不落盘
                        TraceLine($"已关闭本次运行打开的工作簿：{Path.GetFileName(full)}（用户的实例不动）");
                    }
                    catch (Exception ex)
                    {
                        TraceLine($"关闭本次打开的工作簿失败：{ex.Message}");
                    }
                    finally
                    {
                        if (book is not null) { try { Marshal.ReleaseComObject(book); } catch { } }
                    }
                }
            }
            catch (Exception ex)
            {
                TraceLine($"遍历工作簿准备关闭时失败：{ex.Message}");
            }
            finally
            {
                if (restoreAlerts)
                {
                    try { Com.Set(_app, "DisplayAlerts", _alertsBackup ?? true); } catch { }
                }
            }
        }

        // 两个 EXCEL 实例并存时（冷启动实测就会这样：带文档启动那个被收掉、CoCreate 又起一个），
        // 同一份簿可能开在另一个实例里。只关 _app 那份，另一个实例的窗口就留在桌面上，
        // 后面任务再激活它，用户看到的就是"做 30 的时候又把 27 弹出来了"。
        CloseOwnBooksInOtherInstances(_openedBooks.ToList());

        _openedBooks.Clear();
    }

    /// <summary>
    /// 兜底：归属名单里的工作簿如果在**别的** EXCEL 实例里也开着，一并关掉（不保存）。
    /// </summary>
    /// <remarks>
    /// 只有真的存在第二个 EXCEL 进程时才做这件事；附着不上（实例正忙/在对话框上）就跳过——
    /// 收尾是尽力而为，不能因为另一个实例状态不好把一次成功的请求变成失败。
    /// </remarks>
    private void CloseOwnBooksInOtherInstances(List<string> names)
    {
        if (names.Count == 0) return;

        int[] pids;
        try { pids = Process.GetProcessesByName("EXCEL").Select(p => p.Id).ToArray(); }
        catch { return; }
        if (pids.Length <= 1) return;

        var mine = _app is null ? 0 : PidOf(_app);
        foreach (var pid in pids)
        {
            if (pid == mine) continue;

            object? app = null;
            try
            {
                foreach (var cls in ExcelLaunch.WindowClasses)
                {
                    var hwnd = Com.FindWindowHandle(cls, p => p == pid);
                    if (hwnd == IntPtr.Zero) continue;
                    app = Com.AttachToHandle(hwnd, cls, quiet: true);
                    if (app is not null) break;
                }

                if (app is null || !IsAlive(app)) continue;

                var books = Com.Prop(app, "Workbooks");
                if (books is null) continue;

                var count = Com.Int(Com.Prop(books, "Count"));
                for (var i = count; i >= 1; i--)
                {
                    object? book = null;
                    try
                    {
                        book = Com.Prop(books, "Item", i);
                        if (book is null) continue;
                        var full = Com.Text(Com.Prop(book, "FullName")) ?? "";
                        if (!names.Any(x => string.Equals(x, full, StringComparison.OrdinalIgnoreCase))) continue;
                        Com.Set(book, "Saved", true);   // 先标记已保存，关的时候不弹「是否保存更改」
                        Com.Run(book, "Close", false);
                        TraceLine($"另一个 Excel 实例（pid={pid}）里也开着这份工作簿，已关闭：{Path.GetFileName(full)}");
                    }
                    catch (Exception ex)
                    {
                        TraceLine($"关闭另一实例（pid={pid}）里的工作簿失败：{ex.Message}");
                    }
                    finally
                    {
                        if (book is not null) { try { Marshal.ReleaseComObject(book); } catch { } }
                    }
                }

                try { Marshal.ReleaseComObject(books); } catch { }
            }
            catch (Exception ex)
            {
                TraceLine($"检查另一个 Excel 实例（pid={pid}）失败：{ex.Message}");
            }
            finally
            {
                if (app is not null) { try { Marshal.ReleaseComObject(app); } catch { } }
            }
        }
    }

    /// <summary>
    /// 每个请求结束时收尾：关掉这次由我们打开的工作簿；Excel 实例本身留着复用。
    /// </summary>
    /// <remarks>
    /// 守护进程里适配器常驻，实例复用是"第一条之后都是毫秒级"的前提，所以这里不 Quit。
    /// keepOpen 时连归属记录也清掉：那些工作簿从此算"用户本来就开着"的。
    /// </remarks>
    public void EndOfRun(bool keepOpen)
    {
        if (keepOpen)
        {
            if (_openedBooks.Count > 0)
                TraceLine($"{_openedBooks.Count} 个本次打开的工作簿保持打开（--keep-open）");
            _openedBooks.Clear();
            return;
        }

        try { CloseOwnBooks(); }
        catch (Exception ex) { TraceLine($"收尾时关闭自己打开的工作簿失败：{ex.Message}"); }
    }

    public ValueTask DisposeAsync()
    {
        if (_app is not null)
        {
            try
            {
                if (_alertsChanged) Com.Set(_app, "DisplayAlerts", _alertsBackup ?? true);
            }
            catch { /* 尽力恢复 */ }

            try
            {
                // 用户本来就开着 Excel：只关这次由我们打开的工作簿，别动人家的窗口。
                if (!_created) CloseOwnBooks();

                // 自己拉起来的实例就关掉，别留孤儿进程。
                // 以前只有"工作簿数=0"时才 Quit，于是每跑一次 run 就把一个开着工作簿的 Excel 留在那儿，
                // 越堆越多——那正是后面启动要等一两分钟、甚至弹"内存或磁盘空间不足"的原因。
                QuitOwnInstance();
            }
            catch { /* 退出阶段不抛 */ }

            try { Marshal.ReleaseComObject(_app); } catch { }
            _app = null;
            _created = false;
            _launchedPid = null;
            _openedBooks.Clear();
            TraceLine("释放 Excel 引用");

            if (_scratchPath is not null)
            {
                try { File.Delete(_scratchPath); } catch { }
                _scratchPath = null;
            }
        }

        return ValueTask.CompletedTask;
    }

    /// <summary>
    /// 关掉我们自己拉起来的实例（用户的实例一律不动）。释放或换实例前调用。
    /// </summary>
    private void QuitOwnInstance()
    {
        if (!_created || _app is null) return;
        if (!ShouldQuit(_app)) return;

        var pid = PidOf(_app);
        try { Com.Set(_app, "DisplayAlerts", false); } catch { }
        try
        {
            Com.Run(_app, "Quit");
            TraceLine("已关闭 hta 自己拉起的 Excel 实例");

            // Quit 是异步的：进程还要几秒才真正退出。这段时间里它已经不能接活了，
            // 但 ROT 里还挂着——下一个 hta 进程（比如基准的下一条任务）会附着到它身上，
            // 拿到一个连 IDispatch 都没有的 RCW。所以这里等它真退干净再走。
            if (!WaitExit(pid, 8_000))
            {
                // 还赖着不走：我们自己起的实例，直接收掉。留一个半退出状态的 Excel
                // 会让下一条命令附着到它身上，出现「CreatePivotTable 失败 0x800A03EC」这类怪错。
                TraceLine($"Excel pid={pid} 没退干净，强制结束");
                try { using var victim = Process.GetProcessById(pid); victim.Kill(entireProcessTree: true); } catch { }
                WaitExit(pid, 3_000);
            }
        }
        catch (Exception ex)
        {
            TraceLine($"关闭 Excel 失败：{ex.Message}");
        }
    }

    private static bool WaitExit(int pid, int timeoutMs)
    {
        if (pid <= 0) return true;
        var watch = System.Diagnostics.Stopwatch.StartNew();
        while (watch.ElapsedMilliseconds < timeoutMs)
        {
            try
            {
                using var p = Process.GetProcessById(pid);
                if (p.HasExited) return true;
            }
            catch (ArgumentException) { return true; }   // 进程没了
            catch { return true; }
            Thread.Sleep(100);
        }
        TraceLine($"Excel pid={pid} 在 {timeoutMs} ms 内没退干净，不再等");
        return false;
    }

    /// <summary>
    /// 这个实例到底是不是我们起的：pid 对不上就说明 ROT 里那个是用户的，绝不能关。
    /// </summary>
    private bool ShouldQuit(object app)
    {
        if (_launchedPid is not int launched) return true;   // 走 CoCreateInstance 起的，没有 pid，按我们的处理
        var actual = PidOf(app);
        if (actual == 0 || actual == launched) return true;

        // 启动器进程可能把活交给真正的 EXCEL.EXE 后自己退出（ClickToRun 的 shim），
        // 这时 pid 对不上，但实例仍然是我们起的：看启动器还在不在。
        return !Alive(launched);
    }
}