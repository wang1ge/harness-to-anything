using System.Reflection;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using Hta.Core;

namespace Hta.Core;

/// <summary>极简 COM 晚期绑定。用 InvokeMember 而不是 dynamic：行为可预测，也不依赖运行时绑定器。</summary>
public static class Com
{
    /// <summary>诊断输出。谁用这套 COM 辅助，谁把它接到自己的日志上。</summary>
    public static Action<string>? Trace { get; set; }

    /// <summary>
    /// "对端忙"的判定放在 <see cref="ComErrors.IsBusy(int)"/> 里（和"连接断了"分开），
    /// 这里只管重试节奏：被拒的调用没有执行，重试是安全的。
    /// </summary>
    private static bool Transient(COMException ex) => ComErrors.IsBusy(ex.HResult);

    /// <summary>被拒时最多试几次、每次等多久（100/200/300/400ms，合计 1 秒）。</summary>
    private const int RetryAttempts = 5;

    private const BindingFlags GetFlag = BindingFlags.GetProperty;
    private const BindingFlags SetFlag = BindingFlags.SetProperty;
    private const BindingFlags CallFlag = BindingFlags.InvokeMethod | BindingFlags.OptionalParamBinding;

    [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
    private static extern int CLSIDFromProgID(string progId, out Guid clsid);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid rclsid, IntPtr reserved,
        [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    /// <summary>IID_IDispatch。取窗口的原生对象模型时用。</summary>
    private static readonly Guid Dispatch = new("00020400-0000-0000-C000-000000000046");

    /// <summary>OBJID_NATIVEOM：跟应用要"窗口对应的那个 COM 对象"，而不是辅助功能树。</summary>
    private const uint ObjIdNativeOm = 0xFFFFFFF0;

    [DllImport("oleacc.dll")]
    private static extern int AccessibleObjectFromWindow(IntPtr hwnd, uint id, ref Guid iid,
        [MarshalAs(UnmanagedType.IUnknown)] out object? ppv);

    private delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr param);

    [DllImport("user32.dll")]
    private static extern bool EnumWindows(EnumWindowsProc callback, IntPtr param);

    [DllImport("user32.dll")]
    private static extern bool EnumChildWindows(IntPtr parent, EnumWindowsProc callback, IntPtr param);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetClassName(IntPtr hwnd, System.Text.StringBuilder buffer, int max);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern int GetWindowText(IntPtr hwnd, System.Text.StringBuilder buffer, int max);

    /// <summary>
    /// 该进程有没有顶层窗口、第一个窗口是什么类名。
    /// <para>纯本地调用（EnumWindows），不会跨进程阻塞，可以每 100ms 问一次；
    /// 靠它把"窗口什么时候出来"测到 100ms 精度。</para>
    /// </summary>
    /// <summary>
    /// 这个进程的顶层窗口标题。用来识别「受保护的视图」这类状态：
    /// 那种工作簿不在主实例的 Workbooks 里，附着上去也没法读写。
    /// </summary>
    public static List<string> WindowTitlesOf(int pid)
    {
        var titles = new List<string>();
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if ((int)owner != pid) return true;

            var title = new System.Text.StringBuilder(256);
            if (GetWindowText(hwnd, title, title.Capacity) > 0) titles.Add(title.ToString());
            return true;
        }, IntPtr.Zero);
        return titles;
    }

    public static string? FirstWindowClass(int pid)
    {
        string? found = null;
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if ((int)owner != pid) return true;

            var cls = new System.Text.StringBuilder(64);
            if (GetClassName(hwnd, cls, cls.Capacity) == 0) return true;
            found = cls.ToString();
            return false;
        }, IntPtr.Zero);
        return found;
    }

    /// <summary>
    /// 打出"我们现在能看见哪些顶层窗口"。排查用：
    /// 分辨"Excel 没建窗口"和"Excel 建了窗口但我们看不见"——这两者的修法完全不同。
    /// </summary>
    public static string DescribeWindows(int max = 12, int? focusPid = null)
    {
        var seen = new List<string>();
        var mine = new List<string>();
        var total = 0;
        EnumWindows((hwnd, _) =>
        {
            total++;
            var cls = new System.Text.StringBuilder(64);
            GetClassName(hwnd, cls, cls.Capacity);
            var title = new System.Text.StringBuilder(64);
            GetWindowText(hwnd, title, title.Capacity);
            GetWindowThreadProcessId(hwnd, out var pid);
            var line = $"{cls}[{pid}]{(title.Length > 0 ? ":" + title : "")}";

            if (focusPid is int want && (int)pid == want) mine.Add(line);
            else if (seen.Count < max) seen.Add(line);
            return true;
        }, IntPtr.Zero);

        var mineText = focusPid is int id2
            ? (mine.Count > 0 ? $"其中属于 pid={id2} 的有 {mine.Count} 个：{string.Join(" / ", mine)}" : $"其中没有属于 pid={id2} 的窗口")
            : "";
        return $"能看见 {total} 个顶层窗口：{string.Join(" / ", seen)}" + (mineText.Length > 0 ? $"；{mineText}" : "");
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetDlgCtrlID(IntPtr hwnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);

    /// <summary>
    /// 这个 pid 有没有弹出模态对话框，返回它的文字（没有就返回 null）。
    /// <para>
    /// Excel 起不来时经常是"卡在一个框上"：框里写的才是真正的原因（内存不足、
    /// 文件被占用、许可证激活…），而窗口标题只会是"Microsoft Excel"。所以这里把
    /// 子控件文字一起抓出来，直接写进 trace。
    /// </para>
    /// </summary>
    public static string? DialogText(int pid, int maxDepth = 3)
    {
        var found = (string?)null;
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if ((int)owner != pid) return true;

            var cls = new System.Text.StringBuilder(64);
            GetClassName(hwnd, cls, cls.Capacity);
            var name = cls.ToString();
            if (name != "NUIDialog" && name != "#32770") return true;

            var parts = new List<string>();
            var title = new System.Text.StringBuilder(256);
            GetWindowText(hwnd, title, title.Capacity);
            if (title.Length > 0) parts.Add(title.ToString());
            CollectText(hwnd, 0, maxDepth, parts);

            found = parts.Count > 0 ? string.Join(" / ", parts) : "（空对话框）";
            return false;
        }, IntPtr.Zero);

        return found;
    }

    /// <summary>
    /// 在模态对话框里点一个按钮：按按钮文字匹配（忽略 &amp; 助记符）。
    /// 只对语义明确的已知对话框使用——例如 PowerPoint 的「是否以安全模式启动」选「否」。
    /// </summary>
    public static bool ClickDialogButton(int pid, params string[] labels)
    {
        var clicked = false;
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var owner);
            if ((int)owner != pid) return true;

            var cls = new System.Text.StringBuilder(64);
            GetClassName(hwnd, cls, cls.Capacity);
            var name = cls.ToString();
            if (name != "NUIDialog" && name != "#32770") return true;

            EnumChildWindows(hwnd, (child, _) =>
            {
                var childCls = new System.Text.StringBuilder(64);
                GetClassName(child, childCls, childCls.Capacity);
                if (childCls.ToString() != "Button") return true;

                var text = new System.Text.StringBuilder(256);
                GetWindowText(child, text, text.Capacity);
                var value = text.ToString().Replace("&", "").Trim();
                foreach (var label in labels)
                {
                    if (!value.StartsWith(label, StringComparison.OrdinalIgnoreCase)) continue;
                    PostMessage(hwnd, 0x0111 /* WM_COMMAND */, GetDlgCtrlID(child), child);
                    clicked = true;
                    return false;
                }

                return true;
            }, IntPtr.Zero);
            return !clicked;
        }, IntPtr.Zero);
        return clicked;
    }
    private static void CollectText(IntPtr parent, int depth, int maxDepth, List<string> parts)
    {
        if (depth >= maxDepth) return;
        EnumChildWindows(parent, (child, _) =>
        {
            var text = new System.Text.StringBuilder(512);
            GetWindowText(child, text, text.Capacity);
            var value = text.ToString().Trim();
            if (value.Length > 0 && !parts.Contains(value)) parts.Add(value);
            CollectText(child, depth + 1, maxDepth, parts);
            return true;
        }, IntPtr.Zero);
    }

    /// <summary>
    /// 从窗口拿应用的原生 COM 对象。
    /// <para>这条路不经过 ROT：应用只要把主窗口建出来就能附着，适合"进程起来了、但迟迟不登记 ROT"的场景。</para>
    /// </summary>
    public static object? TryAttachToWindow(string className, Func<int, bool> acceptPid, bool quiet = false) =>
        TryAttachToWindow(new[] { className }, acceptPid, quiet);

    /// <summary>
    /// 按顺序试多个窗口类，第一个能给出 Application 的就用它。
    /// <para>Excel 要试 <c>EXCEL7</c> 在前（见 <see cref="Hta.Core.ExcelLaunch.WindowClasses"/>）；单类版本留着给未来的应用用。</para>
    /// </summary>
    public static object? TryAttachToWindow(IReadOnlyList<string> classNames, Func<int, bool> acceptPid, bool quiet = false)
    {
        foreach (var className in classNames)
        {
            var hwnd = FindWindow(className, acceptPid);
            if (hwnd == IntPtr.Zero) continue;

            var app = FromWindow(hwnd, quiet);
            if (app is not null)
            {
                if (!quiet) Trace?.Invoke($"从窗口附着成功：{className}（hwnd=0x{hwnd:X}）");
                return app;
            }
            // 这一类窗口在、但取不到对象模型：换下一个类再试，不要在这里放弃
        }

        if (!quiet) Trace?.Invoke($"没有可附着的窗口（试过 {string.Join(" / ", classNames)}）");
        return null;
    }

    /// <summary>找一个窗口的句柄（纯枚举，不发跨进程消息）。</summary>
    public static IntPtr FindWindowHandle(string className, Func<int, bool> acceptPid) =>
        FindWindow(className, acceptPid);

    /// <summary>
    /// 只"看"窗口、不碰 COM 地等一个窗口出现，返回句柄（超时返回 <see cref="IntPtr.Zero"/>）。
    /// <para>
    /// 为什么要单独有这条路：<c>AccessibleObjectFromWindow</c> 是跨进程同步调用，会往目标 UI 线程
    /// 发 WM_GETOBJECT。应用还在装载时这么叫，等于在它启动的关键路径上反复敲它——实测能让 Excel
    /// 卡到 60 秒后弹「内存或磁盘空间不足」。所以启动阶段只能纯看窗口，等窗口齐了再附着一次。
    /// </para>
    /// </summary>
    public static IntPtr WaitForWindow(string className, Func<int, bool> acceptPid, int timeoutMs, int pollMs = 100)
    {
        var deadline = Environment.TickCount64 + timeoutMs;
        while (Environment.TickCount64 < deadline)
        {
            var hwnd = FindWindow(className, acceptPid);
            if (hwnd != IntPtr.Zero) return hwnd;
            Thread.Sleep(pollMs);
        }

        return IntPtr.Zero;
    }

    /// <summary>对一个已知句柄做"取对象模型"这一步（会走 WM_GETOBJECT，调用前先确认窗口已就绪）。</summary>
    public static object? AttachToHandle(IntPtr hwnd, string className, bool quiet = false)
    {
        if (hwnd == IntPtr.Zero) return null;
        var app = FromWindow(hwnd, quiet);
        if (app is not null && !quiet)
            Trace?.Invoke($"从窗口附着成功：{className}（hwnd=0x{hwnd:X}）");
        return app;
    }

    private static object? FromWindow(IntPtr hwnd, bool quiet)
    {
        try
        {
            var iid = Dispatch;
            var hr = AccessibleObjectFromWindow(hwnd, ObjIdNativeOm, ref iid, out var window);
            if (hr != 0 || window is null)
            {
                if (!quiet) Trace?.Invoke($"AccessibleObjectFromWindow 失败 hr=0x{hr:X8}（hwnd=0x{hwnd:X}）");
                return null;
            }

            // 拿到的通常是 Window 对象，Application 才是我们真正要的那个
            return Prop(window, "Application") ?? window;
        }
        catch (Exception ex)
        {
            if (!quiet) Trace?.Invoke($"从窗口附着失败：{ex.Message}");
            return null;
        }
    }

    /// <summary>
    /// 找某个类名的窗口：先比顶层窗口自己，再往下找子窗口。
    /// <para>Excel 的 <c>EXCEL7</c> 是 <c>XLDESK</c> 的子窗口，<c>EnumWindows</c> 只看顶层，直接按类名找必然"没找到"。</para>
    /// </summary>
    private static IntPtr FindWindow(string className, Func<int, bool> acceptPid)
    {
        var found = IntPtr.Zero;
        EnumWindows((hwnd, _) =>
        {
            GetWindowThreadProcessId(hwnd, out var pid);
            if (!acceptPid((int)pid)) return true;

            if (string.Equals(ClassOf(hwnd), className, StringComparison.Ordinal))
            {
                found = hwnd;
                return false;
            }

            var child = FindChild(hwnd, className);
            if (child != IntPtr.Zero)
            {
                found = child;
                return false;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    private static IntPtr FindChild(IntPtr parent, string className)
    {
        var found = IntPtr.Zero;
        EnumChildWindows(parent, (hwnd, _) =>
        {
            if (!string.Equals(ClassOf(hwnd), className, StringComparison.Ordinal)) return true;
            found = hwnd;
            return false;
        }, IntPtr.Zero);
        return found;
    }

    private static string ClassOf(IntPtr hwnd)
    {
        var buffer = new System.Text.StringBuilder(64);
        return GetClassName(hwnd, buffer, buffer.Capacity) == 0 ? "" : buffer.ToString();
    }

    /// <summary>取正在运行的实例；没有则返回 null。</summary>
    public static object? TryGetActive(string progId, bool quiet = false)
    {
        var hr = CLSIDFromProgID(progId, out var clsid);
        if (hr != 0)
        {
            if (!quiet) Trace?.Invoke($"CLSIDFromProgID({progId}) 失败 hr=0x{hr:X8}");
            return null;
        }
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                GetActiveObject(ref clsid, IntPtr.Zero, out var target);
                return target;
            }
            catch (COMException ex) when (Transient(ex) && attempt < RetryAttempts)
            {
                RetryTrace($"GetActiveObject({progId})", attempt);
            }
            catch (COMException ex)
            {
                // 正常情况就是"没在跑"，但排查时这两行能立刻分出是"没人登记"还是"看得见却拿不到"
                if (!quiet) Trace?.Invoke($"GetActiveObject 未命中 hr=0x{ex.HResult:X8}（{ex.Message}）");
                return null;
            }
        }
    }

    public static object Create(string progId)
    {
        var type = Type.GetTypeFromProgID(progId)
                   ?? throw new OpException($"本机未注册 {progId}，请先安装对应应用");

        for (var attempt = 1; ; attempt++)
        {
            try
            {
                return Activator.CreateInstance(type) ?? throw new OpException($"{progId} 创建失败");
            }
            catch (COMException ex) when (Transient(ex) && attempt < RetryAttempts)
            {
                // 上一个实例刚被关掉时，COM 会先拒几拍：这里重试比让命令失败更合理
                RetryTrace($"启动 {progId}", attempt);
            }
            catch (COMException ex)
            {
                throw new OpException($"启动 {progId} 失败：{ex.Message}");
            }
        }
    }

    public static object? Prop(object target, string name, params object?[] args) =>
        Invoke(target, name, GetFlag, args);

    public static void Set(object target, string name, params object?[] args) =>
        Invoke(target, name, SetFlag, args);

    public static object? Run(object target, string name, params object?[] args) =>
        Invoke(target, name, CallFlag, args);

    private static object? Invoke(object target, string name, BindingFlags flags, object?[] args)
    {
        for (var attempt = 1; ; attempt++)
        {
            try
            {
                return target.GetType().InvokeMember(name, flags, null, target, args);
            }
            catch (TargetInvocationException ex) when (ex.InnerException is COMException com && Transient(com) && attempt < RetryAttempts)
            {
                RetryTrace(name, attempt);
            }
            catch (COMException com) when (Transient(com) && attempt < RetryAttempts)
            {
                RetryTrace(name, attempt);
            }
            catch (TargetInvocationException ex) when (ex.InnerException is not null)
            {
                // 把 COM 原始异常抛出去，让 Engine.Describe 输出 HRESULT
                ExceptionDispatchInfo.Capture(ex.InnerException).Throw();
                throw;
            }
            catch (MissingMemberException)
            {
                throw new OpException($"{target.GetType().Name} 没有成员 {name}（该应用版本可能不支持此操作）");
            }
        }
    }

    /// <summary>被拒后等一小会儿再试：对端忙的时间通常是几十毫秒到几百毫秒。</summary>
    private static void RetryTrace(string name, int attempt)
    {
        Trace?.Invoke($"对端忙，{name} 被拒绝，{attempt * 100}ms 后重试（第 {attempt + 1}/{RetryAttempts} 次）");
        Thread.Sleep(attempt * 100);
    }

    public static string? Text(object? value) => value switch
    {
        null => null,
        string s => s,
        _ => Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture),
    };

    public static int Int(object? value) => value switch
    {
        null => 0,
        int i => i,
        double d => (int)Math.Round(d),
        _ => Convert.ToInt32(value, System.Globalization.CultureInfo.InvariantCulture),
    };

    public static bool? Bool(object? value) => value switch
    {
        null => null,
        bool b => b,
        int i => i != 0,
        _ => null,
    };
}