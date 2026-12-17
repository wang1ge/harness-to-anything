using System.Diagnostics;
using System.IO;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Automation;
using Hta.Core;
using Hta.Core;

namespace Hta.Uia;

/// <summary>
/// 通用 UIA 适配器（L1）：不针对具体软件，按“进程 + 窗口标题 + 控件选择器”操作。
/// 走的是 Windows UI Automation 的控件树与模式（Invoke/Value/SelectionItem/...），
/// 不看像素、不移动鼠标。
/// </summary>
public sealed class UiaAdapter : IAppAdapter
{
    private const int MaxTreeNodes = 300;
    private const int MaxWalkNodes = 2000;
    private const double MinWindowArea = 300 * 300;

    /// <summary>本次由 uia.launch 拉起来的进程；收尾时只关这些，用户自己开的一个都不碰。</summary>
    private readonly List<int> _launched = new();

    public string Name => "uia";
    public CapabilityPack Pack { get; }
    public string Layer => "L1";

    public UiaAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
    }

    private static string LoadPackJson()
    {
        using var stream = typeof(UiaAdapter).Assembly.GetManifestResourceStream("Hta.Uia.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Uia.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        return Task.FromResult(Guarded(op, () =>
        {
            var outcome = op switch
            {
                "tree" => Tree(args),
                "window" => WindowOp(args),
                "find" => FindOp(args),
                "click" => Click(args),
                "type" => Type(args),
                "read" => Read(args),
                "keys" => Keys(args),
                "chat" => Chat(args),
                "copy" => CopyPaste(args, "c", "copy"),
                "paste" => CopyPaste(args, "v", "paste"),
                "menu" => Menu(args),
                "wait" => Wait(args, ct),
                "launch" => Launch(args, ct),
                _ => throw new OpException($"uia 适配器没有 op {op}"),
            };
            return VerifyAfter(op, args, outcome);
        }));
    }

    private static OpOutcome Guarded(string op, Func<OpOutcome> run)
    {
        try
        {
            return run();
        }
        catch (OpException)
        {
            throw;
        }
        catch (ElementNotAvailableException ex)
        {
            throw new OpException($"uia.{op} 失败：控件已经不存在（窗口被关或界面刷新）——{ex.Message}");
        }
        catch (ElementNotEnabledException ex)
        {
            throw new OpException($"uia.{op} 失败：控件当前不可用——{ex.Message}");
        }
        catch (InvalidOperationException ex)
        {
            throw new OpException($"uia.{op} 失败：{ex.Message}");
        }
        catch (COMException ex)
        {
            throw new OpException($"uia.{op} 失败：COM 调用失败 (0x{ex.HResult:X8})：{ex.Message}");
        }
    }

    // ---------------- 目标窗口 ----------------

    private AutomationElement ResolveWindow(Args args)
    {
        var process = args.Str("process");
        var title = args.Str("title");
        var hwnd = args.Int("hwnd", 0);

        if (hwnd != 0) return AutomationElement.FromHandle(new IntPtr(hwnd));
        if (string.IsNullOrWhiteSpace(process) && string.IsNullOrWhiteSpace(title))
            throw new OpException("需要 process 或 title 指定目标窗口（也可以给 hwnd）");

        var pids = ResolvePids(process);
        var titlePattern = title is null ? null : Wildcard(title);
        var classPattern = args.Str("winclass") is { Length: > 0 } wc ? Wildcard(wc) : null;

        var candidates = new List<(AutomationElement Element, string Name, bool Off, double Area)>();

        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(
                     TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var current = window.Current;
                if (pids is not null && !pids.Contains(current.ProcessId)) continue;
                if (titlePattern is not null && !titlePattern.IsMatch(current.Name ?? "")) continue;
                if (classPattern is not null && !classPattern.IsMatch(current.ClassName ?? "")) continue;

                var rect = current.BoundingRectangle;
                var area = rect.IsEmpty ? 0 : rect.Width * rect.Height;
                candidates.Add((window, current.Name ?? "", current.IsOffscreen, area));
            }
            catch (ElementNotAvailableException)
            {
                // 窗口刚好在关闭，跳过
            }
        }

        if (candidates.Count > 0)
        {
            // 同一个进程常常有好几个顶层窗口（隐藏的、0×0 的、空标题的）。
            // 有标题的优先，其次面积大的，最后才看 IsOffscreen——UIA 对 WinUI 窗口
            // 常把可见窗口也报 off=true，所以 off 只能当兜底参考。
            // 托盘窗/隐藏窗（微信 262×296、资源管理器隐藏窗）会抢到选择：
            // 只要存在 ≥ 300×300 的候选，就把更小的排后面。
            var viable = candidates.Where(c => c.Area >= MinWindowArea).ToList();
            var pool = viable.Count > 0 ? viable : candidates;

            return pool
                .OrderByDescending(c => c.Name.Length > 0)
                .ThenByDescending(c => c.Area)
                .ThenBy(c => c.Off)
                .First().Element;
        }

        var wanted = string.Join(", ", new[] { process, title }.Where(x => !string.IsNullOrWhiteSpace(x)));
        throw new OpException($"找不到窗口（{wanted}）。直接跑不带参数的 uia.tree 会列出桌面上所有顶层窗口。");
    }

    /// <summary>
    /// 动作后的内建校验：<c>verify=closed</c> / <c>visible</c> / <c>text</c>（配合 <c>verify_text</c>）。
    /// 不设就原样返回；设了却没通过就抛错——「动作发了但界面没变」不该悄悄返回 ok。
    /// </summary>
    private OpOutcome VerifyAfter(string op, Args args, OpOutcome outcome)
    {
        var kind = VerifySpec.ParseKind(args.Str("verify"));
        if (kind == VerifySpec.Kind.None) return outcome;

        var timeout = args.Int("verify_timeout", 3000);
        var expected = VerifySpec.Required(args.Str("verify_text"), args.Str("text"));
        if (kind == VerifySpec.Kind.Text && expected.Length == 0)
            throw new OpException($"uia.{op}：verify=text 要给 verify_text（或 text）作为期望值");

        var what = VerifySpec.Name(kind);
        var sw = System.Diagnostics.Stopwatch.StartNew();
        var last = "";
        while (true)
        {
            var (found, visible, title, text) = ProbeWindow(args);
            last = found ? $"窗口「{title}」visible={visible}" : "窗口不存在";

            // 文本可能读不到（Qt 自绘、Win11 记事本的 RichEdit），但窗口标题往往就带着它。
            var haystack = string.IsNullOrEmpty(text) ? title : text + "\n" + title;
            var ok = VerifySpec.Satisfied(kind, found, visible, haystack, expected);
            if (ok)
            {
                var note = $"verify={what} 通过（{sw.ElapsedMilliseconds} ms）";
                return OpOutcome.Of(outcome.Data, outcome.Diff is null ? note : outcome.Diff + "；" + note);
            }
            if (sw.ElapsedMilliseconds >= timeout) break;
            Thread.Sleep(100);
        }

        throw new OpException(
            $"uia.{op}：verify={what} 未通过（等了 {timeout} ms，最后看到 {last}）——动作发了，但界面没变成期望的样子");
    }

    /// <summary>不抛异常地看一眼目标窗口，供 verify 轮询用。</summary>
    private static (bool Found, bool Visible, string Title, string? Text) ProbeWindow(Args args)
    {
        var hwndArg = args.Int("hwnd", 0);
        if (hwndArg != 0)
        {
            var handle = new IntPtr(hwndArg);
            if (!IsWindow(handle)) return (false, false, "", null);
            try
            {
                var one = AutomationElement.FromHandle(handle);
                return (true, IsWindowVisible(handle), one.Current.Name ?? "", null);
            }
            catch (ElementNotAvailableException)
            {
                return (false, false, "", null);
            }
        }

        var process = args.Str("process");
        var title = args.Str("title");
        var pids = new HashSet<int>();
        if (!string.IsNullOrWhiteSpace(process))
        {
            var name = process.Trim();
            if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) name = name[..^4];
            pids = Process.GetProcessesByName(name).Select(p => p.Id).ToHashSet();
            if (pids.Count == 0) return (false, false, "", null);
        }

        var titlePattern = title is null ? null : Wildcard(title);
        AutomationElement? best = null;
        var bestName = "";
        var bestVisible = false;
        var bestArea = -1.0;

        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(
                     TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var current = window.Current;
                if (pids.Count > 0 && !pids.Contains(current.ProcessId)) continue;
                if (titlePattern is not null && !titlePattern.IsMatch(current.Name ?? "")) continue;

                var rect = current.BoundingRectangle;
                var area = rect.IsEmpty ? 0 : rect.Width * rect.Height;
                if (area <= bestArea) continue;

                best = window;
                bestName = current.Name ?? "";
                bestArea = area;
                bestVisible = IsWindowVisible(new IntPtr(current.NativeWindowHandle));
            }
            catch (ElementNotAvailableException)
            {
                // 窗口正在关闭，跳过
            }
        }

        if (best is null) return (false, false, "", null);
        return (true, bestVisible, bestName, TryReadText(null, best));
    }

    private static HashSet<int>? ResolvePids(string? process)
    {
        if (string.IsNullOrWhiteSpace(process)) return null;
        var name = process.Trim();
        if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) name = name[..^4];

        var pids = Process.GetProcessesByName(name).Select(p => p.Id).ToHashSet();
        if (pids.Count == 0) throw new OpException($"进程 {name} 没在运行（先把它打开）");
        return pids;
    }

    // ---------------- 控件选择 ----------------

    private sealed record ElementInfo(
        AutomationElement Element,
        int Index,
        string Type,
        string Name,
        string Id,
        string Class,
        bool Enabled,
        bool Offscreen,
        string Ref);

    private sealed record RefNode(
        AutomationElement Element,
        int Depth,
        string Type,
        string Name,
        string Id,
        string Class,
        bool Enabled,
        bool Offscreen,
        string Ref);

    /// <summary>
    /// 从窗口根按广度优先走一遍，给每个节点算出稳定 ref。
    /// ref = 祖先链特征 + 本节点特征 + 同名兄弟序号 的哈希，界面重绘后不变。
    /// 顶层窗口的 Name/AutomationId 不参与特征（标题常带文件名、正文，会连累整棵子树）。
    /// </summary>
    private static List<RefNode> WalkWithRefs(AutomationElement window, int depth = 8, int maxNodes = MaxWalkNodes)
    {
        var nodes = new List<RefNode>();
        var queue = new Queue<(AutomationElement Element, int Level, string[] Chain)>();
        queue.Enqueue((window, 0, Array.Empty<string>()));
        var ordinals = new Dictionary<string, Dictionary<string, int>>(StringComparer.Ordinal);
        var walker = TreeWalker.ControlViewWalker;

        while (queue.Count > 0 && nodes.Count < maxNodes)
        {
            var (element, level, chain) = queue.Dequeue();

            string type, name, id, cls;
            bool enabled, offscreen;
            try
            {
                var current = element.Current;
                type = ControlTypeName(current.ControlType);
                name = current.Name ?? "";
                id = current.AutomationId ?? "";
                cls = current.ClassName ?? "";
                enabled = current.IsEnabled;
                offscreen = current.IsOffscreen;
            }
            catch (ElementNotAvailableException)
            {
                continue;
            }

            var selfKey = level == 0
                ? Refs.NodeKey(type, "", "", cls)
                : Refs.NodeKey(type, id, name, cls);
            var parentKey = string.Join('\u0003', chain);
            if (!ordinals.TryGetValue(parentKey, out var counts))
            {
                counts = new Dictionary<string, int>(StringComparer.Ordinal);
                ordinals[parentKey] = counts;
            }

            counts.TryGetValue(selfKey, out var ordinal);
            counts[selfKey] = ordinal + 1;

            nodes.Add(new RefNode(element, level, type, name, id, cls, enabled, offscreen,
                Refs.Combine(chain, selfKey, ordinal)));

            if (level >= depth) continue;

            try
            {
                var child = walker.GetFirstChild(element);
                while (child is not null)
                {
                    queue.Enqueue((child, level + 1, chain.Append($"{selfKey}#{ordinal}").ToArray()));
                    child = walker.GetNextSibling(child);
                }
            }
            catch (ElementNotAvailableException)
            {
                // 界面在变，跳过这一支
            }
        }

        return nodes;
    }

    private static RefNode ResolveRef(AutomationElement window, string r)
    {
        var hit = WalkWithRefs(window).FirstOrDefault(n => string.Equals(n.Ref, r, StringComparison.Ordinal));
        return hit ?? throw new OpException(
            $"ref {r} 在当前窗口里已经不存在（界面变了或窗口换了）。重新跑 uia.tree 拿新的 ref。");
    }

    private static List<ElementInfo> Select(AutomationElement window, Args args)
    {
        var refArg = args.Str("ref");
        if (!string.IsNullOrWhiteSpace(refArg))
        {
            var node = ResolveRef(window, refArg.Trim());
            return new List<ElementInfo>
            {
                new(node.Element, 0, node.Type, node.Name, node.Id, node.Class, node.Enabled, node.Offscreen, node.Ref),
            };
        }

        var name = args.Str("name");
        var type = args.Str("type");
        var id = args.Str("id");
        var cls = args.Str("class");

        Condition condition = Condition.TrueCondition;
        if (!string.IsNullOrEmpty(id))
        {
            condition = new PropertyCondition(AutomationElement.AutomationIdProperty, id);
        }
        else if (!string.IsNullOrEmpty(type))
        {
            condition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlTypeOf(type));
        }
        else if (!string.IsNullOrEmpty(name) && !name.Contains('*') && !name.Contains('?'))
        {
            condition = new PropertyCondition(AutomationElement.NameProperty, name);
        }

        var namePattern = string.IsNullOrEmpty(name) ? null : Wildcard(name);
        var results = new List<ElementInfo>();
        var index = 0;

        foreach (AutomationElement element in window.FindAll(TreeScope.Descendants, condition))
        {
            try
            {
                var current = element.Current;
                var elementName = current.Name ?? "";
                if (namePattern is not null && !namePattern.IsMatch(elementName)) continue;
                if (!string.IsNullOrEmpty(cls) &&
                    !string.Equals(current.ClassName, cls, StringComparison.OrdinalIgnoreCase)) continue;

                results.Add(new ElementInfo(
                    element,
                    index++,
                    ControlTypeName(current.ControlType),
                    elementName,
                    current.AutomationId ?? "",
                    current.ClassName ?? "",
                    current.IsEnabled,
                    current.IsOffscreen,
                    ""));
            }
            catch (ElementNotAvailableException)
            {
                // 枚举期间界面变化，跳过
            }
        }

        return results;
    }

    private ElementInfo Pick(Args args, string op)
    {
        var window = ResolveWindow(args);
        var all = Select(window, args);
        if (all.Count == 0)
            throw new OpException($"uia.{op}：没找到匹配的控件（把 name/type/id 放宽一点，或先跑 uia.tree）");

        var index = args.Int("index", 0);
        if (index < 0 || index >= all.Count)
            throw new OpException($"uia.{op}：index={index} 越界，匹配到 {all.Count} 个控件");

        return all[index];
    }

    // ---------------- ops ----------------

    private OpOutcome Tree(Args args)
    {
        if (string.IsNullOrWhiteSpace(args.Str("process")) &&
            string.IsNullOrWhiteSpace(args.Str("title")) &&
            args.Int("hwnd", 0) == 0)
        {
            return ListWindows();
        }

        var showAll = args.Bool("all");
        var depth = Math.Clamp(args.Int("depth", 3), 1, 8);
        var window = ResolveWindow(args);

        var root = window;
        var rootRef = args.Str("ref");
        if (!string.IsNullOrWhiteSpace(rootRef))
        {
            root = ResolveRef(window, rootRef.Trim()).Element;
        }

        var walked = WalkWithRefs(root, depth, MaxWalkNodes);
        var nodes = new List<object>();
        var truncated = walked.Count >= MaxWalkNodes;
        foreach (var node in walked)
        {
            // 无名无 id 的容器不输出，但它的子节点已经由 WalkWithRefs 走过了
            if (!showAll && node.Name.Length == 0 && node.Id.Length == 0) continue;
            if (nodes.Count >= MaxTreeNodes)
            {
                truncated = true;
                break;
            }

            nodes.Add(new
            {
                d = node.Depth,
                type = node.Type,
                name = node.Name,
                id = node.Id,
                cls = node.Class,
                en = node.Enabled,
                off = node.Offscreen,
                r = node.Ref,
            });
        }

        var win = window.Current;
        return OpOutcome.Of(new
        {
            window = new { pid = win.ProcessId, title = win.Name, cls = win.ClassName },
            root = rootRef ?? "",
            count = nodes.Count,
            truncated,
            nodes,
        }, $"扫描窗口 \"{win.Name}\"：{nodes.Count} 个节点（每个节点带 ref，可直接用于 click/type/read/wait）");
    }

    /// <summary>不带选择器时列出桌面顶层窗口——先看有哪些，再决定 process/title。</summary>
    private static OpOutcome ListWindows()
    {
        var nodes = new List<object>();

        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(
                     TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var current = window.Current;
                if (string.IsNullOrEmpty(current.Name) && current.ProcessId == 0) continue;
                nodes.Add(new
                {
                    d = 0,
                    pid = current.ProcessId,
                    type = ControlTypeName(current.ControlType),
                    name = current.Name ?? "",
                    id = current.AutomationId ?? "",
                    cls = current.ClassName ?? "",
                    en = current.IsEnabled,
                    off = current.IsOffscreen,
                });
            }
            catch (ElementNotAvailableException)
            {
                // 窗口刚好在关闭
            }
        }

        return OpOutcome.Of(new { count = nodes.Count, nodes }, $"桌面上有 {nodes.Count} 个顶层窗口");
    }

    private OpOutcome FindOp(Args args)
    {
        var window = ResolveWindow(args);
        var matches = Select(window, args);
        var walked = matches.Any(m => m.Ref.Length == 0) ? WalkWithRefs(window) : null;
        var list = matches.Take(50).Select(m => new
        {
            index = m.Index,
            type = m.Type,
            name = m.Name,
            id = m.Id,
            cls = m.Class,
            en = m.Enabled,
            off = m.Offscreen,
            r = m.Ref.Length > 0 ? m.Ref : RefOf(walked!, m.Element),
        }).ToList();

        var win = window.Current;
        return OpOutcome.Of(new
        {
            window = new { pid = win.ProcessId, title = win.Name },
            count = matches.Count,
            matches = list,
        }, $"在 \"{win.Name}\" 里找到 {matches.Count} 个匹配");
    }

    private static string RefOf(List<RefNode> nodes, AutomationElement element) =>
        nodes.FirstOrDefault(n => n.Element.Equals(element))?.Ref ?? "";

    private OpOutcome Click(Args args)
    {
        var hit = Pick(args, "click");
        if (!hit.Enabled)
            throw new OpException($"uia.click：控件 \"{hit.Name}\"（{hit.Type}）当前是禁用状态");

        var tried = new List<string>();

        if (TryPattern<InvokePattern>(hit.Element, InvokePattern.Pattern, p => p.Invoke(), "Invoke", tried)) { }
        else if (TryPattern<TogglePattern>(hit.Element, TogglePattern.Pattern, p => p.Toggle(), "Toggle", tried)) { }
        else if (TryPattern<SelectionItemPattern>(hit.Element, SelectionItemPattern.Pattern, p => p.Select(), "SelectionItem", tried)) { }
        else if (TryPattern<ExpandCollapsePattern>(hit.Element, ExpandCollapsePattern.Pattern, p =>
                 {
                     if (p.Current.ExpandCollapseState == ExpandCollapseState.Collapsed) p.Expand();
                     else p.Collapse();
                 }, "ExpandCollapse", tried))
        {
        }
        else
        {
            var supported = string.Join(", ", hit.Element.GetSupportedPatterns().Select(p => p.ProgrammaticName));
            throw new OpException($"uia.click：控件 \"{hit.Name}\"（{hit.Type}）不支持可用的动作模式。"
                                  + $"已尝试：{string.Join(" / ", tried)}；它支持：{supported}");
        }

        return OpOutcome.Of(new
        {
            clicked = new { type = hit.Type, name = hit.Name, id = hit.Id, index = hit.Index, r = hit.Ref },
        }, $"点击 {hit.Type} \"{hit.Name}\"");
    }

    private static bool TryPattern<T>(AutomationElement element, AutomationPattern pattern,
        Action<T> action, string label, List<string> tried) where T : class
    {
        tried.Add(label);
        if (!element.TryGetCurrentPattern(pattern, out var raw) || raw is not T typed) return false;
        action(typed);
        return true;
    }

    /// <summary>
    /// 一次走完「搜索会话 → 进入 → 可选发一条消息」。
    /// 拆成多条 op 时，中间任何停顿都可能让会话被切走（2026-12-10 的误发就是这么来的）。
    /// </summary>
    private OpOutcome Chat(Args args)
    {
        var chat = (args.Str("chat") ?? "").Trim();
        if (chat.Length == 0) throw new OpException("uia.chat：需要 chat（要搜索并进入的会话名）");

        var message = args.Str("message") ?? "";
        var focusWaitMs = Math.Clamp(args.Int("focus_wait", 800), 0, 5000);
        var settleMs = Math.Clamp(args.Int("settle", 400), 0, 5000);

        var window = ResolveWindow(args);
        var pid = window.Current.ProcessId;
        EnsureForeground(window, pid, window.Current.Name, "chat", args.Bool("foreground", true));

        SendCombos(KeySeq.Parse("ctrl+f"), 25, "chat");
        Thread.Sleep(focusWaitMs); // 等搜索框立起来，太早会打进消息输入框
        SendText(chat, "chat");
        SendCombos(KeySeq.Parse("enter"), 25, "chat");
        Thread.Sleep(settleMs); // 等会话打开、消息输入框拿到焦点

        if (message.Length > 0)
        {
            SendText(message, "chat");
            Thread.Sleep(80);
            SendCombos(KeySeq.Parse("enter"), 25, "chat");
        }

        return OpOutcome.Of(new
        {
            chat,
            sent = message.Length > 0,
            chars = message.Length,
        }, message.Length > 0
            ? $"进会话 \"{chat}\" 并发送 {message.Length} 字"
            : $"搜索并进入会话 \"{chat}\"");
    }

    private OpOutcome Type(Args args)
    {
        var text = args.StrReq("text");
        var focusKeys = args.Str("focus_keys") ?? "";
        var hit = Pick(args, "type");

        if (!hit.Enabled)
            throw new OpException($"uia.type：控件 \"{hit.Name}\"（{hit.Type}）是禁用状态");

        if (hit.Element.TryGetCurrentPattern(ValuePattern.Pattern, out var raw) && raw is ValuePattern value)
        {
            value.SetValue(text);
            return OpOutcome.Of(new
            {
                typed = new { type = hit.Type, name = hit.Name, id = hit.Id, chars = text.Length, r = hit.Ref },
            }, $"向 \"{hit.Name}\" 写入 {text.Length} 字");
        }


        // 现代控件（WinUI / RichEdit / Qt 自绘）大多没有 ValuePattern，退到键盘输入。
        // 只允许往“当前前台就是目标进程”的窗口里打字，避免把字打到别的应用。
        TypeViaKeyboard(hit, text, focusKeys, args.Bool("unsafe"), args.Int("focus_wait", 600), args.Bool("foreground", true));

        // submit：打完字立刻回车（搜索框场景要的就是这一个动作）。
        // 拆成两个 op 时，中间的等待会让微信关掉搜索浮层，回车就落到会话列表上了。
        if (args.Bool("submit")) SendCombos(KeySeq.Parse("enter"), 25, "type");

        return OpOutcome.Of(new
        {
            typed = new { type = hit.Type, name = hit.Name, id = hit.Id, chars = text.Length, via = "keyboard", r = hit.Ref },
        }, $"向 \"{hit.Name}\" 写入 {text.Length} 字（键盘输入）");
    }

    private static void TypeViaKeyboard(ElementInfo hit, string text, string focusKeys, bool allowUnsafe, int focusWaitMs, bool activate)
    {
        var pid = hit.Element.Current.ProcessId;
        var processName = ProcessNameOf(pid);

        // 微信这类整窗自绘的宿主，键盘输入会落进它当前有焦点的输入框（主窗就是消息输入框）。
        // 没给 focus_keys 时直接拒绝，避免把搜索词当消息发出去。
        if (focusKeys.Length == 0 && !allowUnsafe && KeyGuard.NeedsFocusKeys(processName))
            throw new OpException(
                $"uia.type：{processName} 是整窗自绘窗口，直接打字会落进它当前有焦点的输入框（微信主窗是消息输入框，会误发消息）。" +
                "先给 focus_keys（例如 \"ctrl+f\" 打开搜索），或显式 unsafe=true");

        EnsureForeground(hit.Element, pid, hit.Name, "type", activate);

        if (focusKeys.Length > 0)
        {
            SendCombos(KeySeq.Parse(focusKeys), 25, "type");
            // 等目标应用把搜索框立起来：微信 4.x 实测约 300–800 ms。
            // 太短会把字打到「上一个有焦点的控件」——主窗那个就是消息输入框，会误发消息。
            Thread.Sleep(Math.Clamp(focusWaitMs, 0, 5000));
        }

        var focused = true;
        try
        {
            hit.Element.SetFocus();
        }
        catch (Exception)
        {
            // Qt 自绘窗口（微信 4.x 等）整窗没有可聚焦元素，SetFocus 必然失败。
            // 只要前台已经是目标进程，键盘输入仍会进它自己的焦点控件，可以继续。
            focused = false;
        }

        if (!focused && ForegroundPid() != pid)
            throw new OpException($"uia.type：控件 \"{hit.Name}\" 无法获得焦点，且它所在进程不是前台（前台 pid={ForegroundPid()}），拒绝盲打");

        Thread.Sleep(80);

        SendText(text, "type");
    }

    /// <summary>把字符串当成 Unicode 按键发出去（Qt 自绘控件唯一可靠的输入方式）。</summary>
    private static void SendText(string text, string op)
    {
        var inputs = new List<INPUT>(text.Length * 2);
        foreach (var ch in text)
        {
            if (ch == '\r') continue;
            if (ch == '\n')
            {
                inputs.Add(KeyInput(0x0D, 0));
                inputs.Add(KeyInput(0x0D, KeyEventKeyUp));
                continue;
            }

            inputs.Add(KeyInput(ch, KeyEventUnicode));
            inputs.Add(KeyInput(ch, KeyEventUnicode | KeyEventKeyUp));
        }

        SendInputs(inputs, op);
    }

    private static string ProcessNameOf(int pid)
    {
        try { return System.Diagnostics.Process.GetProcessById(pid).ProcessName; }
        catch { return ""; }
    }

    /// <summary>当前前台窗口所属进程 pid（无前台时为 0）。</summary>
    private static uint ForegroundPid()
    {
        GetWindowThreadProcessId(GetForegroundWindow(), out var pid);
        return pid;
    }

    /// <summary>
    /// `uia.window`：只读地报告目标窗口的前台/可见/最小化状态，不改任何东西。
    /// 用来区分「窗口在前台」和「窗口在后台」——`type/keys/menu` 的 `foreground=false`
    /// 就是按这个口径拒绝盲目按键的。
    /// </summary>
    private OpOutcome WindowOp(Args args)
    {
        var window = ResolveWindow(args);
        var current = window.Current;
        var pid = current.ProcessId;
        var hwnd = current.NativeWindowHandle;
        var foreground = ForegroundPid() == (uint)pid;
        var visible = IsWindowVisible(new IntPtr(hwnd));
        var minimized = IsIconic(new IntPtr(hwnd));

        return OpOutcome.Of(new
        {
            pid,
            title = current.Name ?? "",
            winclass = current.ClassName ?? "",
            hwnd,
            foreground,
            visible,
            minimized,
            offscreen = current.IsOffscreen,
        }, $"窗口「{current.Name}」{(foreground ? "在前台" : "在后台")}"
           + $"（visible={visible}, minimized={minimized}）");
    }

    /// <summary>把控件所属的顶层窗口切到前台；切不过去就报错，绝不盲打。</summary>
    private static void EnsureForeground(AutomationElement element, int pid, string controlName, string op = "type",
        bool activate = true)
    {
        var foreground = GetForegroundWindow();
        GetWindowThreadProcessId(foreground, out var foregroundPid);

        // 从控件往上找到顶层窗口（RootElement 的直接子节点）
        var top = element;
        var parent = TreeWalker.ControlViewWalker.GetParent(top);
        while (parent is not null && parent != AutomationElement.RootElement)
        {
            top = parent;
            parent = TreeWalker.ControlViewWalker.GetParent(top);
        }

        var hwnd = top.Current.NativeWindowHandle;

        // 已经是前台但最小化了：先把窗口还原，否则键盘输入会被丢进最小化窗口。
        if (foregroundPid == pid)
        {
            if (hwnd != 0 && IsIconic(new IntPtr(hwnd)))
            {
                ShowWindow(new IntPtr(hwnd), SwRestore);
                Thread.Sleep(150);
            }
            return;
        }

        // foreground=false：不抢前台，但也不盲打——直接拒绝并说明原因，
        // 让调用方自己决定“先点一下窗口再重试”还是“换个不需要键盘的 op”。
        if (!activate)
            throw new OpException(
                $"uia.{op}：控件 \"{controlName}\" 需要键盘输入，但目标窗口不在前台"
                + $"（前台 pid={foregroundPid}，目标 pid={pid}），本次传了 foreground=false，不会自动切前台。"
                + "先让目标窗口到前台（或去掉 foreground=false）再试。");

        if (hwnd != 0 && ForceForeground(new IntPtr(hwnd), pid, 2000)) return;

        throw new OpException($"uia.{op}：控件 \"{controlName}\" 需要键盘输入，但目标窗口切不到前台"
                              + $"（前台 pid={foregroundPid}，目标 pid={pid}）。"
                              + "请手动点一下目标窗口再试，避免把按键打进别的应用。");
    }

    /// <summary>
    /// 把窗口抢到前台：Windows 只允许「当前前台进程」或「刚收到用户输入」的进程抢焦点，
    /// 后台进程直接 SetForegroundWindow 常被静默拒绝。这里用 AttachThreadInput 把自己的
    /// 输入队列挂到前台线程上再抢，并在 <paramref name="budgetMs"/> 内重试。
    /// </summary>
    private static bool ForceForeground(IntPtr hwnd, int pid, int budgetMs)
    {
        var deadline = Environment.TickCount64 + budgetMs;

        while (true)
        {
            if (GetForegroundWindow() == hwnd) return true;

            if (IsIconic(hwnd)) ShowWindow(hwnd, SwRestore);
            SetForegroundWindow(hwnd);
            Thread.Sleep(80);
            if (GetForegroundWindow() == hwnd) return true;

            var foreground = GetForegroundWindow();
            var foregroundThread = GetWindowThreadProcessId(foreground, out _);
            var self = GetCurrentThreadId();

            if (foregroundThread != 0 && foregroundThread != self)
            {
                if (AttachThreadInput(self, foregroundThread, true))
                {
                    try
                    {
                        SetForegroundWindow(hwnd);
                    }
                    finally
                    {
                        AttachThreadInput(self, foregroundThread, false);
                    }
                }
            }

            Thread.Sleep(60);
            if (GetForegroundWindow() == hwnd) return true;

            // Windows 的前台锁还认「刚收到过键盘输入」的进程：先敲一下空 Alt（对别的应用
            // 只是一个无副作用的修饰键），再抢前台，成功率最高。
            keybd_event((byte)VkMenu, 0, 0, UIntPtr.Zero);
            keybd_event((byte)VkMenu, 0, KeyEventKeyUp, UIntPtr.Zero);
            Thread.Sleep(80);
            SetForegroundWindow(hwnd);
            Thread.Sleep(80);
            if (GetForegroundWindow() == hwnd) return true;

            if (Environment.TickCount64 >= deadline) return false;
        }
    }

    private const ushort VkMenu = 0x12;

    /// <summary>按 VK 码发一个按键（wVk 路径，不做 Unicode 转换）。</summary>
    private static INPUT KeyVk(ushort vk, uint flags) => new()
    {
        type = InputKeyboard,
        U = new InputUnion { ki = new KEYBDINPUT { wVk = vk, wScan = 0, dwFlags = flags } },
    };

    private static void SendInputs(IReadOnlyList<INPUT> inputs, string op)
    {
        var buffer = inputs.ToArray();
        if (buffer.Length == 0) return;
        var sent = SendInput((uint)buffer.Length, buffer, Marshal.SizeOf<INPUT>());
        if (sent != buffer.Length)
            throw new OpException($"uia.{op}：键盘输入被系统拒绝（SendInput 返回 {sent}/{buffer.Length}）");
    }

    private static INPUT KeyInput(ushort scan, uint flags) => new()
    {
        type = InputKeyboard,
        U = new InputUnion { ki = new KEYBDINPUT { wVk = 0, wScan = scan, dwFlags = flags } },
    };

    private const uint InputKeyboard = 1;
    private const uint KeyEventKeyUp = 0x0002;
    private const uint KeyEventUnicode = 0x0004;

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);

    private const uint WmClose = 0x0010;

    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    private static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool IsWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    private static extern bool IsIconic(IntPtr hWnd);

    private const int SwRestore = 9;

    [DllImport("user32.dll")]
    private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern uint SendInput(uint count, INPUT[] inputs, int size);

    [DllImport("user32.dll")]
    private static extern uint GetClipboardSequenceNumber();

    [DllImport("user32.dll")]
    private static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool attach);

    [DllImport("kernel32.dll")]
    private static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    private static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);

    private static uint ClipboardSequence() => GetClipboardSequenceNumber();

    [StructLayout(LayoutKind.Sequential)]
    private struct INPUT
    {
        public uint type;
        public InputUnion U;
    }

    [StructLayout(LayoutKind.Explicit)]
    private struct InputUnion
    {
        [FieldOffset(0)] public MOUSEINPUT mi;
        [FieldOffset(0)] public KEYBDINPUT ki;
        [FieldOffset(0)] public HARDWAREINPUT hi;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct MOUSEINPUT
    {
        public int dx;
        public int dy;
        public uint mouseData;
        public uint dwFlags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct KEYBDINPUT
    {
        public ushort wVk;
        public ushort wScan;
        public uint dwFlags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct HARDWAREINPUT
    {
        public uint uMsg;
        public ushort wParamL;
        public ushort wParamH;
    }

    private OpOutcome Read(Args args)
    {
        var hit = Pick(args, "read");

        if (hit.Element.TryGetCurrentPattern(ValuePattern.Pattern, out var rawValue) && rawValue is ValuePattern value)
        {
            return OpOutcome.Of(new { type = hit.Type, name = hit.Name, id = hit.Id, r = hit.Ref, value = value.Current.Value },
                $"读取 \"{hit.Name}\"：{value.Current.Value.Length} 字");
        }

        if (hit.Element.TryGetCurrentPattern(TextPattern.Pattern, out var rawText) && rawText is TextPattern textPattern)
        {
            var text = textPattern.DocumentRange.GetText(-1);
            return OpOutcome.Of(new { type = hit.Type, name = hit.Name, id = hit.Id, r = hit.Ref, text },
                $"读取 \"{hit.Name}\"：{text.Length} 字");
        }

        return OpOutcome.Of(new { type = hit.Type, name = hit.Name, id = hit.Id, r = hit.Ref, text = hit.Name },
            $"读取 \"{hit.Name}\"：{hit.Name.Length} 字");
    }

    // ---------------- keys / menu / wait ----------------

    /// <summary>
    /// 发组合键。目标窗口不在前台先切到前台（切不过去就报错，绝不盲打）；
    /// 给了 name/type/id/ref 时先把那个控件设为焦点再发。
    /// </summary>
    private OpOutcome Keys(Args args)
    {
        var text = args.StrReq("keys");
        var combos = KeySeq.Parse(text);

        if (!args.Bool("unsafe"))
        {
            var danger = KeyGuard.Dangerous(combos);
            if (danger.Count > 0)
                throw new OpException(
                    $"uia.keys：{string.Join("、", danger)} 默认不发送。确认要发请加 unsafe:true。");
        }

        var window = ResolveWindow(args);
        var pid = window.Current.ProcessId;
        EnsureForeground(window, pid, window.Current.Name, "keys", args.Bool("foreground", true));

        if (args.Has("name") || args.Has("type") || args.Has("id") || args.Has("class") || args.Has("ref"))
        {
            var hit = Pick(args, "keys");
            try
            {
                hit.Element.SetFocus();
            }
            catch (Exception ex)
            {
                throw new OpException($"uia.keys：控件 \"{hit.Name}\" 拿不到焦点：{ex.Message}");
            }

            Thread.Sleep(60);
        }

        var delay = Math.Clamp(args.Int("delay", 25), 0, 2000);
        SendCombos(combos, delay, "keys");

        return OpOutcome.Of(new { combos = combos.Count, keys = text },
            $"发送 {combos.Count} 组按键：{text}");
    }

    /// <summary>按顺序发组合键：修饰键 down → 主键 down → 主键 up → 修饰键逆序 up。</summary>
    private static void SendCombos(IReadOnlyList<KeySeq.Combo> combos, int delay, string op)
    {
        foreach (var combo in combos)
        {
            var down = new List<INPUT>();
            foreach (var mod in combo.Modifiers) down.Add(KeyVk(mod, 0));
            down.Add(KeyVk(combo.Key, 0));

            var up = new List<INPUT> { KeyVk(combo.Key, KeyEventKeyUp) };
            for (var i = combo.Modifiers.Count - 1; i >= 0; i--) up.Add(KeyVk(combo.Modifiers[i], KeyEventKeyUp));

            SendInputs(down, op);
            if (delay > 0) Thread.Sleep(delay);
            SendInputs(up, op);
            if (delay > 0) Thread.Sleep(delay);
        }
    }

    /// <summary>
    /// `uia.copy` / `uia.paste`：对目标窗口发 Ctrl+C / Ctrl+V，并（copy 时）等剪贴板序号变化。
    /// 这样调用方不用「发完键再猜有没有成功」——Qt 自绘窗读不回文本，剪贴板序号是唯一可靠的信号。
    /// </summary>
    private OpOutcome CopyPaste(Args args, string key, string op)
    {
        var combos = KeySeq.Parse("ctrl+" + key);

        var window = ResolveWindow(args);
        var pid = window.Current.ProcessId;
        EnsureForeground(window, pid, window.Current.Name, op, args.Bool("foreground", true));

        ElementInfo? hit = null;
        if (args.Has("name") || args.Has("type") || args.Has("id") || args.Has("class") || args.Has("ref"))
        {
            hit = Pick(args, op);
            try
            {
                hit.Element.SetFocus();
                Thread.Sleep(60);
            }
            catch (Exception ex)
            {
                throw new OpException($"uia.{op}：控件 \"{hit.Name}\" 拿不到焦点：{ex.Message}");
            }
        }

        var before = ClipboardSequence();
        var delay = Math.Clamp(args.Int("delay", 25), 0, 2000);
        SendCombos(combos, delay, op);

        var timeout = Math.Clamp(args.Int("timeout", 1500), 0, 30_000);
        var interval = Math.Clamp(args.Int("interval", 40), 10, 500);

        var changed = false;
        if (op == "copy")
        {
            var sw = Stopwatch.StartNew();
            while (ClipboardSequence() == before)
            {
                if (sw.ElapsedMilliseconds >= timeout) break;
                Thread.Sleep(interval);
            }
            changed = ClipboardSequence() != before;
        }

        // Ctrl+C 没反应时（Qt 自绘、部分 WinForms 宿主），退一步：用 TextPattern 读出文本，
        // 自己写进剪贴板。宁可绕路也要给出确定结果，不能"发了键就当复制成功"。
        var via = "keys";
        var length = 0;
        if (op == "copy" && !changed)
        {
            var text = TryReadText(hit?.Element, window);
            if (!string.IsNullOrEmpty(text))
            {
                ClipboardText.Write(text);
                via = "uia-text";
                length = text.Length;
                changed = true;
            }
        }

        var seq = ClipboardSequence();
        return OpOutcome.Of(new { keys = "ctrl+" + key, seq, changed, via, length },
            op == "copy"
                ? (changed
                    ? (via == "keys" ? "已复制到剪贴板" : "Ctrl+C 没反应，改用 UIA 文本写入剪贴板")
                    : "发了 Ctrl+C，但剪贴板没有变化（可能没选中内容，或控件不响应快捷键）")
                : "已发送粘贴（Ctrl+V）");
    }

    /// <summary>按 TextPattern 从控件（或窗口下的文档控件）读出全文，读不到返回 null。</summary>
    private static string? TryReadText(AutomationElement? hit, AutomationElement window)
    {
        var candidates = new List<AutomationElement>();
        if (hit is not null) candidates.Add(hit);

        try
        {
            var cond = new OrCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Document),
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Edit));
            candidates.AddRange(window.FindAll(TreeScope.Descendants, cond).Cast<AutomationElement>().Take(8));
        }
        catch
        {
            // 遍历失败就当没有可读控件。
        }

        foreach (var candidate in candidates)
        {
            try
            {
                if (!candidate.TryGetCurrentPattern(TextPattern.Pattern, out var pattern)
                    || pattern is not TextPattern text) continue;

                var value = text.DocumentRange.GetText(-1);
                if (!string.IsNullOrEmpty(value)) return value;
            }
            catch
            {
                // 单个控件读不到不影响继续试下一个。
            }
        }

        return null;
    }

    /// <summary>
    /// 走菜单：path 是菜单名数组（或 "文件&gt;另存为"）。逐级展开，最后一级激活。
    /// 弹出菜单如果落在同一进程的独立窗口（#32768）里也能找到。
    /// </summary>
    private OpOutcome Menu(Args args)
    {
        var path = MenuPath.Parse(args);
        var window = ResolveWindow(args);
        var pid = window.Current.ProcessId;
        var trail = new List<string>();
        var scope = window;
        AutomationElement? previous = null;

        for (var i = 0; i < path.Length; i++)
        {
            var last = i == path.Length - 1;
            var index = last ? args.Int("index", 0) : 0;
            var node = FindMenuItem(scope, window, pid, path[i], index, args.Str("type"));

            if (node is null && i == 0)
            {
                // 经典 Win32 菜单栏在没按 Alt 之前可能不在树里
                EnsureForeground(window, pid, window.Current.Name, "menu", args.Bool("foreground", true));
                PressAlt();
                Thread.Sleep(200);
                node = FindMenuItem(window, window, pid, path[i], index, args.Str("type"));
            }

            if (node is null && i > 0)
            {
                // 子菜单不是每次 Expand 都真出 popup（WinUI 的 MenuBarItem 尤其明显）：
                // 再 Invoke 一次父项，然后等它出现，最多 1.2 秒。
                if (previous is not null)
                {
                    try
                    {
                        if (previous.TryGetCurrentPattern(InvokePattern.Pattern, out var rawAgain) &&
                            rawAgain is InvokePattern again) again.Invoke();
                    }
                    catch (ElementNotAvailableException)
                    {
                    }
                }

                for (var k = 0; k < 10 && node is null; k++)
                {
                    Thread.Sleep(120);
                    node = FindMenuItem(scope, window, pid, path[i], index, args.Str("type"));
                }
            }

            if (node is null)
                throw new OpException(
                    $"uia.menu：在 \"{window.Current.Name}\" 里找不到菜单项 \"{path[i]}\""
                    + (trail.Count > 0 ? $"（已经走过：{string.Join(" > ", trail)}）" : "")
                    + "。菜单名要按界面上的文字写；不支持菜单的界面请改用 uia.click。");

            var nodeName = node.Current.Name ?? "";
            trail.Add(nodeName);

            if (last)
            {
                ActivateMenuItem(node);
            }
            else
            {
                ExpandMenuItem(node);
                previous = node;
                scope = node;
                WaitPopup(node, pid, 2000);
            }
        }

        return OpOutcome.Of(new { path = trail }, $"菜单 {string.Join(" > ", trail)}");
    }

    private static AutomationElement? FindMenuItem(AutomationElement scope, AutomationElement window, int pid,
        string name, int index, string? type)
    {
        var pattern = Wildcard(name);
        var controlType = string.IsNullOrEmpty(type) ? ControlType.MenuItem : ControlTypeOf(type);
        var condition = new PropertyCondition(AutomationElement.ControlTypeProperty, controlType);
        var candidates = new List<AutomationElement>();

        void AddMatches(AutomationElement root)
        {
            foreach (AutomationElement element in root.FindAll(TreeScope.Descendants, condition))
            {
                try
                {
                    if (pattern.IsMatch(element.Current.Name ?? "")) candidates.Add(element);
                }
                catch (ElementNotAvailableException)
                {
                    // 界面在变
                }
            }
        }

        AddMatches(scope);
        if (candidates.Count == 0 && !Equals(scope, window)) AddMatches(window);

        if (candidates.Count == 0)
        {
            // 弹出菜单经常是同一进程的独立顶层窗口（class #32768），不在主窗口的子树里
            foreach (AutomationElement top in AutomationElement.RootElement.FindAll(
                         TreeScope.Children, Condition.TrueCondition))
            {
                try
                {
                    if (top.Current.ProcessId != pid) continue;
                    if (top.Current.NativeWindowHandle == window.Current.NativeWindowHandle) continue;
                    AddMatches(top);
                }
                catch (ElementNotAvailableException)
                {
                }
            }
        }

        if (candidates.Count == 0) return null;
        if (index < 0 || index >= candidates.Count)
            throw new OpException($"uia.menu：菜单项 \"{name}\" 匹配到 {candidates.Count} 个，index={index} 越界");
        return candidates[index];
    }

    private static void ExpandMenuItem(AutomationElement node)
    {
        if (node.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out var raw) &&
            raw is ExpandCollapsePattern expand)
        {
            if (expand.Current.ExpandCollapseState != ExpandCollapseState.Expanded) expand.Expand();
            return;
        }

        // 有些框架点一下菜单项才展开子菜单
        if (node.TryGetCurrentPattern(InvokePattern.Pattern, out var rawInvoke) &&
            rawInvoke is InvokePattern invoke)
        {
            invoke.Invoke();
            return;
        }

        throw new OpException($"uia.menu：菜单项 \"{node.Current.Name}\" 既不支持 ExpandCollapse 也不支持 Invoke，打不开子菜单");
    }

    private static void ActivateMenuItem(AutomationElement node)
    {
        if (node.TryGetCurrentPattern(InvokePattern.Pattern, out var rawInvoke) &&
            rawInvoke is InvokePattern invoke)
        {
            invoke.Invoke();
            return;
        }

        if (node.TryGetCurrentPattern(SelectionItemPattern.Pattern, out var rawSelect) &&
            rawSelect is SelectionItemPattern select)
        {
            select.Select();
            return;
        }

        if (node.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out var rawExpand) &&
            rawExpand is ExpandCollapsePattern expand)
        {
            if (expand.Current.ExpandCollapseState == ExpandCollapseState.Collapsed) expand.Expand();
            else expand.Collapse();
            return;
        }

        var supported = string.Join(", ", node.GetSupportedPatterns().Select(p => p.ProgrammaticName));
        throw new OpException($"uia.menu：菜单项 \"{node.Current.Name}\" 没有可用的动作模式（支持：{supported}）");
    }

    /// <summary>等子菜单弹出来：要么菜单项下面出现 MenuItem，要么进程多了一个 #32768 弹出窗口。</summary>
    private static void WaitPopup(AutomationElement item, int pid, int timeoutMs)
    {
        var sw = Stopwatch.StartNew();
        var condition = new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.MenuItem);

        while (sw.ElapsedMilliseconds < timeoutMs)
        {
            try
            {
                if (item.FindFirst(TreeScope.Descendants, condition) is not null) return;
            }
            catch (ElementNotAvailableException)
            {
                return;
            }

            try
            {
                foreach (AutomationElement top in AutomationElement.RootElement.FindAll(
                             TreeScope.Children, Condition.TrueCondition))
                {
                    if (top.Current.ProcessId == pid &&
                        (top.Current.ClassName ?? "").Contains("32768", StringComparison.OrdinalIgnoreCase))
                    {
                        return;
                    }
                }
            }
            catch (ElementNotAvailableException)
            {
            }

            Thread.Sleep(80);
        }
    }

    private static void PressAlt()
    {
        SendInputs(new List<INPUT> { KeyVk(0x12, 0), KeyVk(0x12, KeyEventKeyUp) }, "menu");
    }

    /// <summary>等控件出现/消失/可用/禁用，或等文本、值匹配。</summary>
    private OpOutcome Wait(Args args, CancellationToken ct)
    {
        var kind = WaitSpec.ParseKind(args.Str("for"));
        var timeout = Math.Clamp(args.Int("timeout", 5000), 0, 120_000);
        var interval = Math.Clamp(args.Int("interval", 150), 20, 2000);
        var expected = args.Str("text") ?? args.Str("value");
        var exact = args.Bool("exact");
        var normalize = args.Str("normalize");
        var min = Math.Max(1, args.Int("min", 1));

        if (kind is WaitSpec.Kind.Text or WaitSpec.Kind.Value && expected is null)
            throw new OpException("uia.wait：for=text/value 时要给 text（或 value）作为期望值");

        // 类型名拼错时立刻报错，不要傻等到超时
        var typeArg = args.Str("type");
        if (!string.IsNullOrEmpty(typeArg)) ControlTypeOf(typeArg);

        var sw = Stopwatch.StartNew();
        var matches = new List<ElementInfo>();
        string? lastValue = null;
        string lastError = "";

        while (true)
        {
            ct.ThrowIfCancellationRequested();

            try
            {
                var window = ResolveWindow(args);
                matches = Select(window, args);
                lastError = "";
            }
            catch (OpException ex)
            {
                matches = new List<ElementInfo>();
                lastError = ex.Message;
            }
            catch (ElementNotAvailableException)
            {
                matches = new List<ElementInfo>();
            }

            var value = matches.Count > 0 ? SafeReadValue(matches[0].Element) : null;
            if (kind is WaitSpec.Kind.Text or WaitSpec.Kind.Value) lastValue = value;

            var satisfied = kind switch
            {
                WaitSpec.Kind.Exists => matches.Count >= min,
                WaitSpec.Kind.Gone => matches.Count == 0,
                WaitSpec.Kind.Enabled => matches.Count >= min && matches[0].Enabled,
                WaitSpec.Kind.Disabled => matches.Count >= min && !matches[0].Enabled,
                WaitSpec.Kind.Text or WaitSpec.Kind.Value => matches.Count >= min &&
                                                             WaitSpec.Matches(WaitSpec.Normalize(value, normalize),
                                                                              WaitSpec.Normalize(expected, normalize), exact),
                _ => false,
            };

            if (satisfied)
            {
                var first = matches.Count > 0 ? matches[0] : null;
                var label = kind.ToString().ToLowerInvariant();
                object? element = first is null
                    ? null
                    : new { type = first.Type, name = first.Name, id = first.Id, r = first.Ref };
                return OpOutcome.Of(new
                {
                    waited = sw.ElapsedMilliseconds,
                    @for = label,
                    count = matches.Count,
                    value = lastValue,
                    element,
                }, $"等了 {sw.ElapsedMilliseconds} ms，条件满足（for={label}，匹配 {matches.Count} 个）");
            }

            if (sw.ElapsedMilliseconds >= timeout)
            {
                var detail = matches.Count > 0
                    ? $"，当前匹配 {matches.Count} 个，值=\"{Clip(lastValue, 80)}\""
                    : lastError.Length > 0 ? $"，原因：{lastError}" : "，当前没有任何匹配";
                throw new OpException($"uia.wait：等了 {sw.ElapsedMilliseconds} ms 条件仍不满足（for={kind.ToString().ToLowerInvariant()}{detail}）");
            }

            Thread.Sleep((int)Math.Min(interval, Math.Max(1, timeout - sw.ElapsedMilliseconds)));
        }
    }

    private static string? SafeReadValue(AutomationElement element)
    {
        try
        {
            if (element.TryGetCurrentPattern(ValuePattern.Pattern, out var rawValue) &&
                rawValue is ValuePattern value)
            {
                return value.Current.Value;
            }

            if (element.TryGetCurrentPattern(TextPattern.Pattern, out var rawText) &&
                rawText is TextPattern text)
            {
                return text.DocumentRange.GetText(-1);
            }

            return element.Current.Name ?? "";
        }
        catch (Exception ex) when (ex is ElementNotAvailableException or InvalidOperationException or COMException)
        {
            return null;
        }
    }

    private static string Clip(string? text, int max)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return text.Length <= max ? text : text[..max] + "…";
    }

    // ---------------- 启动与归属（谁拉起来的谁负责关） ----------------

    /// <summary>
    /// 启动一个程序。<b>已经开着就复用</b>（reused=true，收尾不关它）；没开才启动，
    /// 并记进"本次拉起"名单，收尾时只关这份名单里的窗口，用户自己开的一个都不碰。
    /// </summary>
    private OpOutcome Launch(Args args, CancellationToken ct)
    {
        var exe = args.Str("exe") ?? args.Str("path");
        if (string.IsNullOrWhiteSpace(exe))
            throw new OpException("uia.launch：要给 exe，例：notepad.exe 或 C:\\Tools\\app.exe");

        var exePath = Environment.ExpandEnvironmentVariables(exe.Trim());
        var process = args.Str("process") ?? Path.GetFileNameWithoutExtension(exePath);
        if (process.EndsWith(".exe", StringComparison.OrdinalIgnoreCase)) process = process[..^4];
        if (string.IsNullOrWhiteSpace(process))
            throw new OpException($"uia.launch：从「{exePath}」看不出进程名，请显式给 process");
        var title = args.Str("title");
        var waitMs = Math.Clamp(args.Int("wait", 10_000), 0, 120_000);

        // 已经开着就是用户的实例：复用，收尾不能关
        var existing = TryFindWindow(process, title);
        if (existing is { } found)
        {
            return OpOutcome.Of(
                new { reused = true, pid = found.Pid, hwnd = found.Hwnd, title = found.Title, process, exe = exePath },
                diff: $"复用已打开的 {found.Title}（pid {found.Pid}）");
        }

        var startedAt = DateTime.UtcNow;
        Process? started;
        try
        {
            var psi = new ProcessStartInfo(exePath) { UseShellExecute = true };
            var extra = args.Str("args");
            if (!string.IsNullOrWhiteSpace(extra)) psi.Arguments = extra;
            started = Process.Start(psi);
        }
        catch (Exception ex) when (ex is not OpException)
        {
            throw new OpException($"uia.launch：启动 {exePath} 失败——{ex.Message}");
        }

        var sw = Stopwatch.StartNew();
        while (sw.ElapsedMilliseconds < waitMs)
        {
            ct.ThrowIfCancellationRequested();
            var win = TryFindWindow(process, title);
            if (win is { } w)
            {
                if (ClaimedByUs(w.Pid, started, startedAt))
                {
                    _launched.Add(w.Pid);
                    return OpOutcome.Of(
                        new { reused = false, pid = w.Pid, hwnd = w.Hwnd, title = w.Title, process, exe = exePath, ms = sw.ElapsedMilliseconds },
                        diff: $"启动 {Path.GetFileName(exePath)}（pid {w.Pid}，{sw.ElapsedMilliseconds} ms）");
                }

                // 窗口在我们启动前后冒出来，分不清是谁开的：按复用处理，宁可不关
                return OpOutcome.Of(
                    new
                    {
                        reused = true, pid = w.Pid, hwnd = w.Hwnd, title = w.Title, process, exe = exePath,
                        note = "窗口在你启动前后出现，按复用处理（收尾不会关它）",
                    },
                    diff: $"出现同名窗口 {w.Title}（pid {w.Pid}），按复用处理");
            }

            Thread.Sleep(120);
        }

        throw new OpException(
            $"uia.launch：{Path.GetFileName(exePath)} 已启动，但 {waitMs} ms 内没等到窗口" +
            "（可能弹了别的对话框，或者进程名对不上，可以显式给 process= 和 title=）");
    }

    /// <summary>这个进程是不是我们刚拉起来的：UWP 记事本会先起一个立刻退出的宿主进程，别只看 started.Id。</summary>
    private static bool ClaimedByUs(int pid, Process? started, DateTime startedAt)
    {
        if (started is not null)
        {
            try
            {
                if (!started.HasExited && started.Id == pid) return true;
            }
            catch (InvalidOperationException)
            {
            }
        }

        try
        {
            var p = Process.GetProcessById(pid);
            return p.StartTime.ToUniversalTime() >= startedAt.AddSeconds(-3);
        }
        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException or System.ComponentModel.Win32Exception)
        {
            return false;
        }
    }

    private sealed record WindowRef(int Pid, int Hwnd, string Title);

    /// <summary>按进程名（和可选标题）找主窗口；找不到返回 null。</summary>
    private static WindowRef? TryFindWindow(string process, string? title)
    {
        HashSet<int> pids;
        try
        {
            pids = Process.GetProcessesByName(process).Select(p => p.Id).ToHashSet();
        }
        catch (Exception)
        {
            return null;
        }

        if (pids.Count == 0) return null;

        Regex? pattern = string.IsNullOrWhiteSpace(title) ? null : Wildcard(title);
        WindowRef? best = null;
        var bestArea = double.MinValue;
        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var c = window.Current;
                if (!pids.Contains(c.ProcessId)) continue;
                var name = c.Name ?? "";
                if (name.Length == 0) continue;
                if (pattern is not null && !pattern.IsMatch(name)) continue;
                var rect = c.BoundingRectangle;
                var area = rect.IsEmpty ? 0 : (double)rect.Width * rect.Height;
                if (area < MinWindowArea) continue;
                if (area <= bestArea) continue;
                bestArea = area;
                best = new WindowRef(c.ProcessId, c.NativeWindowHandle, name);
            }
            catch (ElementNotAvailableException)
            {
            }
        }

        return best;
    }

    /// <summary>只关本次 uia.launch 拉起来的那些：先请它正常退，弹"是否保存"选不保存，超时才强杀。</summary>
    private void CloseLaunched()
    {
        foreach (var pid in _launched.Distinct().ToList())
        {
            try
            {
                CloseOwned(pid);
            }
            catch (Exception ex)
            {
                TraceLine($"uia：关闭自己拉起的 pid {pid} 失败——{ex.Message}");
            }
        }

        _launched.Clear();
    }

    private void CloseOwned(int pid)
    {
        Process p;
        try
        {
            p = Process.GetProcessById(pid);
        }
        catch (ArgumentException)
        {
            return; // 已经自己退了
        }

        if (p.HasExited) return;

        var sw = Stopwatch.StartNew();
        PostCloseToWindows(pid);
        while (sw.ElapsedMilliseconds < 3000)
        {
            p.Refresh();
            if (p.HasExited)
            {
                TraceLine($"uia：自己拉起的 pid {pid} 已正常退出");
                return;
            }

            // 关的时候弹"是否保存"：这是我们写进去的中间内容，选不保存
            if (TryDismissSaveDialog(pid))
            {
                Thread.Sleep(150);
                p.Refresh();
                if (p.HasExited)
                {
                    TraceLine($"uia：自己拉起的 pid {pid} 已退出（丢弃了未保存内容）");
                    return;
                }
            }

            Thread.Sleep(150);
        }

        TraceLine($"uia：自己拉起的 pid {pid} 3 秒内没退出，强制结束");
        try
        {
            p.Kill(entireProcessTree: true);
        }
        catch (Exception ex)
        {
            TraceLine($"uia：强杀 pid {pid} 失败——{ex.Message}");
        }
    }

    private static void PostCloseToWindows(int pid)
    {
        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var c = window.Current;
                if (c.ProcessId != pid) continue;
                if (c.NativeWindowHandle == 0) continue;
                PostMessage((IntPtr)c.NativeWindowHandle, WmClose, IntPtr.Zero, IntPtr.Zero);
            }
            catch (ElementNotAvailableException)
            {
            }
        }
    }

    /// <summary>点掉"是否保存"提示里的"不保存"；点到了返回 true。</summary>
    private static bool TryDismissSaveDialog(int pid)
    {
        string[] choices = ["不保存", "Don't Save", "否", "No"];
        var clicked = false;
        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var c = window.Current;
                if (c.ProcessId != pid) continue;
                var buttons = window.FindAll(TreeScope.Descendants,
                    new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button));
                foreach (AutomationElement button in buttons)
                {
                    try
                    {
                        var bc = button.Current;
                        if (!bc.IsEnabled) continue;
                        var name = (bc.Name ?? "").Trim();
                        if (!choices.Any(x => name.Equals(x, StringComparison.OrdinalIgnoreCase))) continue;
                        if (button.TryGetCurrentPattern(InvokePattern.Pattern, out var pattern) && pattern is InvokePattern invoke)
                        {
                            invoke.Invoke();
                            clicked = true;
                            TraceLine($"uia：关闭时出现保存提示，已选「{name}」");
                        }
                    }
                    catch (ElementNotAvailableException)
                    {
                    }
                }
            }
            catch (ElementNotAvailableException)
            {
            }
        }

        return clicked;
    }

    private static void TraceLine(string message)
    {
        if (Environment.GetEnvironmentVariable("HTA_TRACE") is { Length: > 0 })
            Console.Error.WriteLine(message);
    }

    // ---------------- 其它接口 ----------------

    /// <summary>
    /// 每个请求结束时收尾：把这次 uia.launch 自己拉起来的程序关掉；用户本来就开着的窗口不动。
    /// </summary>
    /// <remarks>
    /// 守护进程里适配器是常驻的，<see cref="DisposeAsync"/> 只在进程退出时跑一次，
    /// 光靠它的话，基准跑完会在桌面上留一堆记事本。keepOpen（--keep-open）时只清归属：
    /// 这些进程以后就当成"用户本来就开着"的来复用。
    /// </remarks>
    public void EndOfRun(bool keepOpen)
    {
        if (keepOpen)
        {
            if (_launched.Count > 0)
                TraceLine($"uia：{_launched.Count} 个自己拉起的进程保持运行（--keep-open），下次按已有窗口复用");
            _launched.Clear();
            return;
        }

        CloseLaunched();
    }

    public ValueTask DisposeAsync()
    {
        CloseLaunched();
        return ValueTask.CompletedTask;
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        throw new OpException("uia 适配器暂不支持 probe；需要校验时直接再跑一次 uia.read");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
    {
        var names = new List<string>();
        foreach (AutomationElement window in AutomationElement.RootElement.FindAll(
                     TreeScope.Children, Condition.TrueCondition))
        {
            try
            {
                var current = window.Current;
                if (string.IsNullOrWhiteSpace(current.Name)) continue;
                names.Add($"{current.ProcessId}: {current.Name}");
            }
            catch (ElementNotAvailableException)
            {
            }
        }

        return Task.FromResult<IReadOnlyList<string>>(names);
    }

    // ---------------- 工具 ----------------

    private static Regex Wildcard(string pattern)
    {
        var escaped = Regex.Escape(pattern).Replace("\\*", ".*").Replace("\\?", ".");
        return new Regex($"^{escaped}$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    }

    private static ControlType ControlTypeOf(string type)
    {
        foreach (var field in typeof(ControlType).GetFields(
                     System.Reflection.BindingFlags.Public | System.Reflection.BindingFlags.Static))
        {
            if (field.GetValue(null) is ControlType ct &&
                string.Equals(ct.ProgrammaticName, "ControlType." + type, StringComparison.OrdinalIgnoreCase))
            {
                return ct;
            }
        }

        throw new OpException($"未知的控件类型：{type}（例：Button、MenuItem、Edit、ListItem、TreeItem、TabItem）");
    }

    private static string ControlTypeName(ControlType type) =>
        type.ProgrammaticName.StartsWith("ControlType.", StringComparison.Ordinal)
            ? type.ProgrammaticName["ControlType.".Length..]
            : type.ProgrammaticName;
}