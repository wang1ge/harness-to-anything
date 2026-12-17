using System.Text.Json;
using Hta.Core;

namespace Hta.Browser;

/// <summary>快照里的一个节点：<c>ref</c> 是给模型用的稳定句柄，<c>backendDOMNodeId</c> 是 CDP 认的。</summary>
public sealed record SnapshotNode(string Ref, string Role, string Name, string? Value, int BackendId);

/// <summary>启动浏览器要传的东西。字段名对齐 op 参数，省得适配器里再翻译一遍。</summary>
public sealed record LaunchOptions
{
    public string Exe { get; init; } = "";
    public int Port { get; init; }
    public string Profile { get; init; } = "";
    public bool Headless { get; init; }
    /// <summary>User-Agent 覆盖。headless 的 UA 带 Headless 字样，有些站点直接 403（drivethelife 就是），
    /// 传一个普通桌面 UA 即可；空表示用浏览器默认。</summary>
    public string UserAgent { get; init; } = "";
    public string Url { get; init; } = "about:blank";
    public int Width { get; init; } = 1280;
    public int Height { get; init; } = 900;
}

/// <summary>
/// 浏览器通道的纯函数：找浏览器、拼启动参数、读 <c>DevToolsActivePort</c>、把 AX 树拍平成带 ref 的清单。
/// 这些都能在单元测试里跑，不需要真的开浏览器——真的开浏览器只有在 Medium 桌面上才做得成。
/// </summary>
public static class BrowserSpec
{
    /// <summary>候选浏览器，按优先级：Edge（系统自带，最稳）→ Chrome。路径用 %ENV% 形式，调用方负责展开。</summary>
    public static IReadOnlyList<string> CandidateExes() => new[]
    {
        @"%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe",
        @"%ProgramFiles%\Microsoft\Edge\Application\msedge.exe",
        @"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
        @"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe",
        @"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe",
    };

    /// <summary>
    /// 选可执行文件：显式传了就用传的（不存在要报清楚），否则按候选顺序找第一个存在的。
    /// <paramref name="exists"/> 传进来是为了测试能造假的文件系统。
    /// </summary>
    public static string ResolveExe(string? requested, Func<string, bool> exists)
    {
        if (!string.IsNullOrWhiteSpace(requested))
        {
            var wanted = Environment.ExpandEnvironmentVariables(requested.Trim());
            if (!exists(wanted))
                throw new OpException($"browser.launch：找不到浏览器可执行文件 {wanted}");
            return wanted;
        }

        foreach (var raw in CandidateExes())
        {
            var path = Expand(raw);
            if (exists(path)) return path;
        }

        throw new OpException(
            "browser.launch：没找到 Edge / Chrome。装了的话用 exe 参数直接指定（例如 " +
            @"""C:\Program Files\Google\Chrome\Application\chrome.exe""）");
    }

    /// <summary>展开 <c>%ProgramFiles(x86)%</c> 这类变量；变量不存在时原样保留，交由 exists 判定失败。</summary>
    public static string Expand(string path)
    {
        var at = path.IndexOf('%');
        if (at < 0) return path;

        var end = path.IndexOf('%', at + 1);
        if (end < 0) return path;

        var name = path.Substring(at + 1, end - at - 1);
        var value = Environment.GetEnvironmentVariable(name);
        return value is null ? path : path[..at] + value + path[(end + 1)..];
    }

    /// <summary>headless 参数：缺省 false（看得见才有"人在这儿操作"的意思），true/1/yes 才算。</summary>
    public static bool Headless(Args args) => args.Bool("headless");

    /// <summary>
    /// 拼命令行。端口 0 表示让浏览器自己挑（之后从 <c>DevToolsActivePort</c> 读回来）。
    /// 每个参数都必须能单独解释：调试端口、独立 profile、不要首启向导、不要默认浏览器检查。
    /// </summary>
    public static IReadOnlyList<string> LaunchArgs(LaunchOptions o)
    {
        var args = new List<string>
        {
            "--remote-debugging-port=" + Math.Max(0, o.Port),
            "--user-data-dir=" + o.Profile,
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-features=Translate,MediaRouter",
            "--disable-background-networking",
            // Chromium 111 起，带 Origin 头的 WebSocket 必须显式放行；老版本忽略这个开关。
            "--remote-allow-origins=*",
            "--window-size=" + Math.Max(320, o.Width) + "," + Math.Max(240, o.Height),
        };
        if (o.Headless) args.Add("--headless=new");
        // 有些站点对 headless 的默认 UA 直接 403；显式覆盖成普通桌面 UA 就能过。
        if (!string.IsNullOrWhiteSpace(o.UserAgent)) args.Add("--user-agent=" + o.UserAgent.Trim());
        args.Add(string.IsNullOrWhiteSpace(o.Url) ? "about:blank" : o.Url);
        return args;
    }

    /// <summary>
    /// 从 profile 目录里的 <c>DevToolsActivePort</c> 读调试端口：第一行端口、第二行 browser 的 ws 路径。
    /// 文件没写完、端口是 0 或越界都算没读到（返回 null，调用方继续等）。
    /// </summary>
    public static int? PortFromFile(string? content)
    {
        if (string.IsNullOrWhiteSpace(content)) return null;
        var first = content.Split('\n')[0].Trim();
        if (!int.TryParse(first, out var port)) return null;
        return port is >= 1 and <= 65535 ? port : null;
    }

    /// <summary>导航地址：没写协议的补 https://，只认 http / https / file / about / data / chrome。</summary>
    public static string NormalizeUrl(string? raw)
    {
        var url = (raw ?? "").Trim();
        if (url.Length == 0) throw new OpException("browser.navigate：url 不能为空");

        var colon = url.IndexOf(':');
        if (colon > 0 && (url[..colon] is "http" or "https" or "file" or "about" or "data" or "chrome" or "edge"))
            return url;

        // 本机文件路径也认：%TEMP%\a.html、artifacts\tmp\a.html、C:\x\a.html。
        // 基准里写的是相对路径，省得把绝对路径钉进 JSON。
        if (LooksLikePath(url))
        {
            var full = Expand(url);
            if (!Path.IsPathRooted(full)) full = Path.GetFullPath(full);
            if (File.Exists(full)) return new Uri(full).AbsoluteUri;   // file:///C:/...
            throw new OpException($"browser.navigate：找不到本机文件 {full}");
        }

        // 只写文件名（a.html）也认：当前目录里真有这个文件就当本地页打开。
        if (url.IndexOf(':') < 0 && File.Exists(url)) return new Uri(Path.GetFullPath(url)).AbsoluteUri;

        if (url.StartsWith("//", StringComparison.Ordinal)) return "https:" + url;
        return "https://" + url;
    }

    /// <summary>这一段像不像本机路径：带反斜杠、或 <c>X:\</c> 开头。</summary>
    private static bool LooksLikePath(string url)
    {
        if (url.Contains('\\')) return true;
        if (url.StartsWith("./", StringComparison.Ordinal) || url.StartsWith("../", StringComparison.Ordinal)) return true;
        return url.Length > 2 && url[1] == ':' && (url[2] == '\\' || url[2] == '/');
    }

    /// <summary>ref 的外部写法：<c>e12</c>。数字从 1 开始，和快照里看到的一致。</summary>
    public static string RefName(int index) => "e" + index;

    /// <summary>
    /// 解析调用方给的 ref：<c>e12</c> / <c>E12</c> / <c>12</c> / <c>#12</c> 都认，其余返回 null。
    /// </summary>
    public static int? ParseRef(string? raw)
    {
        var text = (raw ?? "").Trim();
        if (text.Length == 0) return null;
        // 前缀只认一种：要么 e12/E12，要么 #12；"e#7" 这种混写当垃圾
        if (text[0] == '#') text = text[1..];
        else if (text[0] is 'e' or 'E') text = text[1..];
        if (text.Length == 0) return null;
        if (!int.TryParse(text, out var index)) return null;
        return index >= 1 ? index : null;
    }

    /// <summary>拍快照时要丢掉的角色：纯排版噪音，对"点什么"没有帮助。</summary>
    private static readonly HashSet<string> NoiseRoles = new(StringComparer.OrdinalIgnoreCase)
    {
        "generic", "none", "nonexistent", "inlineTextBox", "staticText", "lineBreak",
        "paragraph", "list", "listItem", "strong", "emphasis", "genericContainer",
    };

    /// <summary>即使没有名字也要保留的角色：模型可能按角色点它。</summary>
    private static readonly HashSet<string> AlwaysKeepRoles = new(StringComparer.OrdinalIgnoreCase)
    {
        "textbox", "searchbox", "combobox", "checkbox", "radio", "switch", "slider", "spinbutton",
        "button", "link", "menuitem", "tab", "option", "treeitem", "listbox", "menu",
    };

    /// <summary>
    /// 把 <c>Accessibility.getFullAXTree</c> 的结果拍平成"看得懂的清单"：
    /// 丢掉无用的角色、丢掉没名字又不值得点的节点，按 AX 顺序编 ref。
    /// <paramref name="max"/> 是上限（默认 200）：页面大了全给模型没意义。
    /// </summary>
    public static IReadOnlyList<SnapshotNode> Flatten(JsonElement axTree, int max = 200)
    {
        if (max <= 0) max = 200;

        var nodes = axTree.ValueKind == JsonValueKind.Object
                    && axTree.TryGetProperty("nodes", out var list)
            ? list
            : axTree;

        var result = new List<SnapshotNode>();
        if (nodes.ValueKind != JsonValueKind.Array) return result;

        var index = 0;
        foreach (var node in nodes.EnumerateArray())
        {
            if (result.Count >= max) break;
            if (node.ValueKind != JsonValueKind.Object) continue;
            if (node.TryGetProperty("ignored", out var ignored) && ignored.ValueKind == JsonValueKind.True) continue;

            var role = ValueOf(node, "role") ?? "";
            if (role.Length == 0) continue;
            if (NoiseRoles.Contains(role)) continue;

            var name = ValueOf(node, "name") ?? "";
            if (name.Length == 0 && !AlwaysKeepRoles.Contains(role)) continue;

            var backend = node.TryGetProperty("backendDOMNodeId", out var id) && id.TryGetInt32(out var value) ? value : 0;
            if (backend <= 0) continue;

            index++;
            result.Add(new SnapshotNode(RefName(index), role, Collapse(name), ValueText(node), backend));
        }

        return result;
    }

    /// <summary>AX 节点的 <c>{"value":{"value":"..."}}</c> 结构里取值。</summary>
    private static string? ValueOf(JsonElement node, string property)
    {
        if (!node.TryGetProperty(property, out var field)) return null;
        if (field.ValueKind == JsonValueKind.String) return field.GetString();
        if (field.ValueKind == JsonValueKind.Object && field.TryGetProperty("value", out var inner))
            return inner.ValueKind == JsonValueKind.String ? inner.GetString() : inner.ToString();
        return null;
    }

    /// <summary>textbox 之类当前填的内容，从 properties 里的 value / valuetext 取。</summary>
    private static string? ValueText(JsonElement node)
    {
        if (!node.TryGetProperty("properties", out var props) || props.ValueKind != JsonValueKind.Array) return null;
        foreach (var prop in props.EnumerateArray())
        {
            var name = ValueOf(prop, "name");
            if (name is not ("value" or "valuetext")) continue;
            var text = ValueOf(prop, "value");
            if (!string.IsNullOrWhiteSpace(text)) return Collapse(text);
        }
        return null;
    }

    /// <summary>把换行和连续空白压成一个空格，截断到 120 字，免得一条节点占满一整行。</summary>
    public static string Collapse(string text)
    {
        var builder = new System.Text.StringBuilder(text.Length);
        var lastSpace = false;
        foreach (var ch in text)
        {
            if (char.IsWhiteSpace(ch))
            {
                if (!lastSpace && builder.Length > 0) builder.Append(' ');
                lastSpace = true;
                continue;
            }
            builder.Append(ch);
            lastSpace = false;
        }

        var value = builder.ToString().Trim();
        return value.Length <= 120 ? value : value[..117] + "...";
    }

    /// <summary>把 <c>/json/list</c> 的结果挑出一个可用的 page target 的 ws 地址。</summary>
    public static string? PickPageTarget(JsonElement targets, string? preferredUrl = null)
    {
        if (targets.ValueKind != JsonValueKind.Array) return null;

        string? firstPage = null;
        foreach (var target in targets.EnumerateArray())
        {
            if (target.ValueKind != JsonValueKind.Object) continue;
            var type = target.TryGetProperty("type", out var t) ? t.GetString() : null;
            if (!string.Equals(type, "page", StringComparison.OrdinalIgnoreCase)) continue;
            var ws = target.TryGetProperty("webSocketDebuggerUrl", out var w) ? w.GetString() : null;
            if (string.IsNullOrWhiteSpace(ws)) continue;
            firstPage ??= ws;

            var url = target.TryGetProperty("url", out var u) ? u.GetString() : null;
            if (!string.IsNullOrWhiteSpace(preferredUrl) && string.Equals(url, preferredUrl, StringComparison.OrdinalIgnoreCase))
                return ws;
        }

        return firstPage;
    }

    // ---- 多标签 / 附着 / eval -------------------------------------------------

    /// <summary>一个页面标签：给模型看的编号从 1 开始（<c>index</c> 由调用方按顺序给）。</summary>
    public sealed record PageTarget(string Id, string Url, string Title, bool Active);

    /// <summary>
    /// 把 <c>/json/list</c> 超集里的 page target 抽成清单：只留 <c>type=="page"</c> 且有 id 的，
    /// <paramref name="activeId"/> 那一条标 <c>Active</c>（当前连着的那页）。
    /// </summary>
    public static IReadOnlyList<PageTarget> DescribePages(JsonElement targets, string? activeId = null)
    {
        var pages = new List<PageTarget>();
        if (targets.ValueKind != JsonValueKind.Array) return pages;

        foreach (var target in targets.EnumerateArray())
        {
            if (target.ValueKind != JsonValueKind.Object) continue;
            var type = target.TryGetProperty("type", out var t) ? t.GetString() : null;
            if (!string.Equals(type, "page", StringComparison.OrdinalIgnoreCase)) continue;

            var id = target.TryGetProperty("id", out var i) ? i.GetString() : null;
            if (string.IsNullOrWhiteSpace(id)) continue;
            var url = target.TryGetProperty("url", out var u) ? u.GetString() : "";
            var title = target.TryGetProperty("title", out var ti) ? ti.GetString() : "";
            pages.Add(new PageTarget(id!, url ?? "", title ?? "",
                string.Equals(id, activeId, StringComparison.OrdinalIgnoreCase)));
        }

        return pages;
    }

    /// <summary>
    /// 选页：空/当前页 → 活动页（没有就第一页）；<c>2</c>/<c>#2</c> → 第 2 页；
    /// 其它按 id（全等或前缀）、url 包含、标题包含匹配。匹配不到或多于一条都抛错并列出候选。
    /// </summary>
    public static int ChoosePage(IReadOnlyList<PageTarget> pages, string? spec)
    {
        if (pages.Count == 0) throw new OpException("browser：现在没有任何页面标签（/json/list 是空的）。先 browser.launch 或 browser.new_page");

        var key = (spec ?? "").Trim();
        if (key.Length == 0)
        {
            for (var i = 0; i < pages.Count; i++) if (pages[i].Active) return i;
            return 0;
        }

        var digits = key[0] == '#' ? key[1..] : key;
        if (digits.Length > 0 && digits.All(char.IsDigit))
        {
            if (!int.TryParse(digits, out var number) || number < 1 || number > pages.Count)
                throw new OpException($"browser：页码 {key} 越界（现在有 {pages.Count} 个页面，从 1 开始）。先 browser.pages 看一眼");
            return number - 1;
        }

        var hits = new List<int>();
        for (var i = 0; i < pages.Count; i++)
        {
            var page = pages[i];
            if (string.Equals(page.Id, key, StringComparison.OrdinalIgnoreCase)
                || page.Id.StartsWith(key, StringComparison.OrdinalIgnoreCase)
                || page.Url.Contains(key, StringComparison.OrdinalIgnoreCase)
                || page.Title.Contains(key, StringComparison.OrdinalIgnoreCase))
                hits.Add(i);
        }

        if (hits.Count == 1) return hits[0];
        var listing = string.Join("；", pages.Select((p, i) => $"{i + 1}) {Short(p.Url)}"));
        if (hits.Count == 0)
            throw new OpException($"browser：没有匹配「{key}」的页面。当前页面：{listing}");
        throw new OpException($"browser：「{key}」匹配到 {hits.Count} 个页面（{string.Join("、", hits.Select(i => i + 1))}），用页码或完整 id 指定。当前页面：{listing}");
    }

    private static string Short(string url)
    {
        var text = string.IsNullOrEmpty(url) ? "(空白页)" : Collapse(url);
        return text.Length <= 60 ? text : text[..57] + "...";
    }

    /// <summary>
    /// CDP 的 http 端点：<c>9222</c> → <c>http://127.0.0.1:9222</c>；
    /// <c>127.0.0.1:9222</c> → 补 <c>http://</c>；已经带协议的原样（去掉结尾斜杠）。
    /// </summary>
    public static string NormalizeEndpoint(string? raw)
    {
        var text = (raw ?? "").Trim();
        if (text.Length == 0) return "http://127.0.0.1:9222";

        if (text.All(char.IsDigit))
        {
            if (!int.TryParse(text, out var port) || port is < 1 or > 65535)
                throw new OpException($"browser.attach：端口 {text} 不合法");
            return "http://127.0.0.1:" + port;
        }

        if (!text.Contains("://", StringComparison.Ordinal)) text = "http://" + text;
        var uri = text.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || text.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
            ? text
            : throw new OpException($"browser.attach：只认 http/https 端点，收到 {text}");
        return uri.TrimEnd('/');
    }

    /// <summary>截断长文本（eval 的返回值可能几十 MB），保留 <paramref name="max"/> 字再补省略号。</summary>
    public static string Truncate(string? text, int max)
    {
        var value = text ?? "";
        if (max <= 0 || value.Length <= max) return value;
        return value[..max] + "…（共 " + value.Length + " 字）";
    }

    /// <summary>
    /// 上传用的文件清单：<c>files</c> 可以是一个字符串（<c>;</c> 分隔）或字符串数组。
    /// 空 → 空数组，由调用方报「没给文件」。
    /// </summary>
    public static IReadOnlyList<string> FileList(JsonElement? raw)
    {
        if (raw is null) return Array.Empty<string>();
        var element = raw.Value;
        var files = new List<string>();

        void Add(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return;
            foreach (var part in value.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                if (part.Length > 0) files.Add(part);
        }

        switch (element.ValueKind)
        {
            case JsonValueKind.String:
                Add(element.GetString());
                break;
            case JsonValueKind.Array:
                foreach (var item in element.EnumerateArray())
                    if (item.ValueKind == JsonValueKind.String) Add(item.GetString());
                break;
        }

        return files;
    }
}