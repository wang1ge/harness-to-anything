using System.Text;
using System.Text.Json;
using Hta.Core;

namespace Hta.Uia;

/// <summary>
/// 纯函数规格层：按键序列、菜单路径、稳定 ref、等待条件的解析与判定。
/// 不碰 UI Automation，方便在沙箱里直接单测。
/// </summary>
public static class KeySeq
{
    /// <summary>一组组合键：先按 Modifiers 顺序按下，再按 Key，最后逆序松开。</summary>
    public sealed record Combo(IReadOnlyList<ushort> Modifiers, ushort Key);

    private static readonly Dictionary<string, ushort> Named = new(StringComparer.OrdinalIgnoreCase)
    {
        ["enter"] = 0x0D, ["return"] = 0x0D, ["tab"] = 0x09, ["esc"] = 0x1B, ["escape"] = 0x1B,
        ["space"] = 0x20, ["backspace"] = 0x08, ["back"] = 0x08,
        ["del"] = 0x2E, ["delete"] = 0x2E, ["ins"] = 0x2D, ["insert"] = 0x2D,
        ["home"] = 0x24, ["end"] = 0x23, ["pageup"] = 0x21, ["pgup"] = 0x21,
        ["pagedown"] = 0x22, ["pgdn"] = 0x22,
        ["left"] = 0x25, ["up"] = 0x26, ["right"] = 0x27, ["down"] = 0x28,
        ["capslock"] = 0x14, ["numlock"] = 0x90, ["scrolllock"] = 0x91,
        ["printscreen"] = 0x2C, ["prtsc"] = 0x2C, ["pause"] = 0x13,
        ["menu"] = 0x5D, ["apps"] = 0x5D,
        ["plus"] = 0xBB, ["minus"] = 0xBD, ["comma"] = 0xBC, ["period"] = 0xBE,
        ["slash"] = 0xBF, ["semicolon"] = 0xBA, ["quote"] = 0xDE,
        ["lbracket"] = 0xDB, ["rbracket"] = 0xDD, ["backslash"] = 0xDC,
        ["tilde"] = 0xC0, ["grave"] = 0xC0, ["equals"] = 0xBB,
    };

    /// <summary>ctrl=0x11 alt=0x12 shift=0x10 win=0x5B</summary>
    private static readonly Dictionary<string, ushort> Modifiers = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ctrl"] = 0x11, ["control"] = 0x11, ["alt"] = 0x12,
        ["shift"] = 0x10, ["win"] = 0x5B, ["windows"] = 0x5B, ["meta"] = 0x5B,
    };

    /// <summary>
    /// 解析 "ctrl+shift+s" 或 "ctrl+a, del"（逗号分隔多组，+ 组合）。
    /// 单字符 a-z/0-9 走 VK 码；符号请用 plus/minus 等别名。
    /// </summary>
    public static IReadOnlyList<Combo> Parse(string text)
    {
        if (string.IsNullOrWhiteSpace(text))
            throw new OpException("uia.keys：keys 不能为空（例：ctrl+s、alt+f4、ctrl+a, del）");

        var combos = new List<Combo>();
        var groups = text.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var group in groups)
        {
            var parts = group.Split('+', StringSplitOptions.RemoveEmptyEntries)
                .Select(p => p.Trim())
                .Where(p => p.Length > 0)
                .ToList();
            if (parts.Count == 0) continue;

            var mods = new List<ushort>();
            var key = 0;
            var hasKey = false;
            foreach (var part in parts)
            {
                if (Modifiers.TryGetValue(part, out var mod))
                {
                    if (hasKey)
                        throw new OpException($"uia.keys：组合键 {group} 里修饰键出现在主键之后（修饰键要写在前面）");
                    if (!mods.Contains(mod)) mods.Add(mod);
                    continue;
                }

                if (hasKey) throw new OpException($"uia.keys：组合键 {group} 只能有一个主键");
                key = Vk(part);
                hasKey = true;
            }

            if (!hasKey) throw new OpException($"uia.keys：组合键 {group} 只有修饰键、没有主键");
            combos.Add(new Combo(mods, (ushort)key));
        }

        if (combos.Count == 0)
            throw new OpException($"uia.keys：看不懂按键 \"{text}\"（例：ctrl+s、alt+f4、ctrl+a, del）");
        return combos;
    }

    private static ushort Vk(string token)
    {
        token = token.ToLowerInvariant();
        if (token.Length == 1)
        {
            var ch = token[0];
            if (ch is >= 'a' and <= 'z') return (ushort)(0x41 + (ch - 'a'));
            if (ch is >= 'A' and <= 'Z') return (ushort)(0x41 + (ch - 'A'));
            if (ch is >= '0' and <= '9') return (ushort)(0x30 + (ch - '0'));
        }

        if (token.StartsWith('f') && token.Length is >= 2 and <= 3 &&
            int.TryParse(token[1..], out var n) && n is >= 1 and <= 24)
        {
            return (ushort)(0x70 + n - 1);
        }

        if (Named.TryGetValue(token, out var vk)) return vk;
        throw new OpException($"uia.keys：不认识按键 \"{token}\"（可用：字母数字、f1-f24、enter/tab/esc/space/backspace/del/ins/home/end/pageup/pagedown/left/up/right/down、"
                              + "plus/minus/comma/period/slash/semicolon/quote/lbracket/rbracket/backslash/tilde/equals，修饰键 ctrl/alt/shift/win）");
    }
}

/// <summary>菜单路径解析：<c>path</c> 可以是数组，也可以是 "文件&gt;另存为" 这种字符串。</summary>
public static class MenuPath
{
    public static string[] Parse(Args args)
    {
        var raw = args.Has("path") ? args.Raw("path") : args.Raw("menu");
        IEnumerable<string> segments = raw.ValueKind switch
        {
            JsonValueKind.Array => raw.EnumerateArray()
                .Where(e => e.ValueKind == JsonValueKind.String)
                .Select(e => e.GetString() ?? ""),
            JsonValueKind.String => (raw.GetString() ?? "").Split('>'),
            _ => Array.Empty<string>(),
        };

        var parts = segments.Select(s => s.Trim()).Where(s => s.Length > 0).ToArray();
        if (parts.Length == 0)
            throw new OpException("uia.menu：需要 path（菜单路径），可以是 [\"文件\",\"另存为\"] 或 \"文件>另存为\"");
        return parts;
    }
}

/// <summary>
/// 稳定 ref：把“祖先链 + 本节点特征 + 同名兄弟序号”哈希成 12 位十六进制。
/// 界面重新渲染后，只要结构、名字、AutomationId 没变，同一个控件算出来的 ref 就不变。
/// </summary>
public static class Refs
{
    public static string NodeKey(string type, string id, string name, string cls) =>
        $"{type}\u0001{id}\u0001{name}\u0001{cls}";

    public static string Combine(IReadOnlyList<string> parentChain, string selfKey, int ordinal)
    {
        var sb = new StringBuilder();
        foreach (var key in parentChain) sb.Append(key).Append('\u0002');
        sb.Append(selfKey).Append('#').Append(ordinal);

        // FNV-1a 64，取低 48 位 → 12 位十六进制。300 个节点内碰撞概率可忽略。
        var hash = 14695981039346656037UL;
        foreach (var ch in sb.ToString())
        {
            hash ^= ch;
            hash *= 1099511628211UL;
        }

        return (hash & 0xFFFFFFFFFFFFUL).ToString("x12");
    }
}

/// <summary>等待条件：等出现 / 等消失 / 等可用 / 等禁用 / 等文本或值匹配。</summary>
public static class WaitSpec
{
    public enum Kind
    {
        Exists,
        Gone,
        Enabled,
        Disabled,
        Text,
        Value,
    }

    public static Kind ParseKind(string? text) => text?.Trim().ToLowerInvariant() switch
    {
        null or "" or "exists" or "appear" => Kind.Exists,
        "gone" or "disappear" or "missing" => Kind.Gone,
        "enabled" => Kind.Enabled,
        "disabled" => Kind.Disabled,
        "text" => Kind.Text,
        "value" => Kind.Value,
        _ => throw new OpException($"uia.wait：不认识的 for={text}（可用 exists/gone/enabled/disabled/text/value）"),
    };

    /// <summary>exact=true 时全等，否则包含（忽略大小写）。</summary>
    public static bool Matches(string? actual, string expected, bool exact)
    {
        actual ??= "";
        return exact
            ? string.Equals(actual, expected, StringComparison.Ordinal)
            : actual.Contains(expected, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 匹配前的归一化。<c>count_suffix</c> 去掉末尾的「(3)」「（12）」计数后缀——
    /// 微信/QQ/浏览器标签的标题都带未读数，写死「母婴群(5)」第二天就会失败。
    /// </summary>
    public static string Normalize(string? text, string? mode)
    {
        var value = text ?? "";
        switch ((mode ?? "").Trim().ToLowerInvariant())
        {
            case "" or "none":
                return value;

            case "count_suffix":
                value = value.TrimEnd();
                while (value.Length > 2 && (value[^1] == ')' || value[^1] == '）'))
                {
                    var open = value.LastIndexOfAny(new[] { '(', '（' });
                    if (open <= 0) break;
                    var inner = value[(open + 1)..^1].Trim();
                    if (inner.Length == 0 || !inner.All(char.IsDigit)) break;
                    value = value[..open].TrimEnd();
                }
                return value;

            default:
                throw new OpException($"uia.wait：不认识的 normalize={mode}（可用 none / count_suffix）");
        }
    }
}
/// <summary>
/// 危险键守卫：`esc`（微信等自绘窗会整窗收进托盘）、`alt+f4`（直接关窗）、`win`（系统级按键）
/// 默认拒绝发送，调用方必须显式 `unsafe=true`。
/// </summary>
public static class KeyGuard
{
    private const ushort VkEsc = 0x1B;
    private const ushort VkF4 = 0x73;
    private const ushort VkAlt = 0x12;
    private const ushort VkLWin = 0x5B;
    private const ushort VkRWin = 0x5C;

    /// <summary>返回这组键的危险说明；安全则返回 null。</summary>
    public static string? Reason(KeySeq.Combo combo)
    {
        if (combo.Key is VkLWin or VkRWin) return "win（系统键，会唤出开始菜单/系统快捷键）";
        if (combo.Key == VkEsc && combo.Modifiers.Count == 0) return "esc（很多自绘窗口会把整窗收进托盘）";
        if (combo.Key == VkF4 && combo.Modifiers.Contains(VkAlt)) return "alt+f4（直接关闭窗口）";
        if (combo.Modifiers.Contains(VkLWin)) return "win 组合键（系统级，可能被系统截获）";
        return null;
    }

    /// <summary>
    /// 这些进程是整窗自绘、没有可聚焦的输入控件：直接按键会落进它「当前碰巧有焦点」的输入框
    /// （微信主窗就是消息输入框，盲打会把内容直接发出去）。调用方必须先显式给 focus_keys。
    /// </summary>
    public static bool NeedsFocusKeys(string? processName) =>
        processName is not null &&
        (processName.Equals("Weixin", StringComparison.OrdinalIgnoreCase) ||
         processName.Equals("WeChat", StringComparison.OrdinalIgnoreCase));

    /// <summary>挑出所有危险组合的说明，用于错误文案。</summary>
    public static IReadOnlyList<string> Dangerous(IEnumerable<KeySeq.Combo> combos)
    {
        var found = new List<string>();
        foreach (var combo in combos)
        {
            var reason = Reason(combo);
            if (reason is not null) found.Add(reason);
        }
        return found;
    }
}