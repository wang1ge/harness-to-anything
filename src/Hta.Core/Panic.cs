using System.Text;

namespace Hta.Core;

/// <summary>
/// panic 标记：人不在键盘前时，AI 一旦跑飞，置上这个文件后续 op 全部拒绝。
/// 不是全局热键——沙箱里注册不上，而且要占 Win32 钩子；命令行最稳，脚本/AI 也能自己用。
/// 文件放 HTA_HOME\panic，内容是几行纯文本（ts / pid / reason），被人删掉就等于解除。
/// </summary>
public static class Panic
{
    public static string FilePath => Path.Combine(HtaPaths.Root, "panic");

    public static bool IsSet() => File.Exists(FilePath);

    /// <summary>标记里记的原因（第一行非空的 reason= 之后那段）；没有就 null。</summary>
    public static string? Describe()
    {
        try
        {
            if (!File.Exists(FilePath)) return null;
            foreach (var raw in File.ReadAllLines(FilePath, Encoding.UTF8))
            {
                var line = raw.Trim();
                if (line.StartsWith("reason=", StringComparison.Ordinal))
                {
                    var reason = line["reason=".Length..].Trim();
                    return reason.Length == 0 ? null : reason;
                }
            }

            return null;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>置标记。已存在就覆盖（换一条更新鲜的原因）。</summary>
    public static void Raise(string? reason)
    {
        HtaPaths.Ensure();
        var text = new StringBuilder();
        text.Append("ts=").Append(DateTimeOffset.Now.ToString("O")).Append('\n');
        text.Append("pid=").Append(Environment.ProcessId).Append('\n');
        text.Append("reason=").Append((reason ?? "").Trim()).Append('\n');
        text.Append("# 删除这个文件（或 hta panic --clear）就能解除；dry-run 不受影响。\n");
        File.WriteAllText(FilePath, text.ToString(), new UTF8Encoding(false));
    }

    /// <summary>解标记：返回本来有没有。</summary>
    public static bool Clear()
    {
        try
        {
            if (!File.Exists(FilePath)) return false;
            File.Delete(FilePath);
            return true;
        }
        catch (IOException)
        {
            return false;
        }
        catch (UnauthorizedAccessException)
        {
            return false;
        }
    }
}
