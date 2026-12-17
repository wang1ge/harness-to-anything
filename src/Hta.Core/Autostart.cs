using Microsoft.Win32;

namespace Hta.Core;

/// <summary>
/// 登录自启（H 组尾项）：往当前用户的 Run 键写一项，登录后拉起 <c>hta serve --hidden</c>。
/// </summary>
/// <remarks>
/// 为什么不用计划任务：<c>schtasks /SC ONLOGON</c> 是系统级的登录触发器，非管理员账号会被
/// 直接拒绝（实测「错误: 拒绝访问。」），普通用户根本开不起来。
/// Run 键（<c>HKCU\Software\Microsoft\Windows\CurrentVersion\Run</c>）是用户级的，
/// 不需要管理员；黑窗口由 <c>serve --hidden</c> 自己藏掉。
/// </remarks>
public static class Autostart
{
    /// <summary>Run 键的位置（当前用户）。</summary>
    public const string RunKeyPath = @"Software\Microsoft\Windows\CurrentVersion\Run";

    /// <summary>值名。跟以前计划任务同名，日志里认得出是同一件事。</summary>
    public const string ValueName = "HTA Serve";

    /// <summary>登录后执行的动作：装好的 hta.exe 全路径 + <c>serve --hidden</c>。路径有空格所以整体带引号。</summary>
    public static string RunCommand(string exePath) =>
        $"\"{Path.GetFullPath(exePath)}\" serve --hidden";

    /// <summary>打开自启。返回一句人话；写不进去抛 <see cref="OpException"/>。</summary>
    public static string Enable(string exePath)
    {
        if (!File.Exists(exePath))
            throw new OpException($"找不到 hta 可执行文件：{exePath}——先 hta install，或显式传 --exe <路径>");

        var command = RunCommand(exePath);
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(RunKeyPath, writable: true)
                ?? throw new OpException("打不开当前用户的 Run 键");
            key.SetValue(ValueName, command, RegistryValueKind.String);
        }
        catch (Exception ex) when (ex is not OpException)
        {
            throw new OpException($"写自启项失败：{ex.Message}");
        }

        // 写完立刻读回来核对，免得被组策略之类的东西悄悄吞掉还报成功。
        var (ok, detail) = Read();
        if (!ok)
            throw new OpException("自启项写进去了又读不回来：" + detail);

        return $"已打开登录自启：{command}（HKCU\\{RunKeyPath}\\{ValueName}）";
    }

    /// <summary>关掉自启；本来就没开也算成功。</summary>
    public static string Disable()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath, writable: true);
            if (key?.GetValue(ValueName) is null)
                return "已关闭登录自启（本来就没开）";
            key.DeleteValue(ValueName, throwOnMissingValue: false);
        }
        catch (Exception ex)
        {
            throw new OpException($"删自启项失败：{ex.Message}");
        }

        return "已关闭登录自启";
    }

    /// <summary>状态：自启项在不在。<paramref name="detail"/> 给一句人能读的说明。</summary>
    public static bool IsEnabled(out string detail)
    {
        var (ok, text) = Read();
        detail = text;
        return ok;
    }

    private static (bool Ok, string Detail) Read()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(RunKeyPath);
            var value = key?.GetValue(ValueName) as string;
            if (string.IsNullOrWhiteSpace(value))
                return (false, "未打开：当前用户的 Run 键里没有自启项");
            return (true, $"已打开：登录后自动运行 {value}");
        }
        catch (Exception ex)
        {
            return (false, "读不了当前用户的 Run 键：" + ex.Message);
        }
    }
}
