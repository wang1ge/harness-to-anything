using Microsoft.Win32;

namespace Hta.Core;

/// <summary>
/// 找 Office 可执行文件。放在内核里，是因为 CLI 的 <c>hta doctor</c> 需要它，
/// 而适配器现在是可以单独安装/卸载的应用包，CLI 不能再引用适配器程序集。
/// </summary>
public static class OfficeLocator
{
    /// <summary>找 EXCEL.EXE：先问 App Paths，再问 ClickToRun 的安装目录。</summary>
    public static string? FindExcelExe() => FindByAppPath("EXCEL.EXE", "root\\Office16\\EXCEL.EXE");

    /// <summary>找 WINWORD.EXE。</summary>
    public static string? FindWordExe() => FindByAppPath("WINWORD.EXE", "root\\Office16\\WINWORD.EXE");

    /// <summary>找 POWERPNT.EXE。</summary>
    public static string? FindPptExe() => FindByAppPath("POWERPNT.EXE", "root\\Office16\\POWERPNT.EXE");

    private static string? FindByAppPath(string exe, string clickToRunRelative)
    {
        foreach (var root in new[] { Registry.LocalMachine, Registry.CurrentUser })
        {
            try
            {
                using var key = root.OpenSubKey($@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}");
                if (key?.GetValue(null) is string path && File.Exists(path)) return path;
            }
            catch
            {
                // 注册表读不到就换下一个来源
            }
        }

        try
        {
            using var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration");
            if (key?.GetValue("InstallPath") is string install && install.Length > 0)
            {
                var guess = Path.Combine(install, clickToRunRelative);
                if (File.Exists(guess)) return guess;
            }
        }
        catch
        {
            // 同上
        }

        return null;
    }
}