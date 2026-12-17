namespace Hta.Core;

/// <summary>
/// Excel 启动/附着里那些"纯算术"的部分：不碰 COM，可以脱离 Excel 跑测试。
/// </summary>
public static class ExcelLaunch
{
    /// <summary>
    /// 取原生对象模型（OBJID_NATIVEOM）时要试的窗口类，按成功率排序。
    /// <para>Excel 的 NATIVEOM 在工作簿窗口 <c>EXCEL7</c> 上（<c>XLMAIN → XLDESK → EXCEL7</c>）。
    /// 直接对 <c>XLMAIN</c> 取会返回 E_FAIL（0x80004005）——实测日志里
    /// <c>AccessibleObjectFromWindow 失败 hr=0x80004005</c>、附着成功 0 次，10 次全部靠
    /// CoCreateInstance 兜底（每次多付 60 秒），根因就在这里。</para>
    /// </summary>
    public static readonly string[] WindowClasses = { "EXCEL7", "XLMAIN" };

    /// <summary>预热用的工作簿文件名（落在 HTA 状态目录里）。</summary>
    public const string ScratchFileName = "hta-prewarm.xlsx";

    public static string ScratchPath() => Path.Combine(HtaPaths.Root, ScratchFileName);

    /// <summary>
    /// 窗口标题是不是「受保护的视图」。
    /// <para>中文 Excel 标题里是「受保护的视图」，繁体是「受保護的檢視」，英文是「Protected View」。
    /// 附着前先认出来，就能直接放弃"带文档启动"这条路，改用 COM 打开（实测 0.5 秒且不进 PV）。</para>
    /// </summary>
    public static bool IsProtectedViewTitle(string? title)
    {
        if (string.IsNullOrWhiteSpace(title)) return false;
        return title.Contains("受保护的视图", StringComparison.Ordinal)
               || title.Contains("受保護的檢視", StringComparison.Ordinal)
               || title.Contains("Protected View", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>把文档路径变成 EXCEL.EXE 的命令行参数：含空格/中文的路径必须整体加引号。</summary>
    public static string Quote(string path)
    {
        var escaped = path.Replace("\"", "\\\"");
        return "\"" + escaped + "\"";
    }
}