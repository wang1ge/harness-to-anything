using System.Diagnostics;

namespace Hta.Tests;

/// <summary>
/// 测试骨架：计数、分组、按名字过滤。
///
/// <para>
/// 分包之后，一次改动通常只影响一个包。全套 238 项跑一遍要十几秒、还常常连带
/// Office/浏览器这些重活，改一行 Excel 却要等全套并不划算。所以每批新用例写在
/// 自己的文件里（<c>tests/Hta.Tests/Cases/*.cs</c>），用 <see cref="Suite"/>
/// 注册一个名字，然后：
/// </para>
/// <code>
/// powershell -File scripts\test.ps1 -Filter excel   # 只跑 excel 那组
/// powershell -File scripts\test.ps1                # 全套
/// </code>
/// <para>
/// 名字按<b>包含</b>匹配（不分大小写），可以写 <c>excel</c>、<c>d1</c> 这种短词；
/// 一个文件里也可以注册多组。
/// </para>
/// </summary>
internal static class TestKit
{
    public static int Passed { get; private set; }
    public static int Failed { get; private set; }
    public static int Skipped { get; private set; }

    /// <summary>只跑名字里包含这个词的组；空串表示不筛。</summary>
    public static string Filter { get; private set; } = "";

    /// <summary>本组是否命中筛选（未命中就跳过，不报错也不算通过）。</summary>
    public static bool Hit(string suiteName) =>
        Filter.Length == 0 || suiteName.Contains(Filter, StringComparison.OrdinalIgnoreCase);

    public static void SetFilter(string filter) => Filter = filter;

    /// <summary>
    /// 注册并执行一组用例。<paramref name="id"/> 用短小的英文标识（<c>excel</c>、<c>d1</c>），
    /// <paramref name="title"/> 是跑批时打印的中文名。
    /// </summary>
    public static void Suite(string id, string title, Action body)
    {
        if (!Hit(id) && !Hit(title))
        {
            Skipped++;
            return;
        }

        var watch = Stopwatch.StartNew();
        body();
        watch.Stop();
        Console.WriteLine($"---- {title}（{watch.ElapsedMilliseconds} ms）");
    }

    /// <summary>跑一条用例：成功打印 PASS，失败打印 FAIL 与原因，不中断后面的用例。</summary>
    public static void Run(string name, Action test)
    {
        try
        {
            test();
            Passed++;
            Console.WriteLine($"PASS  {name}");
        }
        catch (Exception ex)
        {
            Failed++;
            Console.WriteLine($"FAIL  {name}");
            Console.WriteLine($"      {ex.Message}");
        }
    }

    public static void Report()
    {
        Console.WriteLine();
        if (Failed == 0)
            Console.WriteLine(Skipped == 0
                ? $"全部通过：{Passed} 项"
                : $"全部通过：{Passed} 项（跳过了 {Skipped} 组：筛选 {Filter}）");
        else
            Console.WriteLine($"失败 {Failed} 项 / 通过 {Passed} 项");
    }

    public static int ExitCode => Failed == 0 ? 0 : 1;
}
