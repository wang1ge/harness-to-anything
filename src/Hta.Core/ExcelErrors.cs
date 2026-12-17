using System.Globalization;

namespace Hta.Core;

/// <summary>
/// Excel 的错误值经 COM 读回来是 HRESULT 形状的数字（#DIV/0! 是 -2146826281），
/// 直接塞进 JSON 对调用方毫无意义。这里把它们译回 Excel 自己显示的文字。
/// 只认 8 个标准错误值，别的一律原样返回——不要把普通负数当错误改了。
/// </summary>
public static class ExcelErrors
{
    private static readonly Dictionary<double, string> Names = new()
    {
        [-2146826288] = "#NULL!",
        [-2146826281] = "#DIV/0!",
        [-2146826273] = "#VALUE!",
        [-2146826265] = "#REF!",
        [-2146826259] = "#NAME?",
        [-2146826252] = "#NUM!",
        [-2146826246] = "#N/A",
        [-2146826240] = "#GETTING_DATA",
    };

    /// <summary>数字错误码译成文字；其余值（含 null、字符串、正常数字）原样返回。</summary>
    public static object? Map(object? value)
    {
        switch (value)
        {
            case null:
            case DBNull:
                return value;
            case string:
                return value;
            case int i when Names.TryGetValue(i, out var fromInt):
                return fromInt;
            case long l when Names.TryGetValue(l, out var fromLong):
                return fromLong;
            case double d when Names.TryGetValue(d, out var fromDouble):
                return fromDouble;
            case float f when Names.TryGetValue(f, out var fromFloat):
                return fromFloat;
            case decimal m when Names.TryGetValue((double)m, out var fromDecimal):
                return fromDecimal;
            default:
                return value;
        }
    }

    /// <summary>整块处理读回的行列；不是二维数组就原样返回。</summary>
    public static object?[][] MapRows(object?[][] rows)
    {
        for (var r = 0; r < rows.Length; r++)
        {
            var row = rows[r];
            if (row is null) continue;
            for (var c = 0; c < row.Length; c++)
            {
                var mapped = Map(row[c]);
                if (!ReferenceEquals(mapped, row[c])) row[c] = mapped;
            }
        }
        return rows;
    }

    /// <summary>给错误码一个名字，测试与文档用得上。</summary>
    public static string? NameOf(object? value)
    {
        var mapped = Map(value);
        return mapped is string s && s.StartsWith('#') ? s : null;
    }

    /// <summary>已知错误码集合，测试里按个数核对，防止漏。</summary>
    public static IReadOnlyCollection<double> Codes => Names.Keys;

    internal static string Describe(double code) =>
        Names.TryGetValue(code, out var name) ? name : code.ToString(CultureInfo.InvariantCulture);
}
