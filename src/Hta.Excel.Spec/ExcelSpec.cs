using Hta.Core;

namespace Hta.Excel;

/// <summary>
/// Excel op 参数的纯函数规格层。这里只做"字符串 → COM 常量"的翻译，
/// 不碰 Excel 对象模型，方便单元测试覆盖那些容易写错的映射（颜色是 BGR 不是 RGB、
/// 列号是 1-based、图表类型是魔数）。
/// </summary>
public static class ExcelSpec
{
    /// <summary>XlFormatConditionOperator 常量。</summary>
    public static int CondOperator(string? rule, bool between)
    {
        var name = (rule ?? "greater").Trim().ToLowerInvariant().Replace('-', '_').Replace(' ', '_');
        return name switch
        {
            "between" => 1,
            "not_between" => 2,
            "equal" or "=" => 3,
            "not_equal" or "!=" => 4,
            "greater" or ">" => 5,
            "less" or "<" => 6,
            "greater_equal" or ">=" => 7,
            "less_equal" or "<=" => 8,
            "formula" => between ? 1 : 2, // 只用于错误提示前的兜底
            _ => throw new OpException($"条件格式规则未知：{rule}（可用 greater/less/between/equal/not_equal/greater_equal/less_equal/formula）"),
        };
    }

    /// <summary>把 "#RRGGBB" / "RRGGBB" 转成 Excel 的 BGR 整数。空值返回 null。</summary>
    public static int? Color(string? spec)
    {
        if (string.IsNullOrWhiteSpace(spec)) return null;

        var s = spec.Trim().TrimStart('#');
        if (s.StartsWith("0x", StringComparison.OrdinalIgnoreCase)) s = s[2..];
        if (s.Length == 3) s = string.Concat(s.Select(c => new string(c, 2))); // #f00 → #ff0000
        if (s.Length != 6 || !s.All(Uri.IsHexDigit))
            throw new OpException($"颜色格式无效：{spec}（示例 #FF0000）");

        var r = Convert.ToInt32(s[..2], 16);
        var g = Convert.ToInt32(s.Substring(2, 2), 16);
        var b = Convert.ToInt32(s.Substring(4, 2), 16);
        return r | (g << 8) | (b << 16);
    }

    /// <summary>把 "A:C" / "A,C,E" / "3:5" 解析成 1-based 列号集合（含端点）。</summary>
    public static IReadOnlyList<int> Columns(string spec)
    {
        if (string.IsNullOrWhiteSpace(spec)) throw new OpException("缺少 cols（示例 A:C 或 A,C,E）");

        var result = new List<int>();
        foreach (var part in spec.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            var dash = part.IndexOf('-');
            if (dash < 0) dash = part.IndexOf(':');
            if (dash < 0)
            {
                result.Add(ColumnNumber(part));
                continue;
            }

            var from = ColumnNumber(part[..dash]);
            var to = ColumnNumber(part[(dash + 1)..]);
            var step = from <= to ? 1 : -1;
            for (var i = from; ; i += step)
            {
                result.Add(i);
                if (i == to) break;
            }
        }

        return result;
    }

    /// <summary>"A" → 1，"AB" → 28。</summary>
    public static int ColumnNumber(string letters)
    {
        var s = letters.Trim().ToUpperInvariant();
        if (s.Length == 0 || s.Length > 3 || !s.All(c => c is >= 'A' and <= 'Z'))
            throw new OpException($"列名无效：{letters}（示例 A 或 AB）");

        var n = 0;
        foreach (var c in s) n = n * 26 + (c - 'A' + 1);
        return n;
    }

    /// <summary>1 → "A"，28 → "AB"（ColumnNumber 的反函数）。</summary>
    public static string ColumnName(int number)
    {
        if (number is < 1 or > 16384) throw new OpException($"列号超出范围：{number}（1..16384）");
        var s = "";
        for (var n = number; n > 0; n = (n - 1) / 26)
            s = (char)('A' + (n - 1) % 26) + s;
        return s;
    }

    /// <summary>
    /// 列宽表：{"A":22,"B":14} → {1:22, 2:14}。键必须是列名，值 1..255。
    /// </summary>
    public static IReadOnlyDictionary<int, int> WidthMap(System.Text.Json.JsonElement widths)
    {
        var map = new SortedDictionary<int, int>();
        if (widths.ValueKind != System.Text.Json.JsonValueKind.Object)
            throw new OpException("widths 必须是对象，例如 {\"A\":22,\"B\":14}");

        foreach (var p in widths.EnumerateObject())
        {
            var column = ColumnNumber(p.Name);
            if (p.Value.ValueKind != System.Text.Json.JsonValueKind.Number || !p.Value.TryGetInt32(out var w))
                throw new OpException($"widths 的 {p.Name} 必须是整数");
            if (w is < 1 or > 255) throw new OpException($"列宽超出范围：{p.Name}={w}（1..255）");
            map[column] = w;
        }

        return map;
    }

    /// <summary>图表类型名 → XlChartType 常量。</summary>
    public static int ChartType(string? name)
    {
        var key = (name ?? "column").Trim().ToLowerInvariant().Replace('-', '_');
        return key switch
        {
            "column" or "col" => 51,           // xlColumnClustered
            "stacked_column" or "column_stacked" => 52,
            "bar" => 57,                       // xlBarClustered
            "stacked_bar" or "bar_stacked" => 58,
            "line" => 4,                       // xlLine
            "line_markers" => 65,              // xlLineMarkers
            "pie" => 5,                        // xlPie
            "doughnut" or "ring" => -4120,     // xlDoughnut
            "area" => 1,                       // xlArea
            _ => throw new OpException($"图表类型未知：{name}（可用 column/bar/line/line_markers/pie/doughnut/area/stacked_column/stacked_bar）"),
        };
    }

    /// <summary>水平对齐 → XlHAlign；垂直对齐 → XlVAlign。空值返回 null。</summary>
    public static (int? Horizontal, int? Vertical) Align(string? spec)
    {
        if (string.IsNullOrWhiteSpace(spec)) return (null, null);

        int? h = null, v = null;
        foreach (var raw in spec.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
        {
            switch (raw.Trim().ToLowerInvariant())
            {
                case "left": h = -4131; break;
                case "center" or "centre": h = -4108; break;
                case "right": h = -4152; break;
                case "top": v = -4160; break;
                case "middle": v = -4108; break;
                case "bottom": v = -4107; break;
                default: throw new OpException($"对齐方式未知：{raw}（可用 left/center/right/top/middle/bottom，逗号分隔）");
            }
        }

        return (h, v);
    }

    /// <summary>透视表值字段的聚合方式 → XlConsolidationFunction。</summary>
    public static int PivotAgg(string? name)
    {
        var key = (name ?? "count").Trim().ToLowerInvariant().Replace('-', '_');
        return key switch
        {
            "count" or "counta" or "计数" => -4112,   // xlCount
            "sum" or "求和" => -4157,                  // xlSum
            "average" or "avg" or "mean" or "平均" => -4106, // xlAverage
            "max" or "最大" => -4136,                 // xlMax
            "min" or "最小" => -4139,                 // xlMin
            _ => throw new OpException($"聚合方式未知：{name}（可用 count/sum/average/max/min）"),
        };
    }

    /// <summary>AutoFilter 的 Operator：and = xlAnd，or = xlOr。</summary>
    public static int FilterOperator(string? name)
    {
        var key = (name ?? "and").Trim().ToLowerInvariant();
        return key switch
        {
            "and" or "与" or "并且" => 1,   // xlAnd
            "or" or "或" or "或者" => 2,    // xlOr
            _ => throw new OpException($"筛选逻辑未知：{name}（可用 and/or）"),
        };
    }

    /// <summary>图例位置 → XlLegendPosition；none/空 表示隐藏图例（返回 null）。</summary>
    public static int? LegendPosition(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        var key = name.Trim().ToLowerInvariant();
        return key switch
        {
            "none" or "hide" or "off" or "无" => null,
            "right" or "右" => -4152,
            "top" or "上" => -4160,
            "left" or "左" => -4131,
            "bottom" or "下" => -4107,
            _ => throw new OpException($"图例位置未知：{name}（可用 right/top/left/bottom/none）"),
        };
    }

    /// <summary>打印方向 → XlPageOrientation：portrait=1，landscape=2。空值返回 null。</summary>
    public static int? PrintOrientation(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        return name.Trim().ToLowerInvariant() switch
        {
            "portrait" or "纵向" => 1,   // xlPortrait
            "landscape" or "横向" => 2,  // xlLandscape
            _ => throw new OpException($"打印方向未知：{name}（可用 portrait/landscape）"),
        };
    }

    /// <summary>纸张大小 → XlPaperSize。空值返回 null。</summary>
    public static int? PaperSize(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        return name.Trim().ToLowerInvariant().Replace("-", "") switch
        {
            "a4" => 9,
            "a3" => 8,
            "a5" => 11,
            "b5" => 13,
            "letter" => 1,
            "legal" => 5,
            _ => throw new OpException($"纸张未知：{name}（可用 A4/A3/A5/B5/letter/legal）"),
        };
    }
}