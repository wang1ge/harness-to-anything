using System.Globalization;

namespace Hta.Core;

/// <summary>二维数据与 COM 数组之间的转换、排序。纯函数，可脱离 Excel 测试。</summary>
public static class Matrix
{
    /// <summary>把 COM 返回的 object[,] / 单值 / 交错数组统一成行优先的锯齿数组。</summary>
    public static object?[][] ToJagged(object? value)
    {
        switch (value)
        {
            case null:
            case DBNull:
                return Array.Empty<object?[]>();

            case object?[][] jagged:
                return jagged;

            case object?[] single:
                return new[] { single.Select(Normalize).ToArray() };

            case Array arr when arr.Rank == 2:
            {
                var r0 = arr.GetLowerBound(0);
                var r1 = arr.GetUpperBound(0);
                var c0 = arr.GetLowerBound(1);
                var c1 = arr.GetUpperBound(1);
                var rows = new object?[r1 - r0 + 1][];
                for (var i = r0; i <= r1; i++)
                {
                    var row = new object?[c1 - c0 + 1];
                    for (var j = c0; j <= c1; j++) row[j - c0] = Normalize(arr.GetValue(i, j));
                    rows[i - r0] = row;
                }
                return rows;
            }

            case Array arr when arr.Rank == 1:
            {
                var row = new object?[arr.Length];
                for (var i = arr.GetLowerBound(0); i <= arr.GetUpperBound(0); i++)
                    row[i - arr.GetLowerBound(0)] = Normalize(arr.GetValue(i));
                return new[] { row };
            }

            default:
                return new[] { new[] { Normalize(value) } };
        }
    }

    /// <summary>转成 Excel 接受的一基二维数组。</summary>
    public static object[,] ToComArray(object?[][] rows)
    {
        var (r, c) = Dims(rows);
        if (r == 0 || c == 0) throw new OpException("不能写入空区域");
        var array = Array.CreateInstance(typeof(object), new[] { r, c }, new[] { 1, 1 });
        for (var i = 0; i < r; i++)
            for (var j = 0; j < c; j++)
                array.SetValue(rows[i][j] ?? "", i + 1, j + 1);
        return (object[,])array;
    }

    public static (int Rows, int Cols) Dims(object?[][] rows)
    {
        if (rows.Length == 0) return (0, 0);
        return (rows.Length, rows[0].Length);
    }

    /// <summary>列说明：字母（A/B/AA）或从 1 开始的数字，返回 0 基下标。</summary>
    public static int ColumnIndex(string? spec)
    {
        if (string.IsNullOrWhiteSpace(spec)) return 0;
        spec = spec.Trim();
        if (int.TryParse(spec, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number))
            return number - 1;
        var index = 0;
        foreach (var ch in spec.ToUpperInvariant())
        {
            if (ch is < 'A' or > 'Z') throw new OpException($"列说明只能是字母或数字：{spec}");
            index = index * 26 + (ch - 'A' + 1);
        }
        return index - 1;
    }

    /// <summary>按某列排序。空白值一律沉底，排序稳定。</summary>
    public static object?[][] SortRows(object?[][] rows, int column, bool descending)
    {
        if (rows.Length <= 1) return rows;
        var comparer = Comparer<object?>.Create(CompareCells);

        var blanks = new List<object?[]>();
        var filled = new List<object?[]>();
        foreach (var row in rows)
            (IsBlank(Cell(row, column)) ? blanks : filled).Add(row);

        var sorted = descending
            ? filled.OrderByDescending(r => Cell(r, column), comparer)
            : filled.OrderBy(r => Cell(r, column), comparer);

        return sorted.Concat(blanks).ToArray();
    }

    public static object? Cell(object?[] row, int index) =>
        index >= 0 && index < row.Length ? row[index] : null;

    public static bool IsBlank(object? value) =>
        value is null || value is DBNull || (value is string s && string.IsNullOrWhiteSpace(s));

    private static bool IsNumber(object? value) =>
        value is double or float or int or long or short or decimal or byte or sbyte or ushort or uint or ulong;

    private static int CompareCells(object? a, object? b)
    {
        var aBlank = IsBlank(a);
        var bBlank = IsBlank(b);
        if (aBlank || bBlank) return aBlank == bBlank ? 0 : aBlank ? 1 : -1;

        if (IsNumber(a) && IsNumber(b))
            return Convert.ToDouble(a, CultureInfo.InvariantCulture)
                .CompareTo(Convert.ToDouble(b, CultureInfo.InvariantCulture));

        if (a is bool ba && b is bool bb) return ba.CompareTo(bb);

        if (a is DateTime da && b is DateTime db) return da.CompareTo(db);

        return string.Compare(
            Convert.ToString(a, CultureInfo.InvariantCulture),
            Convert.ToString(b, CultureInfo.InvariantCulture),
            StringComparison.OrdinalIgnoreCase);
    }

    private static object? Normalize(object? value) => value switch
    {
        null or DBNull => null,
        // COM 的 Value2 会把日期给成序列号，保留原样可避免时区歧义
        _ => value,
    };
}