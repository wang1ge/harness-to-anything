using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace Hta.Core;

/// <summary>
/// 拼错 op / 参数时的最近邻提示。
/// AI 第一次用最容易把名字写错（exce.write、word.replac），报错里顺手给候选，
/// 比让它自己去猜"可用：…"一长串更省 token。
/// </summary>
public static class Suggest
{
    /// <summary>从「缺少参数 foo」或「参数 foo …」里抠出被点名的参数，再对已声明参数做最近邻。</summary>
    public static string ForWrongArg(string error, IEnumerable<string> declared)
    {
        var names = declared.ToList();
        foreach (Match m in Regex.Matches(error, @"(?:缺少参数|参数)[：: ]?([A-Za-z_][A-Za-z0-9_]*)"))
        {
            var token = m.Groups[1].Value;
            if (!names.Contains(token, StringComparer.OrdinalIgnoreCase))
                return For(token, names);
        }
        return "";
    }

    /// <summary>
    /// 在 candidates 里找和 input 最像的几个；够像才返回提示，否则返回空串。
    /// 判据：编辑距离 ≤ max(1, input 长度/3)，或一方是另一方的前缀（name ⇄ name_formula 这种）。
    /// </summary>
    public static string For(string input, IEnumerable<string> candidates, int take = 3)
    {
        if (string.IsNullOrWhiteSpace(input)) return "";

        var want = input.Trim().ToLowerInvariant();
        var scored = candidates
            .Where(c => !string.IsNullOrWhiteSpace(c) && !string.Equals(c, want, StringComparison.Ordinal))
            .Select(c => (name: c, dist: Distance(want, c.ToLowerInvariant())))
            .Where(x => x.dist <= Math.Max(1, want.Length / 3)
                        || x.name.StartsWith(want, StringComparison.OrdinalIgnoreCase)
                        || want.StartsWith(x.name, StringComparison.OrdinalIgnoreCase))
            .OrderBy(x => x.dist)
            .ThenBy(x => x.name, StringComparer.Ordinal)
            .Take(take)
            .Select(x => x.name)
            .ToList();

        return scored.Count == 0 ? "" : $"（你是不是要：{string.Join(" / ", scored)}）";
    }

    /// <summary>Levenshtein 编辑距离（两行滚动，op 名单都很短，不用优化）。</summary>
    public static int Distance(string a, string b)
    {
        if (a.Length == 0) return b.Length;
        if (b.Length == 0) return a.Length;

        var prev = new int[b.Length + 1];
        for (var j = 0; j <= b.Length; j++) prev[j] = j;

        for (var i = 1; i <= a.Length; i++)
        {
            var cur = new int[b.Length + 1];
            cur[0] = i;
            for (var j = 1; j <= b.Length; j++)
            {
                var cost = a[i - 1] == b[j - 1] ? 0 : 1;
                cur[j] = Math.Min(Math.Min(cur[j - 1] + 1, prev[j] + 1), prev[j - 1] + cost);
            }
            prev = cur;
        }

        return prev[b.Length];
    }
}
