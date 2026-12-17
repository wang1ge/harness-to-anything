using System;
using Hta.Core;

namespace Hta.Uia;

/// <summary>
/// 动作后的内建校验：<c>verify=closed</c> / <c>visible</c> / <c>text</c>。
/// 单独抽出来是为了能单测判定逻辑——真实的窗口状态没法在测试里稳定复现。
/// </summary>
public static class VerifySpec
{
    public enum Kind
    {
        None,
        Closed,
        Visible,
        Text,
    }

    public static Kind ParseKind(string? text) => (text ?? "").Trim().ToLowerInvariant() switch
    {
        "" or "none" => Kind.None,
        "closed" or "gone" => Kind.Closed,
        "visible" => Kind.Visible,
        "text" => Kind.Text,
        _ => throw new OpException($"不认识的 verify={text}（可用 closed / visible / text）"),
    };

    /// <summary>期望值优先取 verify_text，退回 text（打字类 op 原本就有 text）。</summary>
    public static string Required(string? verifyText, string? text) => verifyText ?? text ?? "";

    public static bool Satisfied(Kind kind, bool found, bool visible, string? text, string? expected) => kind switch
    {
        Kind.None => true,
        Kind.Closed => !found,
        Kind.Visible => found && visible,
        Kind.Text => found && !string.IsNullOrEmpty(expected) &&
                     (text ?? "").Contains(expected, StringComparison.OrdinalIgnoreCase),
        _ => false,
    };

    public static string Name(Kind kind) => kind switch
    {
        Kind.Closed => "closed",
        Kind.Visible => "visible",
        Kind.Text => "text",
        _ => "none",
    };
}