using System.Runtime.InteropServices;

namespace Hta.Core;

/// <summary>
/// 写剪贴板的最小实现。UIA 侧 `uia.copy` 遇到「Ctrl+C 没反应」的控件时（Qt 自绘、部分
/// WinForms 宿主）用它兜底：先用 TextPattern 读出文本，再自己写进剪贴板。
/// </summary>
public static class ClipboardText
{
    private const uint CfUnicodeText = 13;
    private const uint GmemMoveable = 0x0002;

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool OpenClipboard(IntPtr hWndNewOwner);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseClipboard();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool EmptyClipboard();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalLock(IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GlobalUnlock(IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalFree(IntPtr hMem);

    /// <summary>把 <paramref name="text"/> 写进剪贴板（CF_UNICODETEXT）。调用线程不要求 STA。</summary>
    public static void Write(string text)
    {
        var bytes = System.Text.Encoding.Unicode.GetBytes(text + "\0");
        var hMem = GlobalAlloc(GmemMoveable, (UIntPtr)(uint)bytes.Length);
        if (hMem == IntPtr.Zero)
            throw new InvalidOperationException($"GlobalAlloc 失败（Win32 错误 {Marshal.GetLastWin32Error()}）");

        try
        {
            var target = GlobalLock(hMem);
            if (target == IntPtr.Zero)
                throw new InvalidOperationException($"GlobalLock 失败（Win32 错误 {Marshal.GetLastWin32Error()}）");

            try
            {
                Marshal.Copy(bytes, 0, target, bytes.Length);
            }
            finally
            {
                GlobalUnlock(hMem);
            }

            if (!OpenForWrite())
                throw new InvalidOperationException($"打不开剪贴板（Win32 错误 {Marshal.GetLastWin32Error()}）");

            try
            {
                if (!EmptyClipboard())
                    throw new InvalidOperationException($"EmptyClipboard 失败（Win32 错误 {Marshal.GetLastWin32Error()}）");

                if (SetClipboardData(CfUnicodeText, hMem) == IntPtr.Zero)
                    throw new InvalidOperationException($"SetClipboardData 失败（Win32 错误 {Marshal.GetLastWin32Error()}）");

                // 成功后所有权归系统，不能再 GlobalFree。
                hMem = IntPtr.Zero;
            }
            finally
            {
                CloseClipboard();
            }
        }
        finally
        {
            if (hMem != IntPtr.Zero) GlobalFree(hMem);
        }
    }

    private static bool OpenForWrite()
    {
        for (var i = 0; i < 15; i++)
        {
            if (OpenClipboard(IntPtr.Zero)) return true;
            Thread.Sleep(40);
        }

        return false;
    }
}