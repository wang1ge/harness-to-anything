using System.Runtime.InteropServices;
using System.Text;
using Hta.Core;

namespace Hta.Clipboard;

/// <summary>
/// 剪贴板通道（`transport: "clipboard"`）。只做「读」——写和复制粘贴由具体的应用 op 负责
/// （`uia.copy` / `uia.paste`），这样剪贴板本身不需要知道窗口和焦点。
/// </summary>
public sealed class ClipboardAdapter : IAppAdapter
{
    private const uint CF_TEXT = 1;
    private const uint CF_DIB = 8;
    private const uint CF_UNICODETEXT = 13;

    public string Name => "clipboard";
    public CapabilityPack Pack { get; }
    public string Layer => "L1";

    public ClipboardAdapter()
    {
        Pack = CapabilityPack.Parse(LoadPackJson());
    }

    private static string LoadPackJson()
    {
        using var stream = typeof(ClipboardAdapter).Assembly.GetManifestResourceStream("Hta.Clipboard.pack.json")
                           ?? throw new OpException("内嵌能力包丢失：Hta.Clipboard.pack.json");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        return Task.FromResult(op switch
        {
            "read" => Read(args, ct),
            "write" => WriteText(args),
            _ => throw new OpException($"clipboard 不支持 op \"{op}\"")
        });
    }

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct)
        => throw new OpException("clipboard 暂不支持 probe（用 clipboard.read 读当前内容）");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct)
        => Task.FromResult<IReadOnlyList<string>>(new[] { "系统剪贴板" });

    private static OpOutcome WriteText(Args args)
    {
        var text = args.StrReq("text");
        ClipboardText.Write(text);

        return OpOutcome.Of(new
        {
            seq = ClipboardApi.SequenceNumber(),
            length = text.Length,
            preview = ClipboardSpec.Preview(text),
            integrity = Integrity.Current()
        });
    }

    private OpOutcome Read(Args args, CancellationToken ct)
    {
        var kind = ClipboardSpec.Kind(args.Str("format"));
        var wait = args.Bool("wait");
        var timeout = Math.Clamp(args.Int("timeout", 3000), 0, 60_000);
        var interval = Math.Clamp(args.Int("interval", 100), 20, 1000);

        var before = ClipboardApi.SequenceNumber();

        if (wait)
        {
            var sw = System.Diagnostics.Stopwatch.StartNew();
            while (ClipboardApi.SequenceNumber() == before)
            {
                ct.ThrowIfCancellationRequested();
                if (sw.ElapsedMilliseconds >= timeout)
                    throw new OpException($"clipboard.read：等了 {timeout} ms 剪贴板没有变化");
                Thread.Sleep(interval);
            }
        }

        var seq = ClipboardApi.SequenceNumber();

        return kind switch
        {
            "formats" => OpOutcome.Of(new
            {
                seq,
                changed = seq != before,
                integrity = Integrity.Current(),
                formats = ClipboardApi.Formats()
            }, $"剪贴板有 {ClipboardApi.Formats().Count} 种格式"),

            "image" => ReadImage(seq, before),

            _ => ReadText(seq, before)
        };
    }

    private static OpOutcome ReadText(uint seq, uint before)
    {
        var text = ClipboardApi.Text();
        var empty = string.IsNullOrEmpty(text);

        return OpOutcome.Of(new
        {
            seq,
            changed = seq != before,
            format = "text",
            integrity = Integrity.Current(),
            empty,
            length = text?.Length ?? 0,
            text,
            preview = ClipboardSpec.Preview(text ?? "")
        }, empty ? "剪贴板没有文本" : $"读到 {text!.Length} 个字符：{ClipboardSpec.Preview(text)}");
    }

    private static OpOutcome ReadImage(uint seq, uint before)
    {
        var image = ClipboardApi.Dib();

        return OpOutcome.Of(new
        {
            seq,
            changed = seq != before,
            format = "image",
            empty = image is null,
            image = image is null ? null : new
            {
                width = image.Value.Width,
                height = image.Value.Height,
                bits = image.Value.BitsPerPixel,
                bytes = image.Value.Bytes
            }
        }, image is null ? "剪贴板没有位图" : $"剪贴板有位图 {image.Value.Width}×{image.Value.Height}");
    }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;

    /// <summary>Win32 剪贴板的最小封装：打开有重试，句柄一律 finally 释放。</summary>
    private static class ClipboardApi
    {
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool CloseClipboard();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr GetClipboardData(uint uFormat);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern uint EnumClipboardFormats(uint format);

        [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern int GetClipboardFormatName(uint format, StringBuilder lpszFormatName, int cchMaxCount);

        [DllImport("user32.dll")]
        private static extern uint GetClipboardSequenceNumber();

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GlobalUnlock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern UIntPtr GlobalSize(IntPtr hMem);

        public static uint SequenceNumber() => GetClipboardSequenceNumber();

        /// <summary>剪贴板是独占资源，别的进程正开着就等一会儿（最多 ~600 ms）。</summary>
        private static void Open()
        {
            for (var i = 0; i < 15; i++)
            {
                if (OpenClipboard(IntPtr.Zero)) return;
                Thread.Sleep(40);
            }

            var err = Marshal.GetLastWin32Error();
            throw new OpException(err == 5
                ? "clipboard.read：打不开剪贴板（Access denied）。别的完整性级别的进程正占着它，或本进程权限不足。"
                : $"clipboard.read：打不开剪贴板（Win32 错误 {err}）");
        }

        public static List<string> Formats()
        {
            var list = new List<string>();
            Open();
            try
            {
                uint format = 0;
                while ((format = EnumClipboardFormats(format)) != 0)
                {
                    var name = ClipboardSpec.FormatName(format);
                    if (name is null && format >= 0xC000)
                    {
                        var sb = new StringBuilder(256);
                        var len = GetClipboardFormatName(format, sb, sb.Capacity);
                        name = len > 0 ? sb.ToString(0, len) : $"format-{format}";
                    }

                    list.Add(name ?? $"format-{format}");
                }
            }
            finally
            {
                CloseClipboard();
            }

            return list;
        }

        public static string? Text()
        {
            Open();
            try
            {
                var ptr = GetClipboardData(CF_UNICODETEXT);
                if (ptr != IntPtr.Zero)
                {
                    var handle = GlobalLock(ptr);
                    if (handle == IntPtr.Zero) return null;
                    try { return Marshal.PtrToStringUni(handle); }
                    finally { GlobalUnlock(ptr); }
                }

                // 老程序只给 ANSI 的 CF_TEXT
                ptr = GetClipboardData(CF_TEXT);
                if (ptr == IntPtr.Zero) return null;
                var ansi = GlobalLock(ptr);
                if (ansi == IntPtr.Zero) return null;
                try { return Marshal.PtrToStringAnsi(ansi); }
                finally { GlobalUnlock(ptr); }
            }
            finally
            {
                CloseClipboard();
            }
        }

        public static (int Width, int Height, int BitsPerPixel, int Bytes)? Dib()
        {
            Open();
            try
            {
                var ptr = GetClipboardData(CF_DIB);
                if (ptr == IntPtr.Zero) return null;
                var handle = GlobalLock(ptr);
                if (handle == IntPtr.Zero) return null;
                try
                {
                    var size = (int)GlobalSize(ptr).ToUInt64();
                    var header = new byte[Math.Min(Math.Max(size, 0), 64)];
                    Marshal.Copy(handle, header, 0, header.Length);
                    var dims = ClipboardSpec.DibSize(header);
                    if (dims is null) return null;
                    return (dims.Value.Width, dims.Value.Height, dims.Value.BitsPerPixel, size);
                }
                finally
                {
                    GlobalUnlock(ptr);
                }
            }
            finally
            {
                CloseClipboard();
            }
        }
    }
}