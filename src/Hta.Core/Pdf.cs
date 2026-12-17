using System.Diagnostics;

namespace Hta.Core;

/// <summary>
/// 不依赖 Office 的文档转 PDF 通道（LibreOffice 无头模式）。
///
/// 为什么需要它：Excel / Word 自己的 <c>ExportAsFixedFormat</c> 会在进程内被第三方加载项劫持
/// （典型是 Foxit 的 PDF Creator 加载项，它会弹一个「打印机设置」对话框，然后 COM 调用永远不返回），
/// 或者被 OfficePLUS 之类要求登录的插件挡住。走 soffice 就完全不碰 Office 进程。
/// </summary>
public static class PdfConverter
{
    /// <summary>找 soffice.exe：环境变量 → PATH → 常见安装位置 → 仓库里的便携版。</summary>
    public static string? Find()
    {
        var env = Environment.GetEnvironmentVariable("HTA_SOFFICE");
        if (!string.IsNullOrWhiteSpace(env))
        {
            var full = Path.GetFullPath(HtaPaths.Expand(env));
            if (!File.Exists(full)) throw new OpException($"HTA_SOFFICE 指向的文件不存在：{full}");
            return full;
        }

        foreach (var dir in (Environment.GetEnvironmentVariable("PATH") ?? "")
                     .Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries))
        {
            try
            {
                var candidate = Path.Combine(dir.Trim().Trim('"'), "soffice.exe");
                if (File.Exists(candidate)) return candidate;
            }
            catch { /* PATH 里有非法项，跳过 */ }
        }

        var pf = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        var pf86 = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
        var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        foreach (var candidate in new[]
                 {
                     Path.Combine(pf, "LibreOffice", "program", "soffice.exe"),
                     Path.Combine(pf86, "LibreOffice", "program", "soffice.exe"),
                     Path.Combine(local, "Programs", "LibreOffice", "program", "soffice.exe"),
                 })
        {
            if (File.Exists(candidate)) return candidate;
        }

        var portable = RepoPortable();
        if (portable is not null) return portable;

        return null;
    }

    /// <summary>
    /// 仓库里自带的那份 soffice.exe。
    /// 不能只从程序目录往上找：hta 会被复制到 %LOCALAPPDATA%\hta\bin 再运行
    /// （见 scripts\hta.cmd，为了绕开沙箱产物带的 Low 完整性标签），
    /// 那份副本上面没有 .tools。所以先用 HTA_REPO / HTA_HOME 反推仓库根。
    /// </summary>
    public static string? RepoPortable()
    {
        foreach (var root in RepoRoots())
        {
            // 我们自己的安装脚本就解到 .tools/libreoffice，先走这条快路
            var portable = Path.Combine(root, ".tools", "libreoffice", "program", "soffice.exe");
            if (File.Exists(portable)) return portable;

            var tools = Path.Combine(root, ".tools");
            if (!Directory.Exists(tools)) continue;
            var hit = FindUnder(tools, "soffice.exe", 6);
            if (hit is not null) return hit;
        }

        return null;
    }

    private static IEnumerable<string> RepoRoots()
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        var repo = Environment.GetEnvironmentVariable("HTA_REPO");
        if (!string.IsNullOrWhiteSpace(repo))
        {
            var full = Path.GetFullPath(HtaPaths.Expand(repo));
            if (seen.Add(full)) yield return full;
        }

        // HTA_HOME 是 <仓库>\.tools\hta
        var home = Environment.GetEnvironmentVariable("HTA_HOME");
        if (!string.IsNullOrWhiteSpace(home))
        {
            var parent = Path.GetDirectoryName(Path.GetDirectoryName(Path.GetFullPath(HtaPaths.Expand(home))));
            if (parent is not null && seen.Add(parent)) yield return parent;
        }

        var probe = new DirectoryInfo(AppContext.BaseDirectory);
        for (var depth = 0; depth < 8 && probe is not null; depth++, probe = probe.Parent)
            if (seen.Add(probe.FullName)) yield return probe.FullName;
    }

    /// <summary>把任意 Office 文件转成 PDF。output 为空时输出到源文件同名的 .pdf。</summary>
    public static async Task<string> ConvertAsync(string input, string? output, CancellationToken ct, int timeoutSeconds = 180)
    {
        var soffice = Find() ?? throw new OpException(
            "没找到 LibreOffice，无法在不碰 Office 的情况下导出 PDF。装一个 LibreOffice，" +
            "或者把便携版放到 .tools/libreoffice 并用环境变量 HTA_SOFFICE 指定 soffice.exe；" +
            "也可以改用 engine: \"excel\" 让 Excel 自己导（前提是机器上没装会劫持导出的加载项）。");

        input = Path.GetFullPath(HtaPaths.Expand(input));
        if (!File.Exists(input)) throw new OpException($"文件不存在：{input}");

        var outDir = output is null
            ? Path.GetDirectoryName(input) ?? "."
            : Path.GetDirectoryName(Path.GetFullPath(output)) ?? ".";
        Directory.CreateDirectory(outDir);
        var expected = output is null
            ? Path.Combine(outDir, Path.GetFileNameWithoutExtension(input) + ".pdf")
            : Path.GetFullPath(output);

        var work = Path.Combine(Path.GetTempPath(), "hta-pdf-" + Guid.NewGuid().ToString("N")[..10]);
        var produced = Path.Combine(work, "out");
        Directory.CreateDirectory(produced);

        // 复用一份公共 profile：首次约 9 秒（要初始化），之后每次约 3.6 秒。
        // 并发时拿不到锁就用一次性私有 profile —— 宁可慢一次，也不让调用方排队干等。
        var shared = SharedProfile();
        Mutex? mutex = null;
        var usingShared = false;
        if (shared is not null)
        {
            mutex = new Mutex(false, @"Local\hta-pdf-profile");
            try { usingShared = mutex.WaitOne(TimeSpan.Zero); }
            catch (AbandonedMutexException) { usingShared = true; }
            catch { usingShared = false; }
        }

        try
        {
            try
            {
                return await RunOnce(soffice, usingShared ? shared! : Path.Combine(work, "profile"),
                    produced, input, expected, ct, timeoutSeconds).ConfigureAwait(false);
            }
            catch (NoOutputException) when (usingShared)
            {
                // 公共 profile 被上次异常退出搞坏了：清掉重来一次，这次用私有 profile。
                TryDelete(shared!);
                return await RunOnce(soffice, Path.Combine(work, "profile"),
                    produced, input, expected, ct, timeoutSeconds).ConfigureAwait(false);
            }
        }
        finally
        {
            if (usingShared)
            {
                try { mutex?.ReleaseMutex(); } catch { /* 不是持有者，忽略 */ }
            }

            mutex?.Dispose();
            try { Directory.Delete(work, recursive: true); } catch { /* 临时目录清不掉不影响结果 */ }
        }
    }

    private static async Task<string> RunOnce(string soffice, string profile, string produced,
        string input, string expected, CancellationToken ct, int timeoutSeconds)
    {
        Directory.CreateDirectory(profile);

        var args =
            $"-env:UserInstallation={new Uri(profile).AbsoluteUri} " +
            $"--headless --norestore --nolockcheck --nodefault --nofirststartwizard " +
            $"--convert-to pdf --outdir \"{produced}\" \"{input}\"";

        var psi = new ProcessStartInfo(soffice)
        {
            Arguments = args,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true,
        };

        using var proc = Process.Start(psi) ?? throw new OpException("启动 LibreOffice 失败");
        var stdoutTask = proc.StandardOutput.ReadToEndAsync();
        var stderrTask = proc.StandardError.ReadToEndAsync();

        using var cts = CancellationTokenSource.CreateLinkedTokenSource(ct);
        cts.CancelAfter(TimeSpan.FromSeconds(timeoutSeconds));
        try
        {
            await proc.WaitForExitAsync(cts.Token).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            try { proc.Kill(entireProcessTree: true); } catch { /* 尽力 */ }
            throw new OpException(
                $"LibreOffice 转换超过 {timeoutSeconds} 秒，已放弃。" +
                "常见原因是它弹了个对话框等人点（首次启动、字体缺失、文件被占用）。");
        }

        var stdout = await stdoutTask.ConfigureAwait(false);
        var stderr = await stderrTask.ConfigureAwait(false);

        var src = Path.Combine(produced, Path.GetFileNameWithoutExtension(input) + ".pdf");
        if (!File.Exists(src))
        {
            var any = Directory.GetFiles(produced, "*.pdf").FirstOrDefault();
            if (any is null)
                throw new NoOutputException($"LibreOffice 没产出 PDF（exit={proc.ExitCode}）。{Clip(stderr + stdout)}");
            src = any;
        }

        File.Copy(src, expected, overwrite: true);
        return expected;
    }

    /// <summary>产物为空 —— 多半是 profile 坏了，可以换一份重试。</summary>
    private sealed class NoOutputException : OpException
    {
        public NoOutputException(string message) : base(message) { }
    }

    private static string? SharedProfile()
    {
        try
        {
            var root = Path.Combine(HtaPaths.Root, "lo-profile");
            Directory.CreateDirectory(root);
            return root;
        }
        catch { return null; }
    }

    private static void TryDelete(string dir)
    {
        try { Directory.Delete(dir, recursive: true); } catch { /* 尽力 */ }
    }

    private static string Clip(string text)
    {
        text = text.Replace("\r", "").Trim();
        return text.Length <= 600 ? text : text[..600] + "…";
    }

    private static string? FindUnder(string root, string fileName, int maxDepth)
    {
        var queue = new Queue<(string Dir, int Depth)>();
        queue.Enqueue((root, 0));
        while (queue.Count > 0)
        {
            var (dir, depth) = queue.Dequeue();
            string[] files;
            try { files = Directory.GetFiles(dir, fileName); }
            catch { continue; }
            if (files.Length > 0) return files[0];
            if (depth >= maxDepth) continue;
            string[] subs;
            try { subs = Directory.GetDirectories(dir); }
            catch { continue; }
            foreach (var sub in subs) queue.Enqueue((sub, depth + 1));
        }
        return null;
    }
}