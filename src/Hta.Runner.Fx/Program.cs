using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

// HTA 常驻执行器（.NET Framework 版）
// 用 Windows 自带 CLR 运行，双击/外壳启动即可拿到普通完整性，避免 .lnk 与 .ps1 的安全警告。
// 协议：artifacts\queue\in\*.job 为 key=value 文本；结果写 artifacts\queue\out\<id>.result.json
namespace HtaRunnerFx
{
    internal static class Program
    {
        private static string _root;
        private static string _inDir, _outDir, _doneDir, _logPath, _stopPath, _heartbeat;

        private static int Main(string[] args)
        {
            _root = FindRoot(args);
            var queue = Path.Combine(_root, "artifacts", "queue");
            _inDir = Path.Combine(queue, "in");
            _outDir = Path.Combine(queue, "out");
            _doneDir = Path.Combine(queue, "done");
            _logPath = Path.Combine(queue, "runner.log");
            _stopPath = Path.Combine(queue, "stop.job");
            _heartbeat = Path.Combine(queue, "runner.heartbeat");
            Directory.CreateDirectory(_inDir);
            Directory.CreateDirectory(_outDir);
            Directory.CreateDirectory(_doneDir);

            Log("runner-fx started pid=" + Process.GetCurrentProcess().Id + " root=" + _root);
            while (true)
            {
                if (File.Exists(_stopPath)) { Log("stop.job 出现，退出"); break; }
                File.WriteAllText(_heartbeat, DateTime.Now.ToString("o"));
                string[] jobs;
                try { jobs = Directory.GetFiles(_inDir, "*.job"); }
                catch (Exception ex) { Log("扫队列失败：" + ex.Message); jobs = new string[0]; }
                foreach (var job in jobs)
                {
                    try { RunJob(job); }
                    catch (Exception ex) { Log("任务异常 " + job + "：" + ex.Message); }
                }
                Thread.Sleep(300);
            }
            return 0;
        }

        private static string FindRoot(string[] args)
        {
            for (int i = 0; i + 1 < args.Length; i++)
                if (args[i] == "--root") return args[i + 1];
            var cfg = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "runner.json");
            if (File.Exists(cfg))
            {
                foreach (var line in File.ReadAllLines(cfg))
                {
                    var t = line.Trim();
                    if (t.StartsWith("root=")) return t.Substring(5).Trim().Trim('"');
                }
            }
            var dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                if (File.Exists(Path.Combine(dir.FullName, "AGENTS.md"))) return dir.FullName;
                dir = dir.Parent;
            }
            return Directory.GetCurrentDirectory();
        }

        private static void RunJob(string jobFile)
        {
            var name = Path.GetFileName(jobFile);
            var id = name.EndsWith(".job", StringComparison.OrdinalIgnoreCase) ? name.Substring(0, name.Length - 4) : name;
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var line in File.ReadAllLines(jobFile))
            {
                var t = line.Trim();
                if (t.Length == 0 || t[0] == '#') continue;
                var eq = t.IndexOf('=');
                if (eq <= 0) continue;
                map[t.Substring(0, eq).Trim()] = t.Substring(eq + 1).Trim();
            }
            if (!map.ContainsKey("file")) { Log("跳过无 file 的任务：" + id); return; }

            var kind = Get(map, "kind", "exe");
            var file = map["file"].Trim('"');
            var argText = Get(map, "args", "");
            var cwd = Get(map, "cwd", _root);
            int timeoutSec;
            if (!int.TryParse(Get(map, "timeoutSec", "1800"), out timeoutSec) || timeoutSec <= 0) timeoutSec = 1800;

            var psi = new ProcessStartInfo();
            if (kind == "powershell")
            {
                psi.FileName = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
                psi.Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File \"" + file + "\"" + (argText.Length > 0 ? " " + argText : "");
            }
            else
            {
                psi.FileName = file;
                psi.Arguments = argText;
            }
            psi.WorkingDirectory = cwd;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.StandardOutputEncoding = new UTF8Encoding(false);
            psi.StandardErrorEncoding = new UTF8Encoding(false);
            psi.EnvironmentVariables["HTA_HOME"] = Path.Combine(_root, ".tools", "hta");
            psi.EnvironmentVariables["HTA_APPS"] = Path.Combine(_root, "artifacts", "apps");

            Log("job " + id + " start kind=" + kind + " file=" + file);
            var sw = Stopwatch.StartNew();
            var stdout = new StringBuilder();
            var stderr = new StringBuilder();
            var status = "ok";
            int exit = -1;
            var started = DateTime.Now;
            try
            {
                using (var p = new Process())
                {
                    p.StartInfo = psi;
                    p.OutputDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) lock (stdout) stdout.AppendLine(e.Data); };
                    p.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { if (e.Data != null) lock (stderr) stderr.AppendLine(e.Data); };
                    p.Start();
                    p.BeginOutputReadLine();
                    p.BeginErrorReadLine();
                    if (!p.WaitForExit(timeoutSec * 1000))
                    {
                        status = "timeout";
                        try { Process.Start("taskkill", "/T /F /PID " + p.Id).WaitForExit(5000); } catch { }
                        p.WaitForExit(5000);
                    }
                    exit = p.HasExited ? p.ExitCode : -1;
                    if (status == "ok" && exit != 0) status = "failed";
                }
            }
            catch (Exception ex)
            {
                status = "error";
                lock (stderr) stderr.AppendLine(ex.Message);
            }
            sw.Stop();
            var result = "{\n" +
                "  \"id\": " + Q(id) + ",\n" +
                "  \"status\": " + Q(status) + ",\n" +
                "  \"exitCode\": " + exit + ",\n" +
                "  \"startedAt\": " + Q(started.ToString("o")) + ",\n" +
                "  \"endedAt\": " + Q(DateTime.Now.ToString("o")) + ",\n" +
                "  \"ms\": " + sw.ElapsedMilliseconds + ",\n" +
                "  \"stdout\": " + Q(Tail(stdout.ToString(), 40000)) + ",\n" +
                "  \"stderr\": " + Q(Tail(stderr.ToString(), 40000)) + ",\n" +
                "  \"file\": " + Q(file) + ",\n" +
                "  \"kind\": " + Q(kind) + ",\n" +
                "  \"note\": " + Q(Get(map, "note", "")) + ",\n" +
                "  \"runnerPid\": " + Process.GetCurrentProcess().Id + "\n" +
                "}\n";
            File.WriteAllText(Path.Combine(_outDir, id + ".result.json"), result, new UTF8Encoding(false));
            try { File.Delete(Path.Combine(_outDir, id + ".result.json.tmp")); } catch { }
            try { File.Move(jobFile, Path.Combine(_doneDir, name)); } catch { }
            Log("job " + id + " done status=" + status + " exit=" + exit + " ms=" + sw.ElapsedMilliseconds);
        }

        private static string Get(Dictionary<string, string> map, string key, string fallback)
        {
            string v;
            return map.TryGetValue(key, out v) ? v : fallback;
        }

        private static string Tail(string s, int max)
        {
            if (s == null) return "";
            if (s.Length <= max) return s;
            return "…（前 " + (s.Length - max) + " 字符已截断）\n" + s.Substring(s.Length - max);
        }

        private static string Q(string s)
        {
            if (s == null) return "null";
            var b = new StringBuilder("\"");
            foreach (var c in s)
            {
                switch (c)
                {
                    case '"': b.Append("\\\""); break;
                    case '\\': b.Append("\\\\"); break;
                    case '\n': b.Append("\\n"); break;
                    case '\r': b.Append("\\r"); break;
                    case '\t': b.Append("\\t"); break;
                    default:
                        if (c < 0x20) b.Append("\\u").Append(((int)c).ToString("x4", CultureInfo.InvariantCulture));
                        else b.Append(c);
                        break;
                }
            }
            b.Append("\"");
            return b.ToString();
        }

        private static void Log(string msg)
        {
            var line = DateTime.Now.ToString("HH:mm:ss.fff") + " " + msg + Environment.NewLine;
            try { File.AppendAllText(_logPath, line, new UTF8Encoding(false)); } catch { }
        }
    }
}
