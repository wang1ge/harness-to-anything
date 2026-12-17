// 「把已经装了什么、按什么档位跑、授权范围多大」摊开给 doctor 看。
// 单独一个文件：既不想把 Program.cs 撑大，也想让格式能被单测直接钉住。

using System.Text;

namespace Hta.Core;

public static class DoctorPacks
{
    /// <summary>扫包目录，产出 facts / problems 两串。目录不存在时给一条提示，不算故障。</summary>
    public static (List<string> Facts, List<string> Problems) Collect()
    {
        var facts = new List<string>();
        var problems = new List<string>();
        var catalog = new AppCatalog();

        facts.Add($"packs.dir={AppCatalog.Dir}");
        var apps = catalog.Discover();
        foreach (var warning in catalog.Warnings) problems.Add($"应用包警告：{warning}");

        if (apps.Count == 0)
        {
            facts.Add("packs=0（还没装应用包，跑 hta pack install）");
            return (facts, problems);
        }

        facts.Add($"packs={apps.Count}");
        foreach (var app in apps)
        {
            var (opCount, caps, note) = Inspect(app);
            if (note is not null) problems.Add($"{app.Id}：{note}");
            facts.Add(Describe(app.Manifest, opCount, caps));

            if (string.Equals(app.Manifest.Isolation, "user", StringComparison.OrdinalIgnoreCase))
            {
                var record = UserIsolation.Load(app.Id);
                facts.Add(record is null
                    ? $"pack.{app.Id}.user=未安装隔离账户（pack install … --user-isolation 才会建）"
                    : $"pack.{app.Id}.user=账户 {record.Account}，证据{(File.Exists(UserIsolation.EvidencePath(app.Id)) ? "有" : "缺")}");
                if (record is null) problems.Add($"{app.Id}：清单声明 isolation=user 但没有隔离账户记录，op 会一直等队列超时");
            }
        }

        var pending = 0;
        try
        {
            if (Directory.Exists(IsolatedQueue.Dir))
                pending = Directory.GetFiles(IsolatedQueue.Dir, "*.req.json").Length;
        }
        catch
        {
            // 目录权限问题不该让 doctor 崩
        }
        facts.Add($"queue.pending={pending}" + (pending > 0 ? "（有请求没人处理：守护进程没在跑？）" : ""));
        if (pending > 0) problems.Add($"隔离队列有 {pending} 个待处理请求——SYSTEM 守护进程 HTAWorker-* 可能没启动");

        return (facts, problems);
    }

    private static (int OpCount, List<string> Caps, string? Note) Inspect(InstalledApp app)
    {
        var packFile = Path.Combine(app.Directory, app.Manifest.Pack ?? "pack.json");
        if (!File.Exists(packFile)) return (0, new List<string>(), "缺能力包 pack.json");
        try
        {
            var pack = CapabilityPack.LoadFile(packFile);
            var caps = pack.Ops.Values
                .SelectMany(o => (IEnumerable<string>)o.Caps)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(x => x, StringComparer.OrdinalIgnoreCase)
                .ToList();
            return (pack.Ops.Count, caps, null);
        }
        catch (OpException ex)
        {
            return (0, new List<string>(), $"能力包读不了：{ex.Message}");
        }
    }

    /// <summary>
    /// 一行说清一个包的档位、op 数与能力。格式被 <c>DoctorPacksTests</c> 钉住——改格式要同时改测试和文档。
    /// </summary>
    public static string Describe(AppManifest manifest, int opCount, IReadOnlyCollection<string> caps)
    {
        var sb = new StringBuilder();
        sb.Append($"pack.{manifest.Id}={manifest.Name}（{manifest.Layer}）isolation={manifest.Isolation} sandbox={manifest.Sandbox} {opCount} op");
        sb.Append(" caps=").Append(caps.Count == 0 ? "（无）" : string.Join(",", caps));

        var grants = new List<string>();
        if (manifest.Grant("fs") is { } fs) grants.Add($"fs={fs.Count}");
        if (manifest.Grant("net") is { } net) grants.Add($"net={net.Count}");
        sb.Append(" grants=").Append(grants.Count == 0 ? "（不受限）" : string.Join(" ", grants));
        return sb.ToString();
    }
}