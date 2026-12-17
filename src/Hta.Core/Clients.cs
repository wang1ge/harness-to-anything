using System.Text.Json;

namespace Hta.Core;

/// <summary>
/// 一个被允许调用 broker 的客户端。token 是身份，apps/allow 是这个身份能做的事。
/// 没有 clients.json 时退化为"单 token 全权"模式（本地 CLI 的习惯用法）。
/// </summary>
public sealed class ClientProfile
{
    public string Name { get; set; } = "";
    public string Token { get; set; } = "";

    /// <summary>允许的应用（如 excel、word）。空列表 = 不限制。</summary>
    public List<string> Apps { get; set; } = new();

    /// <summary>这个客户端能拿到的最高授权（read / mutate / destructive）。null = 跟随服务端。</summary>
    public string? Allow { get; set; }
}

public static class Clients
{
    public static string File => Path.Combine(HtaPaths.Root, "clients.json");

    public static List<ClientProfile> Load()
    {
        try
        {
            if (!System.IO.File.Exists(File)) return new List<ClientProfile>();
            var list = JsonSerializer.Deserialize<List<ClientProfile>>(System.IO.File.ReadAllText(File), Wire.Json);
            return list ?? new List<ClientProfile>();
        }
        catch
        {
            // 配置文件坏了：当作没有登记过任何客户端，退回单 token 模式（至少不会放宽权限）
            return new List<ClientProfile>();
        }
    }

    public static void Save(List<ClientProfile> clients)
    {
        HtaPaths.Ensure();
        System.IO.File.WriteAllText(File, JsonSerializer.Serialize(clients, Wire.Json));
    }

    /// <summary>登记一个客户端并返回它的 token（只在创建时显示一次）。</summary>
    public static ClientProfile Add(string name, IEnumerable<string>? apps, string? allow)
    {
        name = (name ?? "").Trim();
        if (name.Length == 0) throw new OpException("客户端名不能为空");

        var clients = Load();
        if (clients.Any(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)))
            throw new OpException($"客户端 {name} 已经存在");

        var profile = new ClientProfile
        {
            Name = name,
            Token = NewToken(),
            Apps = (apps ?? Array.Empty<string>())
                .Select(a => a.Trim().ToLowerInvariant())
                .Where(a => a.Length > 0)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList(),
            Allow = string.IsNullOrWhiteSpace(allow) ? null : Tiers.Name(Tiers.Parse(allow)),
        };

        clients.Add(profile);
        Save(clients);
        return profile;
    }

    /// <summary>
    /// 换一个 token，身份名、应用白名单、授权上限都不动。旧 token 立刻失效——已经在跑的
    /// serve 会按新 token 查表（每次请求都重新 Load），所以不用重启。
    /// </summary>
    public static ClientProfile Rotate(string name)
    {
        var clients = Load();
        var profile = clients.FirstOrDefault(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase))
                      ?? throw new OpException($"没有叫 {name} 的客户端");
        profile.Token = NewToken();
        Save(clients);
        return profile;
    }

    /// <summary>把服务端 token 换成新的一枚，返回新值。已经在跑的 serve 手里还是旧的，要重跑。</summary>
    public static string RotateServerToken()
    {
        HtaPaths.Ensure();
        var token = Convert.ToBase64String(System.Security.Cryptography.RandomNumberGenerator.GetBytes(24))
            .Replace("+", "-").Replace("/", "_").TrimEnd('=');
        System.IO.File.WriteAllText(HtaPaths.TokenFile, token);
        return token;
    }

    public static bool Remove(string name)
    {
        var clients = Load();
        var before = clients.Count;
        clients.RemoveAll(c => string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase));
        if (clients.Count == before) return false;
        Save(clients);
        return true;
    }

    private static string NewToken()
    {
        var bytes = new byte[32];
        System.Security.Cryptography.RandomNumberGenerator.Fill(bytes);
        return Convert.ToHexString(bytes).ToLowerInvariant();
    }
}