using System;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;

namespace Hta.Core;

/// <summary>
/// 宏（exec.script）：把「按顺序跑一串 op、后一步引用前一步结果」封装成一条调用。
/// 真正的展开与变量替换在 <see cref="OpEngine"/> 里做——它要能看到每一步的结果；
/// 这个适配器只负责让 apps/help 里有个能查的条目，直接执行会明确报错。
/// </summary>
public sealed class ScriptAdapter : IAppAdapter
{
    private const string PackJson = """
    {
      "app": "exec",
      "title": "宏 / 脚本",
      "transport": "uia",
      "ops": {
        "script": {
          "tier": "mutate",
          "layer": "L0",
          "desc": "按顺序跑一串 op；steps[i].args 里可用 ${id.字段} / ${id.rows[0][1]} 引用前面步骤的 data",
          "params": {
            "steps": "步骤数组：[{id?:\"名字\", op:\"excel.open\", args:{...}, continueOnError?:true}, ...]",
            "onError": "失败策略：stop（默认，出错即停）| continue（跳过错误步接着跑，结果里 failed/ok 如实标）",
            "note": "说明（可选，写进审计）"
          },
          "example": "{\"onError\":\"stop\",\"steps\":[{\"id\":\"o\",\"op\":\"excel.open\",\"args\":{\"path\":\"C:\\\\work\\\\a.xlsx\"}},{\"op\":\"excel.read\",\"args\":{\"range\":\"A1:B2\"}}]}"
        }
      },
      "gotchas": ["宏的每一步都是普通 op：授权按每步自己的档位逐条检查", "某步失败默认就此停住；要跳过错误步用 onError=continue 或单步 continueOnError:true，最后看 failed/ok", "嵌套宏最多 3 层，内层变量只在内层可见（不串到外层）"],
      "limits": ["变量只能引用本宏内前面步骤的结果，不能引用别的请求", "不支持循环/条件分支：要重复就展开写 steps，要不跑就拆成两批"]
    }
    """;

    public string Name => "exec";
    public string Layer => "L0";
    public CapabilityPack Pack { get; } = CapabilityPack.Parse(PackJson);

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct) =>
        throw new OpException("exec.script 由引擎展开执行，不能直接调适配器");

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        throw new OpException("exec 不是真实应用，没有可探测对象");

    public Task<System.Collections.Generic.IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) =>
        Task.FromResult<System.Collections.Generic.IReadOnlyList<string>>(Array.Empty<string>());

    public void Prewarm() { }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;
}
