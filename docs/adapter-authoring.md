# 写一个新的应用适配器：先选路，再动手

> 目标读者：要让 AI 给某个软件加 hta 支持的人，以及被指派写适配器的 AI。
> 一句话：**90% 的情况不需要写 C#**——先用内置 `uia` 适配器把任务写出来；只有当软件有对象模型、或必须读回结构化值时才写适配器。
> 本文只讲"怎么做、按什么验收"。字段级细节以代码为准：[`src/Hta.Core/Packs.cs`](../src/Hta.Core/Packs.cs)。

## 0. 开始之前必须读的文件

按顺序，一个都别跳：

| # | 文件 | 为什么 |
|---|---|---|
| 1 | [`AGENTS.md`](../AGENTS.md) | 工作规范：每改必测、必提交；用户没说写代码就先出方案 |
| 2 | [`docs/product-design.md`](product-design.md) | 五层模型 L0–L3、为什么"暴露对象模型 + 受控通用出口"而不是穷举 op |
| 3 | [`docs/app-packs.md`](app-packs.md) | 包长什么样、进程隔离、能力声明、strict、签名、§4.12 自描述、§4.13 能力覆盖 |
| 4 | [`src/Hta.Core/Packs.cs`](../src/Hta.Core/Packs.cs) | `IAppAdapter`（第 160 行）、`CapabilityPack`/`OpSpec` 的真正字段与校验 |
| 5 | [`docs/benchmarks.md`](benchmarks.md) §1 | 什么叫"做完"：基准要能在 Medium 跑、断言不许绑死界面位置 |
| 6 | [`docs/dev-setup.md`](dev-setup.md) | 本机构建/测试的唯一正确命令（必须用仓库内 `.tools\dotnet`） |

按路线再加：

- **UIA 路线**：[`docs/uia-adapter.md`](uia-adapter.md)（11 个 op、稳定 `ref`、窗口选择器、危险键）、[`docs/exec-scripts.md`](exec-scripts.md)（脚本/配方怎么写）、[`examples/bench-wide/331-uia-launch-type-read.json`](../examples/bench-wide/331-uia-launch-type-read.json)
- **COM 路线**：[`src/Hta.Word/WordAdapter.cs`](../src/Hta.Word/WordAdapter.cs) + [`src/Hta.Word/pack.json`](../src/Hta.Word/pack.json)（最小的 8 op 样板）、[`docs/excel-com.md`](excel-com.md)、[`docs/word-ppt-verify.md`](word-ppt-verify.md)
- **坑位**：[`docs/env-issues.md`](env-issues.md)（COM 起不来、会话隔离、Office 弹窗）

## 1. 选路：三个问题定路线

1. **能不能拿到对象句柄？**（COM 接口、CDP 连接、插件 API）能 → 走对象模型，读回值可靠；不能 → 只能走 UI。
2. **读回值能不能"不认屏幕"？**（单元格值、文档段落、进程输出）能 → 可自动化验收；不能（自绘画布、Unity 视口）→ 只能视觉兜底，验收要人看。
3. **要不要"人不在键盘前"也稳？** 要 → 别依赖前台焦点和坐标，优先对象模型/UIA 语义调用。

| 情况 | 路线 | 结论 |
|---|---|---|
| 有标准控件树（Win32/WPF/Qt/Electron 开了无障碍） | 内置 `uia` 适配器 + 任务 JSON | **不写代码** |
| 有 COM/对象模型（Office、Photoshop、AutoCAD、SolidWorks…） | 写一个 COM 适配器工程 | 写 `IAppAdapter`，8–25 个 op |
| 有私有协议/调试端口（浏览器、Electron、游戏引擎） | 写专有适配器 | 参考 [`src/Hta.Browser`](../src/Hta.Browser) |
| 纯自绘、无控件、无 API | 视觉兜底（L2） | 先别做；现有能力边界见 [`docs/app-packs.md`](app-packs.md) §4.13 |

## 2. 不写代码的路线：UIA 任务

`uia` 包自带 11 个 op，覆盖"拉起→找→点→打字→读→等→菜单→复制粘贴"：

`launch` / `tree` / `find` / `click` / `type` / `read` / `keys` / `menu` / `wait` / `copy` / `paste`

（每个 op 的参数与坑见 [`docs/uia-adapter.md`](uia-adapter.md) §1。）

任务就是一个 JSON 数组，每条 `{op,args,expect}`，`//` 可写注释：

```json
// 基准 331：拉起记事本 → 打字 → 读回
[
  { "op": "uia.launch", "args": { "exe": "notepad.exe", "wait": 10000 },
    "expect": { "data_contains": "\"reused\":false" } },

  { "op": "uia.type", "args": { "process": "notepad", "type": "Document",
      "text": "UIA-331：launch 拉起、type 写入、read 读回。", "verify": "visible", "verify_timeout": 3000 } },

  { "op": "uia.read", "args": { "process": "notepad", "type": "Document" },
    "expect": { "data_contains": "UIA-331" } }
]
```

- 放 `examples/bench-wide/3xx-<名字>.json`（3xx 段是 UIA/浏览器/PS 的加宽基准），跑：`.\scripts\bench-wide.ps1 331`。
- `expect` 只有四种：`file_exists`、`data_contains`、`data_matches`（正则）、`cell`（走适配器 `ProbeAsync`）。
- 一次跑完不关窗口：加 `--keep-open`；写完想手动确认：`.\scripts\hta.cmd run uia.tree --json`（不带选择器列桌面窗口，排障第一步）。
- **先探路再写任务**：`uia.tree depth=3` 看清控件类型与名字，再决定用 `name`/`type`/`automationId` 哪一个定位；`ref` 跨调用稳定，但界面重建会失效（会明确报错，不会瞎点）。

## 3. 写代码的路线：最小骨架

### 3.1 目录与工程

```
src\Hta.X\            ← X 是应用短名（小写），也是包 id
  Hta.X.csproj
  XAdapter.cs         ← 实现 IAppAdapter，必须有无参构造函数
  pack.json           ← 能力包（跟 dll 一起分发，AI 靠它知道有什么 op）
```

`Hta.X.csproj` 照抄 [`src/Hta.Word/Hta.Word.csproj`](../src/Hta.Word/Hta.Word.csproj)：

```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0-windows</TargetFramework>
    <BuiltInComInteropSupport>true</BuiltInComInteropSupport>   <!-- COM 路线才要 -->
  </PropertyGroup>
  <ItemGroup>
    <ProjectReference Include="..\Hta.Core\Hta.Core.csproj" />
  </ItemGroup>
  <ItemGroup>
    <EmbeddedResource Include="pack.json" LogicalName="Hta.X.pack.json" />
  </ItemGroup>
</Project>
```

### 3.2 适配器只实现 5 个成员

```csharp
public sealed class XAdapter : IAppAdapter        // 无参构造；DisposeAsync 清理 COM/连接
{
    public string Name => "x";                    // 与包 id 一致
    public CapabilityPack Pack { get; }           // 从嵌入资源读 pack.json（见 WordAdapter）
    public string Layer => "L0";                  // L0 对象模型 / L1 UIA / L2 视觉

    public Task<OpOutcome> ExecuteAsync(string op, Args args, CancellationToken ct) => op switch
    {
        "open" => Open(args),
        "read" => Read(args),
        _ => throw new OpException($"x 不认识 op：{op}"),   // 引擎已先按 Pack.Ops 拦过，这里兜底
    };

    public Task<object?> ProbeAsync(string kind, Args args, CancellationToken ct) =>
        kind == "cell" ? /* 给 expect cell 用 */ : throw new OpException($"x 不支持探测 {kind}");

    public Task<IReadOnlyList<string>> ListTargetsAsync(CancellationToken ct) => /* hta apps 用 */;
}
```

约定：

- 返回 `OpOutcome.Of(data, diff: "一句话说做了什么")`；`data` 用匿名对象/数组，键名直接给 AI 看。
- 失败一律 `throw new OpException("给人看的中文：发生了什么 + 怎么改")`，不要吞异常。
- 写操作（mutate/destructive）要幂等或可复查：`open` 已打开就附着、`write` 重跑结果一致。
- 宿主是常驻进程时，每个请求收尾挂在 `EndOfRun(keepOpen)` 上（只关自己拉起的，见 [`docs/app-packs.md`](app-packs.md) §4.5）。

### 3.3 注册：不改内核，改一张表

CLI **没有** `new WordAdapter(...)` 这样的硬编码——[`src/Hta.Core/AppFactory.cs`](../src/Hta.Core/Apps.cs) 从包目录的 `entry` dll 反射找第一个 `IAppAdapter` 实现并实例化。所以加应用只做两件事：

1. 新工程能编出 `Hta.X.dll` + `pack.json`；
2. 在 [`scripts/pack.ps1`](../scripts/pack.ps1) 的 `$apps` 表里加一行：

```powershell
@{ id = 'x'; name = 'X'; layer = 'L0'; dir = 'Hta.X'; entry = 'Hta.X.dll';
   version = '0.1.0'; desc = 'X COM adapter (N ops)'; caps = @('com','fs','process') }
```

这行决定生成出来的 `hta.app.json`（id/name/layer/version/entry/description/isolation/sandbox/pack/capabilities）。`scripts\pack.ps1` 会顺带把包签进 `artifacts\packs\*.htapkg`。

### 3.4 pack.json：AI 看的说明书

最小合法结构（完整字段见 [`src/Hta.Core/Packs.cs`](../src/Hta.Core/Packs.cs) 与 [`docs/app-packs.md`](app-packs.md) §4.12）：

```json
{
  "app": "x",
  "title": "X 应用",
  "transport": "com",
  "version": "*",
  "ops": {
    "open": {
      "tier": "mutate",
      "layer": "L0",
      "desc": "打开文档；create=true 时不存在则新建",
      "params": { "path": "文档路径（必填）", "create": "true=不存在则新建" },
      "example": "{\"op\":\"x.open\",\"args\":{\"path\":\"C:/tmp/a.x\",\"create\":true}}",
      "caps": ["com", "fs"],
      "paths": ["path"]
    }
  },
  "recipes": [ { "task": "新建并写一格", "ops": ["open", "write"] } ],
  "gotchas": ["先 calc 再 save，否则导出旧值"],
  "limits": ["不支持透视表缓存刷新"]
}
```

硬规则（有测试和运行时校验兜着）：

- `app` 必填、小写；op 名**不带包前缀**（写 `open`，不是 `x.open`；`recipes` 里带前缀会自动规范化）。
- `tier` ∈ `read|mutate|destructive`；`layer` ∈ `L0|L1|L2`；写错启动即报错。
- `caps` 只能是 `com/uia/clipboard/fs/net/process/input/screen`，且**最小化**：用到才写。
- 传路径的参数名进 `paths`（配合清单 `grants.fs` 做资源级授权，见 §4.10）。
- `recipes` 写"怎么组合"，`gotchas`/`limits` 写"别踩什么"——这是给 AI 的部分，别省。
- 包清单里没有的 op，引擎会直接拒（`X 没有 op：…。可用：…`），适配器根本收不到。

## 4. 验收：单测、基准、命令

### 4.1 单测（必写）

- **纯函数层**：能抽出来的解析/判定（键序、路径、错误码映射）单独成 `Hta.X.Spec` 工程，沙箱里可跑（参考 [`src/Hta.Uia.Spec`](../src/Hta.Uia.Spec)、[`src/Hta.Excel.Spec`](../src/Hta.Excel.Spec)）。
- **包规则**：`tests\Hta.Tests\Program.cs` 的 `PackRulesTests` 里加断言——`CapabilityPack.LoadFile(...)` 能过、op 数、每个 op 有 `desc`、文档与代码一致（例如"说明里写了 action=list，代码里必须真有 list 分支"）。
- 仓库断言 API：`Assert.True(bool, string)` / `Assert.False(bool, string)` **必须带 message**；比较 null 用 `Assert.Equal<object?>(null, …)`。

### 4.2 基准（必写）

- 每个 op 至少一条"成功 + 读回断言"，关键 op 再加一条失败路径（文件不存在、窗口没开、权限不足）。
- 断言**读回值**，不要绑死界面位置（反面教材：基准 22 曾写死 `H3`，Excel 默认布局一变就红）。
- 能重复跑：先删/覆盖产物；跑两遍结果一致。
- 放 `examples\bench-wide\`（或对应套件），用 `expect` 四种断言收口。

### 4.3 命令

```powershell
.\scripts\build.ps1                       # 构建（用仓库内 .tools\dotnet）
.\scripts\test.ps1                        # 全量单测
.\scripts\pack.ps1                        # 打所有包到 apps\ 与 artifacts\packs\
.\scripts\bench-wide.ps1 331,332          # 只跑指定基准
.\scripts\verify-all.ps1 -SkipBench       # 提交前一把过（构建+测试+验签+安装）
```

改完适配器**必须重新 `pack.ps1`**（或设 `HTA_APPS` 指向构建产物），否则基准跑的还是 `%HTA_HOME%\apps\<id>` 里的旧 dll——这是本项目最常见的"改了没生效"。

## 5. 五个坑（都真踩过）

1. **改了没生效**：基准读 `%HTA_HOME%\apps\<id>`（安装副本），不是 `src\...\bin`。`scripts\bench.ps1` 现在没设 `HTA_APPS` 时会指向构建产物，但你自己写的脚本未必。
2. **`pack.json` 与代码分叉**：清单里有的 op 代码没实现（调用报"不认识"），代码里有清单没写（引擎直接拒、AI 也看不见）。改一处必须改两处，并用包规则测试锁住。
3. **断言绑死布局**：见 4.2。
4. **`caps` 写宽**：多写一个 `input`/`screen` 就等于给了全局键鼠权限；`fs` 还要配 `paths`。按 op 最小化。
5. **只测成功路径**：失败文案也要中文、可执行（"先跑 `hta doctor` 看完整性"这种），并至少有一条用例覆盖。

## 6. 给 AI 的提示词模板

```text
在 <仓库路径> 里，给 <软件名> 做 hta 支持。

先只读不写，读这些文件后给我方案：
- AGENTS.md、docs/product-design.md、docs/app-packs.md、docs/adapter-authoring.md（本文）
- src/Hta.Core/Packs.cs（IAppAdapter 与 CapabilityPack/OpSpec）
- 参考实现：src/Hta.Word（COM 最小例）或 src/Hta.Uia + docs/uia-adapter.md（UIA 路线）

我要它能做：1) <…> 2) <…> 3) <…>

方案要回答：
- 走 UIA（不写代码）还是写新适配器？另一条为什么不够。
- op 清单：名字、tier、caps、参数、返回值。
- 每个 op 用什么**读回值**验收（不许认屏幕）。
- 单测几条、基准几条、跑什么命令。

我确认方案后再写代码。写完要求：构建 0 错、全量测试绿、新基准在 Medium 跑过、
更新 docs/report、按仓库规范提交。
```

## 7. 参考实现

| 包 | ops | 适合看什么 |
|---|---|---|
| [`Hta.Word`](../src/Hta.Word) | 8 | **最小 COM 适配器**：open/save/export/read + 模板 |
| [`Hta.Clipboard`](../src/Hta.Clipboard) | 2 | 最小非 COM 适配器 + `strict` 沙箱 |
| [`Hta.Excel`](../src/Hta.Excel) | 25 | 完整对象模型：区域、表、透视、错误值映射、受保护视图 |
| [`Hta.Uia`](../src/Hta.Uia) | 11 | 通用 UI 自动化 + 稳定 ref + 归属管理 |
| [`Hta.Browser`](../src/Hta.Browser) | 17 | 私有协议（CDP）与连接复用 |
| [`Hta.Photoshop`](../src/Hta.Photoshop) | 18 | COM + `eval`（destructive）这类逃生口怎么写 |

---

实现位置：`IAppAdapter`/`CapabilityPack`/`OpSpec` 在 [`src/Hta.Core/Packs.cs`](../src/Hta.Core/Packs.cs)；装配在 [`src/Hta.Core/AppFactory.cs`](../src/Hta.Core/Apps.cs) 与 [`scripts/pack.ps1`](../scripts/pack.ps1)；包校验在 [`src/Hta.Core/PackDocs.cs`](../src/Hta.Core/PackDocs.cs)；包安装/签名见 [`docs/commands/pack.md`](commands/pack.md)。
