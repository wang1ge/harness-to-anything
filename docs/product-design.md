# HTA 产品设计文档

> harness-to-anything · 让 AI harness 廉价、可靠地操控桌面应用
>
> 版本 v0.1（方向稿）｜ 2026-12-07 ｜ 状态：待评审

---

## 1. 一句话定位

**HTA 是桌面应用的语义驱动层。**

给 AI harness 一个统一、廉价、可发现、可验证的桌面操作接口。类比：编辑器有 LSP，浏览器有 CDP，数据库有 ODBC——桌面应用一直没有这样一层，HTA 来做它。

不是"又一个 computer-use 遥控器"，而是 computer-use **失败前**应该走的那条快车道。

---

## 2. 要解决的问题

AI 助手（Claude Code、Cursor、Codex 这类编码 agent）今天要操作桌面软件，只有两条路，都不好走：

| 现有方案 | 便宜 | 可靠 | 模型友好 | 可扩展 |
|---|---|---|---|---|
| 视觉 computer-use（截图 + 坐标） | ❌ 贵（10 步任务 20k–30k token） | ❌ 抖动大 | ✅ | ✅ 天生通用 |
| RPA（Power Automate / UiPath / 影刀） | ✅ | ✅ | ❌ 要人拖流程 | 🟡 生态封闭 |
| 裸 UIA / 无障碍树 | 🟡 | 🟡 树大易碎 | 🟡 树会爆炸 | 🟡 |
| 单应用原生 API（COM / CDP / CLI） | ✅✅ | ✅✅ | ❌ 各说各话 | ❌ 每个都要重写 |

真正的痛点不是"点不动"，是三个：

1. **不知道该干什么**——模型面对一个陌生应用，只能靠看屏幕猜。
2. **每步都要看一眼**——观察成本主导了 token 账单。
3. **每步都要想一遍**——轮数主导了推理成本和时延。

HTA 的答案：**结构化返回替代像素观察，批量执行替代逐步试错，能力清单替代盲目探索。**

---

## 3. 设计原则

1. **语义优先，逐层降级。** 能用原生 API 绝不用无障碍树，能用无障碍树绝不用截图。每次返回都标明用了哪一层、边界在哪。
2. **粒度为"程序"，不是"动作"。** 一次调用完成一组操作，不追求单动作极致快。
3. **扩展靠数据，不靠代码。** 新增一个应用 = 写一份能力包，不重编译、不发版、不碰 harness。
4. **动作自带验证。** 每个操作可声明期望结果，由内核校验，不指望模型回看确认。
5. **诚实降级。** 做不到的要明说，不能假装能做然后静默失败。
6. **"导出/打印/另存"不当成宿主应用的事。** 这类功能最容易被加载项、插件、登录墙劫持（实测：Foxit 加载项会接管 Excel 的 `ExportAsFixedFormat`，弹一个对话框然后让 COM 调用永不返回）。凡是产出另一种格式，一律走独立的通用渲染通道（如 LibreOffice 无头），不经过宿主进程的打印管线。

---

## 4. 总体架构

```
   AI 助手（Claude Code / Cursor / Codex / ...）
                         │
        ┌────────────────┼────────────────┐
        │ CLI（主推）     │ MCP（2 工具）  │ HTTP / OpenAPI
        └────────────────┼────────────────┘
                 接入薄壳层（零业务逻辑）
                         │
┌────────────────────────▼─────────────────────────┐
│ 内核 daemon（localhost only，单机常驻）            │
│  ops 执行器 · 能力包注册表 · 快照/ref 表            │
│  expect 校验 · 审计日志 · 确认分级 · 成本计量       │
└────────────────────────┬─────────────────────────┘
                         │
        ┌────────────────┼────────────────┐
        ▼                ▼                ▼
   L0 语义 API      L1 无障碍树       L2 视觉（默认关闭）
   Office COM       UIA / IA2        截图 + OCR + 坐标
   Chromium CDP     通用兜底
   命令行工具链
```

三层底座的定位：

| 层 | 机制 | 覆盖 | 单动作成本 | 稳定性 |
|---|---|---|---|---|
| **L0** | COM、CDP、CLI 工具链、应用内脚本 | 高频专业软件 | 极低 | 极高 |
| **L1** | UIA / IA2 / MSAA | 绝大多数 Win32 / WPF / Qt 应用 | 中 | 中 |
| **L2** | 截图 + OCR + 坐标 | 画布、游戏引擎、WebGL | 高 | 低 |

**必须写进实现的禁用清单**：Excel 网格、Chrome 页面 DOM 的 UIA 树是数万节点级别，遍历会直接卡死。这两个强制走 L0，L1 对它们是毒药。

---

## 5. MVP 范围

### 5.1 模块清单

| # | 模块 | 内容 | 优先级 |
|---|---|---|---|
| A | **运行时与接入** | 单机常驻 daemon、localhost + Bearer token、CLI / MCP / HTTP 三种壳、attach 与 launch-isolated 两种会话模式、审计日志 | P0 |
| B | **发现与能力协商** | `apps` / `help` / `doctor` 三条查询：有哪些应用在跑、能对它们做什么、环境是否健康 | P0 |
| C | **Office 适配器** | Excel / Word / PowerPoint 的 COM 适配（**现状**：Excel **20 op**、Word 8 op、PPT 8 op 均已实现，同一套 `hta run` 协议；Excel 已用 12 个 datacamp 业务项目验收） | P0 |
| D | **浏览器适配器** | Edge / Chrome 的 CDP 适配，隔离 profile 默认，快照 + 稳定 ref | P0 |
| E | **通用 UIA 适配器** | 剪枝快照、稳定 ref、后台 Invoke 优先、wait/expect、窗口管理（**现状**：11 op `tree / find / click / type / read / keys / menu / wait / chat / copy / paste` 已实现，另有剪贴板通道 `clipboard.read / write`；稳定 ref 已落地——`uia.tree` / `uia.find` 输出带 `r`，其余 op 可直接用 `ref=` 定位；覆盖率实测：记事本 41 节点 / 命名 71%、资源管理器 140 / 100%、**Edge 仅 8 节点**——Chromium 默认不暴露完整树；`focused` 选择器与窗口管理、ref 缓存仍未做） | P0 |
| F | **动作与验证** | ops 批量执行器、expect 后置校验、失败重试、快照 diff | P0 |
| G | **安全与信任** | 三级确认、默认不抢焦点、敏感信息脱敏、dry-run、panic 热键 | P0 |
| H | **视觉兜底** | 截图 + 坐标点击，**默认关闭**，需显式开启 | P1 |
| I | **评测基准** | 30 任务 × 三基线跑分，产出成本-成功率曲线 | P0 |
| J | **能力包工具链** | 录制一次 → 生成能力包草稿 → 人工确认（**现状**：分发侧先落 MVP——`.htapkg` = 适配器 dll + `hta.app.json`，`hta pack install/list/remove` 装到 `%LOCALAPPDATA%\hta\apps`，每包独立 `AssemblyLoadContext`；六个包共 71 op（Excel 25） 已验证装卸。录制、版本索引、签名仍未做，见 `docs/app-packs.md`） | P2（v1.1） |

### 5.2 三个适配器

| 适配器 | 技术 | 首版 op 集 | 角色 |
|---|---|---|---|
| **Office** | COM | Excel（25 op）：open / info / read / write / sort / sheet / calc / format / condformat / chart / width / freeze / pivot / filter / dedupe / name / validation / merge / comment / hyperlink / picture / print / save / export_pdf<br>Word（8 op）：新建、插入、查找替换、样式、导出<br>PPT（8 op）：增删页、填占位符、导出 | **证明题**：证明语义远胜视觉 |
| **浏览器** | CDP | 隔离 profile 启动、页面快照、click / fill / navigate、上传下载、标签管理、JS eval（可禁用） | **高频题**：覆盖绝大多数上网办事场景 |
| **通用 UIA** | UIA3 | 剪枝快照（默认 ≤300 节点）、后台 Invoke / SetValue、稳定 ref（12 位十六进制，界面重绘/换文件后仍然指向同一控件）、`keys` 组合键、`menu` 菜单路径、`wait` 条件轮询（exists / gone / enabled / disabled / text / value）。**已实测**：Win32/WinUI 应用（记事本、资源管理器）命名率 70–100%；**Chromium（Edge/Chrome）默认只给 8 个顶层节点**，要么加 `--force-renderer-accessibility`，要么等 M3 的 CDP | **可扩展性证明题**：接住 Keil、VS、Android Studio、嘉立创EDA、Unity 外壳 |

### 5.3 明确不做

范围栅栏，防止范围爆炸：

- ❌ 跨平台（先 Windows 10/11 x64）
- ❌ 画布内部像素操作（Unity 场景视图、PS 画布、EDA 原理图 / PCB、WebGL）
- ❌ Adobe / Unity / Keil / VS / Android Studio 的专用深度适配器（首版走通用 UIA + CLI，v2 按实测需求再加）
- ❌ 运行时自主探索（让 AI 自己摸索怎么操作 Keil）——失败率高且贵
- ❌ 无人值守 / 定时任务 / 云端多用户
- ❌ 给每个 harness 写专用插件
- ❌ 以 OCR / 视觉为主路径
- ❌ 自绘窗口（微信 4.x / Qt 一类）的文本读回：全选复制、OCR、AI 视觉、右键复制逐条验否，只做键盘写入与发送（2026-12-12 定，见 `docs/uia-adapter.md` §7.1）
- ❌ 完整录制回放产品化、团队权限后台

### 5.4 接其他软件的顺序（2026-12-12 定）

1. **CLI 优先**：目标软件有命令行/脚本接口（Keil 的 `UV4`、VS 的 `devenv`、Git、ffmpeg、各类 tools）就直接调 CLI——最稳、可脚本化、不依赖界面状态。
2. **其次 skill**：没有稳定 CLI 的，写「应用专用 skill + 现有 op（UIA / 剪贴板 / COM）」的操作配方，像人一样看界面、按键。
3. **实在不行走 MCP**：只有对方自己提供 MCP 服务时才接；不把「通用操控」硬塞进 MCP。

### 5.5 应用进程的复用开关（2026-12-12）

默认行为是「用完就收」：`run` / `call` 跑完、`serve` / `mcp serve` 退出时，回收本次由 HTA 拉起的 Excel / Chrome。加 `--keep-open` 则保留这些进程，下次调用自动 attach 复用（进程由用户自己关）。守护进程常驻期间本来就一直复用，开关只管退出时收不收拾。

实现上开关要传两跳：宿主把 `HTA_KEEP_OPEN=1` 写进环境变量，`--app-host` 子进程读到后跳过收尾时的 `DisposeAsync`（否则 CLI 自己不复用，子进程退出时照样把 Excel Quit 掉）。端到端回归用 `scripts\test-keep-open.ps1`（需在 Medium 终端跑，Low 会话驱动不了 Office），它依次验证：保留、复用同一 PID、不带开关 attach 不动别人的实例、默认收尾退出。

---

## 6. 接口设计

### 6.1 接入形态

**核心结论：协议选择只影响约 10% 成本，交互粒度影响 90%。** 所以三种壳共用同一个内核。

| 形态 | schema 成本 | 适用 | 定位 |
|---|---|---|---|
| **CLI（`hta`）** | **0**（复用 harness 已有 shell 工具） | 有 bash/shell 的 harness | **主推** |
| **MCP** | <200 token（恒定 2 个工具） | 无 shell、只有工具调用的 harness | 主推 |
| **HTTP / OpenAPI** | 0（复用通用 fetch 工具） | 只支持通用 HTTP 的环境 | 兜底 |

CLI 的状态问题（每次进程重启）由架构解决：`hta` 是**瘦客户端**，只负责收参数、连本地 socket、打 stdout；快照游标、ref 表、会话全部活在 daemon 里。

MCP 侧固定 **2 个工具**，永不随应用数量增长：

- `hta_run(ops, opts)` — 唯一执行入口
- `hta_help(topic)` — 按需发现：`apps` / `excel` / `browser` / `uia`

工具面恒定 → harness 的 prompt cache 永远不失效。

### 6.2 ops 批量协议

不发明 DSL。**发明语法会让模型在语法上错，一次语法错误就白烧一轮。** 直接收 JSON 操作数组：

```json
{
  "ops": [
    {"op": "excel.read_range", "args": {"sheet": "Sheet1", "range": "A1:C10"}},
    {"op": "excel.sort",       "args": {"range": "A1:C10", "key": "B", "desc": true}},
    {"op": "excel.write_cell", "args": {"cell": "D1", "value": "=SUM(B2:B10)"},
     "expect": {"cell": "D1", "matches": "^[0-9.]+$"}},
    {"op": "excel.export_pdf", "args": {"path": "out.pdf"}}
  ],
  "opts": {"dry_run": false, "continue_on_error": true, "format": "compact"}
}
```

返回：

```json
{
  "ok": true,
  "results": [
    {"i": 0, "rows": 10},
    {"i": 1, "changed": 3},
    {"i": 2, "value": 4210, "expect": "pass"},
    {"i": 3, "bytes": 18234}
  ],
  "diff": "D1 由空变为 4210；A2:C10 顺序变更",
  "cost": {"ops": 4, "ms": 820, "layer": "L0", "est_tokens": 210}
}
```

三条约定：

1. **每个 op 独立返回状态**，一个失败不中断整批（除非 `continue_on_error: false`）。
2. **写操作幂等**，重放安全。已实现：op 上带 `idempotencyKey`，同 key + 同参数重放直接返回第一次的结果（结果里 `replayed: true`），同 key 换参数报错；只用成功结果落账，保留 7 天。见 `docs/idempotency.md`。
3. **大结果落盘给句柄**，不塞进上下文。

### 6.3 能力包

扩展性的全部来源。加一个应用 = 写一份 YAML。

```yaml
app: excel
match: { process: EXCEL.EXE, class: XLMAIN }
transport: com
version: ">=16.0"

ops:
  read_range:
    params: { sheet: str, range: str }
    impl: { com: "Range.Value2" }
    returns: matrix
    cost: cheap

  sort:
    params: { range: str, key: str, desc: bool }
    impl: { com: "Range.Sort" }
    # 每个 op 可声明默认后置校验
    expect: { range_changed: "${range}" }
```

对纯 UIA 的应用，能力包写"选择器 + 期望状态 + 降级链"的配方：

```yaml
app: keil
match: { process: UV4.EXE }
transport: uia
ops:
  build:
    impl:
      - { cli: "UV4.exe -b ${project} -o build.log" }   # 优先走命令行
      - { uia: { menu: ["Project", "Build Target"] } }  # 降级走菜单
    expect: { file_contains: { path: build.log, text: "0 Error(s)" } }
```

---

### 6.4 能力覆盖与自描述（2026-12-10）

**包是给 AI 的说明书，不只是适配器**。装完一个包，AI 要能自己回答三个问题：这个软件能做什么（op + 参数 + 示例）、什么场景怎么组合（recipe）、哪里做不到（limits / gotchas）。落地形态见 `docs/app-packs.md` §4.12：

- `pack.json` 增 `recipes`（任务 → op 序列 + 注意点）、`gotchas`（坑与前置条件）、`limits`（能力边界），`hta apps --json` 一并输出，`pack list` / `pack install` 打印摘要；配方引用不存在的 op 会让解析直接失败（`src/Hta.Core/PackDocs.cs`）。
- 单步动作之外的知识**放在包里**而不是 `docs/`：包随安装走、版本可跟踪，文档会漂。

**覆盖策略：不穷举 op**。以 Excel 为例，对象模型有几千个成员，逐条封装写不完也维护不动：

| 层 | 手段 | 作用 |
| --- | --- | --- |
| L0 | 数据接口（clipboard / csv / 文件） | 快、稳、不依赖 UI |
| L1 | UIA 语义（`uia.*`） | 任何 GUI 都能动，包括没有 API 的软件 |
| L2 | COM 对象模型 | 精确、可读回、不依赖焦点 |

在 L2 上分四步扩面，而不是无限加 op：

1. **对象模型目录**（**① 已完成，2026-12-10**）：反射类型库导出 4.9 MB `object-model.json`，剪枝成 **594 KB**（673 类型 / 10 134 成员，含 282 个枚举 / 2 328 个常量）随包分发，配 84 键 / 180 词条中文别名表与 `hta discover <app> <关键词>` 检索——这是字典，不是 op 清单。类型库本身**没有中文名也没有成员说明**，所以检索层靠人工别名表补（`docs/excel-object-model-probe.md`、`docs/excel-discover.md`）。
2. **受控通用出口**（**② 已完成，2026-12-10**）：`excel.com`——`steps` 逐级取成员（≤12 级），末尾 `call` 或 `set`；`caps:["com"]`、`tier:mutate`、`layer=L2`，拒绝 `Run`/`Evaluate`/`SendKeys`/`Quit`/`OnTime` 等，走 `grants` 与 `audit`，参数只收 JSON 标量与数组（`docs/excel-com.md`）。
3. **高频路径升格**：真实任务里反复出现的组合 → 专用 op / recipe（要快、要 `diff`、要测试钉死）。
4. **任务基准驱动**：20–30 条真实任务的跑通率就是覆盖率指标；失败即补 op / recipe / 文档。

通用出口的代价要在设计上认账：它等于把目标软件的**全部**能力交给 AI（宏、外部数据连接、DDE），所以只能挂在声明了 `com` 能力的包上、受 `grants` 约束、每次调用进 `audit`；`eval` 类能力默认关闭。

---

## 7. 成本模型

"便宜"来自三笔账，不是一个协议：

| 成本项 | 现状 | HTA 对策 |
|---|---|---|
| ① 工具 schema 常驻 | 多工具时占用上下文 | 恒定 2 工具，prompt cache 常命中 |
| ② 观察 payload | 每步一张截图或一棵大树 | 结构化返回 + diff + 字段投影 + 落盘句柄 |
| ③ **轮数 × 推理** | 10 步 = 10 轮完整推理 | **批量 ops + expect 就近校验**，压到 1–2 轮 |

关键判断：**能把"再看一次"变成"一次就验完"，比换协议重要一个数量级。**

### 目标数字

| 指标 | 目标 |
|---|---|
| 30 任务首试成功率 | ≥ 85% |
| 单任务中位 token | ≤ 3k（截图基线 20k–30k，即 ≥10× 便宜） |
| p50 端到端时延 | ≤ 3s |
| 未经确认的破坏性操作 | **0**（硬指标） |

---

## 8. 安全与信任

这是能碰 Office 文档和 IDE 的前提。

- **三级确认**：`read` / `mutate` / `destructive`。删文件、覆盖未保存文档、发消息、提交代码，一律人工确认。
- **默认不抢焦点**：优先后台 UIA Invoke / SetValue，抢焦点必须显式申请并记录。
- **脱敏**：密码框、Token、证件号在快照中自动遮蔽。
- **dry-run**：只描述将要做什么，不执行。
- **panic 热键**：一键断连 + 中止在途长任务。
- **审计日志**：JSONL，记录动作、前后 diff、耗时、层级、token 估算，可回放。
- **接入隔离**：只监听 `127.0.0.1`，Bearer token 鉴权，无外联。

### 8.1 进程完整性与权限边界（2026-12-08 实测后定）

Windows 的完整性级别（Integrity Level）把"谁能操纵谁"变成了硬约束，产品必须顺着它设计：

- **铁律：AI harness 的完整性级别 ≥ HTA ≥ 被操纵的应用。**
  低完整性进程不能向高完整性进程发窗口消息、不能跨进程取 COM 对象（UIPI）；反过来高完整性进程也点不到低完整性窗口。
- **HTA 固定在 Medium（普通用户）**：
  - 低于 Medium（Low，沙箱里的 AI 工具进程常见）：拉起的 Excel 被降权，写不了自己的临时目录，启动要几十秒到几分钟——这是实测过的。
  - 高于 Medium（管理员）：Medium 的 harness 够不着它（UIPI），而且 Office 在管理员令牌下本身会坏。
- **不要管理员**。只有安装器、Windows 服务、驱动才需要；适配器层不需要。
- **沙箱 harness 需要 broker**：harness 以 Low 运行、拉不起 Medium 的 HTA 时，让 HTA 在沙箱外常驻（`hta serve`），AI 通过 `127.0.0.1` + token 调用。回环 TCP 不受完整性级别限制，是唯一可靠的中转通道。**M1 已实现**：`hta serve --http`，`POST /rpc` + `X-HTA-Token`，服务端 `--allow` 为 consent 上限，见 `docs/http-broker.md`。**按调用方分身份已实现**：`hta client add <名字> --apps excel --allow read` 写 `%HTA_HOME%\clients.json`，token 即身份，应用白名单与授权上限都由 profile 决定（请求体自填白名单无效）；待补的是签名调用方（防 token 被同用户进程读走）。
- **"只给 harness 针对 HTA 的权限"在 OS 层做不到**（完整性按进程、AppContainer capability 按资源）。
  真正的作用域放在 **HTA 的 op 词表**上：按应用 allowlist + `--allow-write` 能力位 + token + 审计。
  harness 侧的"命令 allowlist"是策略提示，不是安全边界。

### 8.2 按包隔离与授权（2026-12-09 ～ 12-10 落地）

"一个应用 = 一个包"之后，权限作用域自然落到**包**上。现在有三档隔离 + 两级授权：

| 档 | 机制 | 谁能用 | 代价 |
|---|---|---|---|
| `inproc` | 宿主进程内直接加载（调试） | 开发 | 崩溃连坐 |
| `process` | 每包一个 `hta --app-host` 工作进程（一行 JSON 走 stdin/stdout，崩溃自动重启） | **默认** | 一个进程的内存开销 |
| `strict` | 上述 + Low 完整性令牌（去特权）+ Job Object（KILL_ON_JOB_CLOSE / 512 MB / 4 进程） | 敏感包（clipboard 已启用） | Low 下 Office 起不来 |
| `user` | 独立本地账户 + SYSTEM 计划任务守护 + 文件队列（需管理员一次授权） | **可选高级模式** | 每 op 一进程、无交互桌面，只适合文件/CLI 类 |

- **能力授权**（`capabilities`）：`com/uia/clipboard/fs/net/process/input/screen` 固定词表，按 **op** 声明 `caps`，宿主与工作进程各查一次；清单没声明的能力一律拒绝。
- **资源授权**（`grants`）：`fs` 目录白名单 + `net` 地址白名单，在**启动适配器之前**校验参数级路径；`C:\work` 放行 `C:\work\a.xlsx`、不放行 `C:\work-evil\a.xlsx`。边界诚实说明：这是按声明参数的白名单，拦不住适配器内部自己拼的路径。
- **升级即扩权**：放宽 `sandbox` 档、新增能力、新增目录都要 `--allow-sandbox-change` 才装得进去。
- **隔离的上限（实测结论）**：`strict` 是"降低爆炸半径"，不是安全边界；AppContainer 对 Office 不可行（建 profile 需管理员、Excel 在 Low 下初始化不完）；独立用户能给出真 SID 边界，但**只对文件/CLI 类能力成立**——GUI 进程在隔离账户下稳定 `0xC0000142`（notepad/charmap 都复现，控制台程序正常），要救只能给隔离账户一个 Winlogon/RDP 交互会话，代价是剪贴板与 UIA 全废。详见 `docs/appcontainer-probe.md`、`docs/user-isolation-probe.md`、`docs/user-isolation-session.md`。

---

## 9. 评测基准

MVP 的验收标准，不是附属品。

- **任务集**：30 个任务，覆盖 Word / Excel / PPT / 浏览器 / 一个 IDE / 一个 EDA 或 Unity 外壳
- **三基线对比**：纯截图 computer-use ｜ 裸 UIA ｜ HTA
- **产出**：成本-成功率曲线（横轴 token，纵轴成功率）

这张图既是内部验收线，也是将来对外最有力的材料。

**现有 138 条**：`examples/benchmarks/` 138 条真实任务（Excel 19 / Word 20 / PPT 20 / 剪贴板 9 / UIA 21 / 浏览器 20 / Photoshop 20 / 宏 2 / 跨应用编排 5 / 其他 2）+ 加宽套件 62 条（Excel 32 + 每包 30），`scripts/bench.ps1` 运行器一轮 **138/138、294–331 秒、90 k token**（数字与判读见 `docs/benchmarks.md`）。

**三基线对比（2026-12-15 已完成）**：见 [eval-three-baselines.md](eval-three-baselines.md) 与 [eval-cost-success.svg](eval-cost-success.svg)。24 条同任务集下 HTA **24/24、792 token/条**；裸 UIA 只能覆盖标准 Edit 控件（记事本 287 token/条，浏览器 / Excel 网格 / Word 文档体均不可达）；纯截图代理 **4/6 成功、9 301 token/条**。**纯截图比 HTA 贵 11.7×**，对外口径的「≥10× 便宜」达标。任务集尚未覆盖 IDE / EDA（本机没装），属已知缺口。

---

## 10. 里程碑

单人开发，预计 4–6 周。

| 阶段 | 内容 | 工期 | 交付判据 |
|---|---|---|---|
| **M0 骨架 + 基准** | daemon、CLI / MCP 壳、审计日志、`apps` / `help` / `doctor`、30 任务基准跑通（适配器可空） | 3–5 天 | 跑出第一版"空适配器"基线 |
| **M1 Office COM** | Excel / Word / PPT 各 8–10 op + expect 校验 | 5–8 天 | Office 类任务成功率 ≥90% |
| **M2 浏览器 CDP** | 隔离 profile、快照 + 稳定 ref、点击 / 填表 / 导航 / 上传下载 / 多标签 | 5–8 天 | 浏览器类任务 ≥85%，单任务 ≤2k token |
| **M3 通用 UIA** | 剪枝快照、ref 稳定化、后台 Invoke 优先、wait / expect、窗口管理 | 5–8 天 | Keil / VS / 嘉立创EDA 各完成 2 个端到端任务 |
| **M4 安全与打包** | 三级确认、脱敏、panic、dry-run、安装器、签名 | 3–5 天 | 破坏性操作 0 次越权 |
| **M5 跑分与演示** | 三基线对比、曲线图、3 个对外 demo | 3–5 天 | 拿到"≥10× 便宜"的实测数字 |

**最省钱的停顿点**：M0 的跑分如果显示语义路径优势不明显（<5×），在 M1 之前停下来重新想定位。

**进度（2026-12-09）**：M0 / M1 完成；**M1 的 Office 三件套全部打通**——Excel **20 op**（datacamp 12 个业务项目端到端跑通，
单项目 24–109 op、稳态 0.7–5 s、verify 全绿）、Word 8 op（6.5 s / 446 token）、PowerPoint 8 op（4.3 s / 648 token），全部 Medium 实测全绿。
**通用 UIA 已落地 11 op**（tree / find / click / type / read / keys / menu / wait / chat / copy / paste + 稳定 ref + 强制前台 + 验收夹具），另有剪贴板 2 op（`clipboard.read / write`）；
并完成微信 4.x 自绘窗探针（Qt 树只有 8 个节点，靠「切前台 + 键盘输入」完成真实发消息）。
**M4 的打包硬化已完成大半（2026-12-10）**：`.htapkg` 应用包 + `hta pack install/list/remove` + `scripts\pack.ps1`（六个包共 71 op（Excel 25））、每包独立工作进程、ECDSA P-256 包签名与安装强制验签、`strict` Low-IL 沙箱（clipboard 已启用）、op 级能力授权、资源级（目录/地址）授权全部实测通过；`user` 独立账户隔离作为**可选高级模式**提供（边界见 §8.2），211 项测试全绿。
**M2 浏览器 CDP、M5 跑分仍未开始**；安装器、自启、密钥吊销、在线索引与更新还没有排期。

**2026-12-10 晚补记（与"分包"目标对齐）**：分包的验收标准不只是"能装"，而是"装完 AI 就知道能干什么、并且真能干"。前者已由签名 / 隔离 / `pack install` 成立；后者的两条待办进了里程碑：

- **K 包自描述**（1.5–2 小时）：`pack.json` 加 `recipes` / `gotchas` / `limits`，`hta apps --json` 一并输出（§6.4）。
- **E2 Excel 能力面**（探针 1 小时，落地 3–5 天）：对象模型目录 + `hta discover` + 受控 `excel.com` 通用出口 + 任务基准，替代"一个功能一个 op"的穷举路线（§6.4）。
- **已完成（同日 22:05 / 22:30）**：K 全部；E2 的①②③④——`object-model.json` 剪枝成 594 KB（673 类型 / 10 134 成员）、180 词条中文别名、枚举常量带值（`XlChartType.xlColumnClustered = 51`）、`hta discover excel <词>`、受控通用出口 `excel.com`（8 op 实测 3 917 ms，拒绝名单生效）。剩每包 20–30 条任务基准。

评测基准（§9）同时从"30 个任务"细化为"**每包 20–30 条真实任务，跑通率即覆盖率**"；Excel 的首批基准直接取 datacamp 12 个项目 + 10 条新业务任务。

---

## 11. 主要风险与证伪方式

| # | 风险 | 为什么致命 | 证伪实验 | 失败后 |
|---|---|---|---|---|
| 1 | 后台不抢焦点操作不稳 | 这是相对 computer-use 的核心体验差异 | 10 个应用 × 5 个动作，前台/后台对比 | 若 <70%，改口径为"抢焦点但快"，价值主张重写 |
| 2 | 省不到 token | 若只便宜 2–3 倍，产品没存在必要 | 30 任务三基线跑分 | 若 <5×，重定位为"可靠 + 快" |
| 3 | 版本漂移 | 应用一升级，选择器全废，维护失控 | 人为改窗口标题 / 挪控件，测自愈率 | 必须上健康度监控 + 模糊重解析 |
| 4 | COM 撞用户会话 | Excel 里的未保存表、宏警告、受保护视图，一动就毁数据 | 构造 dirty / 只读 / 受保护三种场景 | attach 前查 dirty 默认拒写，`--force` 加确认 |
| 5 | CDP 合规 | attach 用户 profile 能看到全部 cookie 和标签页 | 设计评审 + 隔离 profile 实测 | 默认隔离 profile，attach 需显式授权 + 域名白名单 |

两个工程细节提前埋进设计：

- **中文输入**：`SendInput` 打中文会触发候选框，优先走 `ValuePattern` 或"剪贴板粘贴 + 恢复"。
- **多显示器 DPI**：视觉兜底首版只支持主屏。

---

## 12. 开放问题

1. **第一个必须能用的真实场景是哪一个？** 单片机开发 / 报表 / 上网填表——MVP 的适配器深度应该围绕它分配，而不是平均分配。
2. Adobe / Unity / Keil 的专用适配器什么时候做，取决于 M1–M3 之后各应用的实际失败率。
3. 分发形态与授权模式（开源核心 + 能力包市场？纯商业？）——建议 M5 之后再定。
4. 是否需要"能力包市场"作为长期壁垒——先不做，但能力包格式要从第一天就设计成可分发的。

---

## 附：术语

| 术语 | 含义 |
|---|---|
| **harness** | 承载 AI 的客户端软件，提供工具调用、上下文管理等能力 |
| **能力包（capability pack）** | 描述某个应用能做什么、怎么做、怎么验证的声明式文件 |
| **op** | 一次原子操作，能力包中定义，ops 批量协议中的元素 |
| **L0 / L1 / L2** | 语义 API 层 / 无障碍树层 / 视觉层 |
| **稳定 ref** | 跨重绘仍然有效的元素标识（由 AutomationId + Name + ControlType + 祖先链哈希得到） |
| **expect** | 动作的后置条件断言，由内核校验 |