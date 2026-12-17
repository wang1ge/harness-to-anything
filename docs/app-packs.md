# 应用包（.htapkg）：按需安装适配器

> 2026-12-09 落地的最小可用版本（MVP）。目标是响应「我需要 Excel 就只下 Excel 包」：
> hta 核心与各应用适配器解耦，适配器以独立 dll + 清单的形式分发，运行时按目录发现、按包加载。

## 1. 包长什么样

一个 `.htapkg` 就是标准 zip（改后缀），解开后是：

```
hta.app.json      # 清单
Hta.Excel.dll     # 适配器本体（entry）
…其余依赖 dll…     # 适配器自己的依赖，不含 Hta.Core.dll（宿主提供）
```

清单字段（`src/Hta.Core/Apps.cs` 的 `AppManifest`）：

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `id` | ✅ | 包 id，只允许字母、数字、`-`、`_`，同时是安装目录名 |
| `name` | | 展示名 |
| `layer` | | `L0` / `L1` / `L2`，仅展示用（真实层次以适配器为准） |
| `version` | | 语义化版本，默认 `0.0.0` |
| `minCore` | | 预留：要求的最小内核版本，目前不校验 |
| `entry` | ✅ | 入口 dll 文件名，相对包目录 |
| `assets` | | 预留：包内附带的数据文件 |
| `description` | | 一句话说明 |
| `isolation` | | `process`（默认，每包一个宿主进程）/ `inproc`（调试用，加载进当前进程） |
| `sandbox` | | 安全档位：`normal`（默认）/ `strict`（Low 完整性 + 去特权令牌 + Job，见 §4.8） |
| `pack` | | 包自带的 pack.json 文件名；宿主不启动进程就能列出 op |
| `capabilities` | | 自声明能力，词表固定：`com` / `uia` / `clipboard` / `fs` / `net` / `process` / `input` / `screen`；写错直接拒；执行时按 op 的 `caps` 逐项授权（§4.9） |

示例：

```json
{
  "id": "excel",
  "name": "Excel",
  "layer": "L0",
  "version": "0.1.0",
  "entry": "Hta.Excel.dll",
  "description": "Excel COM adapter (25 ops)",
  "isolation": "process",
  "sandbox": "normal",
  "pack": "pack.json",
  "capabilities": ["com", "fs", "process"]
}
```

## 2. 安装在哪、怎么被发现

- 默认目录：`%LOCALAPPDATA%\hta\apps`（`AppCatalog.Dir`）。
- 环境变量 `HTA_APPS` 可覆盖；开发时常用：`HTA_APPS=<repo>\src\Hta.Cli\bin\Debug\net10.0-windows\apps`。
- 每个子目录一个包，目录里必须有 `hta.app.json`。
- 坏包不会让内核起不来：清单缺字段、`entry` 指向的 dll 不存在、json 坏了、同 id 重复，都只进 `AppCatalog.Warnings` 并跳过。
- 加载：默认**每个包一个宿主进程**（见第 4.5 节）；`isolation` 为 `inproc` 或设了 `HTA_APP_INPROC=1` 时退回进程内——每个包一个 `AppLoadContext : AssemblyLoadContext`（`AssemblyDependencyResolver` 解析依赖），`Hta.Core` 一律走默认上下文（保证 `IAppAdapter` 是同一个类型），加载后找第一个 `IAppAdapter` 实现并实例化。

## 3. CLI

```powershell
hta pack dir                                   # 应用包目录
hta pack list                                  # 已安装：[id] [版本] [层] [名字]
hta pack install artifacts\packs\excel-0.1.0.htapkg
hta pack install path\to\unpacked-dir          # 目录也行；包内套一层目录会自动识别
hta pack install x.htapkg --force              # 覆盖同 id 已装版本
hta pack install x.htapkg --allow-unsigned     # 放行未签名包（开发期）
hta pack install x.htapkg --allow-sandbox-change  # 确认这次升级的扩权（放宽档位/新增能力）
hta pack remove excel --yes                    # 删除目录

hta pack keygen --name dev                     # 生成 %LOCALAPPDATA%\hta\keys\dev.pk8 + dev.pub
hta pack trust "%LOCALAPPDATA%\hta\keys\dev.pub"  # 公钥加入信任列表
hta pack sign artifacts\packs\excel            # 给包目录写 signature.json
hta pack verify artifacts\packs\excel-0.1.0.htapkg  # 只验签名，不安装
hta pack keys                                  # 列出受信任的 keyId
```

`install` 会先解到临时目录、校验清单、验签、再落到 `apps\<id>\`；`remove` 不加 `--yes` 不删。

## 4. 打包（开发侧）

> 要新写一个应用适配器（而不是改现有包）？先看 [`adapter-authoring.md`](adapter-authoring.md)：选路决策、最小骨架、`pack.ps1` 的 `apps` 表、验收清单与五个坑。


```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\pack.ps1          # Debug
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\pack.ps1 -Release # Release
```

脚本做六件事：逐个 `dotnet build`（`-m:1 -nodeReuse:false`，本机并行构建会静默失败）；把 `bin\<cfg>\<tfm>\*.dll`（排除 `Hta.Core.dll`）复制到 `src\Hta.Cli\bin\<cfg>\net10.0-windows\apps\<id>\`；把源码目录的 `pack.json` 复制进包；写 `hta.app.json`（含 `isolation`/`pack`/`capabilities`）；调 `hta pack sign` 写 `signature.json`；压成 `artifacts\packs\<id>-<版本>.htapkg`（先写 `.zip` 再改名，`Compress-Archive` 只认 `.zip` 后缀）。

当前产出（Debug，2026-12-11）：

| 包 | 大小 | op 数 |
| --- | --- | --- |
| excel | 131 KB | 25 |
| word | 17 KB | 8 |
| ppt | 41 KB | 8 |
| uia | 46 KB | 12 |
| clipboard | 14 KB | 2 |
| browser | 79 KB | 17 |

## 4.5 进程隔离（2026-12-09）

每个包默认跑在自己的宿主进程里：宿主（`hta.exe`）不 `Load` 适配器 dll，只读清单和包内 `pack.json` 列 op；真正执行时启 `hta --app-host <id>`，双方各一行 JSON 走 stdin/stdout（UTF-8，**不带 BOM**），适配器自己的打印全部重定向到 stderr。

- 协议：`{cmd:"op"|"probe"|"targets"|"warm"|"info"|"bye", op, kind, args}` ↔ `{ok, error, data, diff, name, layer, pack, targets}`；首行是握手，回 `name`/`layer`/`pack`。
- 崩溃只死自己：子进程退出后该次调用报 `uia 的宿主进程已退出（exit N），下次调用会自动重启。stderr：…`，下一次调用自动拉起新进程（实测杀掉工作进程后第二个 op 305 ms 内恢复）。
- 断了自动重放一次：宿主在**同一次调用中途**断掉时（管道关闭、进程被杀），宿主会重起进程并把这一个请求原样再发一遍，成功的话响应里带 `"recovered": true`，`diff` 追加「（重连后重放）」，`HTA_TRACE=1` 时 stderr 有「…的宿主进程断了，重起宿主后重放一次」。只对**传输层失败**重放（`IOException`/管道关闭/「宿主进程没有起来」这类），适配器自己报的业务错误（缺参数、单元格受保护）不重试——重试也没用，只会把同一条错误跑两遍。写操作重放过要复查是否落地了两次；不想重放就把那一步拆成单独一次调用，让调用方自己决定。
- 调试退回进程内：`HTA_APP_INPROC=1`，或清单里写 `"isolation": "inproc"`（`hta apps` 会打印警告）。进程内模式下引擎跑在调用方线程（MTA）上，所以 `StaAdapter` 会把**每个 op 各派发一次**到一条共享 STA 线程（`hta-inproc-sta`）：整批派发不够，因为 `export_pdf` 这类 op 内部真正 `await` 之后续体会落到线程池，同一批里跟在后面的 COM op 还是会离开 STA。
- 能力声明 `capabilities`（`com`/`uia`/`clipboard`/`fs`）**限制的是 op 的调用权，不是系统沙箱**：`GatedAdapter` 会拒掉清单没声明、或 op 自己 `caps` 没声明的调用（§4.9），资源级再按 `grants` 限定目录与地址（§4.10），本机侧还能用 `policy.json` 的 `denyCapabilities` 再压一层（`hta policy`，见 `commands/policy.md`）。但同用户同权限下，进程隔离只隔离「代码、崩溃、加载的 dll 集合」，**恶意包仍能绕过 op 直接读文件/读剪贴板**——真隔离需要受限令牌/AppContainer，会和 Office COM、剪贴板、UIA 直接冲突，暂不做。

## 4.6 权限声明、安装展示与升级确认（2026-12-10）

每个包在 `hta.app.json` 里声明「我是谁、要什么、什么档位」，安装时把这份清单打印出来，用户批准的是**能力**而不是一个 exe。

- **展示**：`hta pack install` 打印 `clipboard 0.1.0：isolation=process sandbox=normal capabilities=clipboard`；`hta pack list` 每行也带这串；没声明能力会额外提示。
- **词表校验**：`capabilities` 只接受 `com / uia / clipboard / fs / net / process / input / screen`，拼错直接拒绝（避免"声明了 net 却写成 network"这种静默失效）；`sandbox` 只接受 `normal / strict`。
- **升级确认**：安装前读旧清单，`SandboxGuard.Loosenings(old, new)` 算出所有扩权项——`strict → normal`、或新增任何能力；有扩权项且没加 `--allow-sandbox-change` 就拒绝，加了会打印「已确认扩权（…）」。
- **严格档位已落地（2026-12-10）**：`sandbox: strict` 现在真的用 Low 完整性 + 去特权令牌 + 独立 Job 启动工作进程，见 §4.8；目录 ACL / 禁网仍未做。

## 4.7 签名与来源校验（2026-12-10）

包用 **ECDSA P-256 + SHA-256** 签：对包目录里每个文件算 SHA-256，按路径排序拼成规范串再取一次摘要，用私钥签这个摘要，结果写进包根的 `signature.json`（`{version, algorithm, keyId, signature, files}`，`files` 是「相对路径 → sha256」）。

- **安装时**：`.htapkg` 必须有签名，否则报「包没有签名」；有签名就用 `%LOCALAPPDATA%\hta\keys\trusted\*.pub` 里的公钥验（没有匹配的 keyId 报「签名者 … 不受信任」，文件被改报「… 被改过」，多文件/少文件都拒）。目录安装（开发期）有签名就验、没有只警告。
- **开发期放行**：`--allow-unsigned` 显式放行未签名包（会打印警告），方便没建密钥前调试。
- **签名脚本**：`scripts\pack.ps1` 自动 `pack keygen`（首次）+ `pack sign`；签的是包目录，`signature.json` 自身不参与哈希。
- **注意（2026-12-14 更新）**：私钥在 `%LOCALAPPDATA%\hta\keys\dev.pk8`，现在**默认用 DPAPI 加密**（`hta-dpapi-v1:` 前缀，只有当前用户能解），并把 `keys\` 目录尽力 `icacls` 收成仅当前用户可读；旧明文密钥继续能读，`hta pack protect` 可原地加密。这挡的是备份/同步盘/误发/共用机器——同用户下的进程仍能解，别把它当沙箱。吊销列表已做（`hta pack revoke`），跨机分发要重新 `keygen` + `trust`，或用 `--plain` 明确降级。

## 4.8 strict 档：Low 完整性 + 去特权令牌（2026-12-10）

包清单写 `sandbox: strict` 时，`AppWorker` 不再用 `Process.Start`，改走 `src/Hta.Core/StrictProcess.cs` 的 `StrictProcess.Start`：

1. `OpenProcessToken(TOKEN_DUPLICATE|QUERY|ASSIGN_PRIMARY|ADJUST_DEFAULT)` 拿自身令牌；
2. `CreateRestrictedToken(DISABLE_MAX_PRIVILEGE)` —— 去掉 SeDebug/SeImpersonate/SeTcb 等全部特权；
3. `SetTokenInformation(TokenIntegrityLevel, S-1-16-4096)` —— 把完整性级别设成 **Low**；
4. 三根可继承管道接 stdin/stdout/stderr；
5. `CreateProcessAsUser`（`CREATE_NO_WINDOW`）拉起 `hta --app-host <id> --apps <dir>`；
6. 子进程塞进 Job Object：`KILL_ON_JOB_CLOSE` + 进程内存上限 512 MB + 活跃进程上限 4 —— 宿主一退，整棵子进程树被系统收掉，不留孤儿。

**降级处理（重要）**：如果调用者本身已经是 Low（例如 hta 被外部沙箱降级，或被用户用 `runas /trustlevel` 启动），`CreateRestrictedToken` 会返回 `Win32 87 (ERROR_INVALID_PARAMETER)`——Low 令牌不能再派生受限令牌（实测：`GetTokenInformation(TokenIsRestricted)=0` 也照样 87）。这时退回复制调用者令牌 `DuplicateTokenEx`，靠「本来就是 Low」达到同等强度，并在 stderr 记一行 `[strict] 调用方令牌无法再收紧（...），已复用调用方令牌副本`；`SetTokenInformation` 失败但当前已是 Low 时同样跳过并记原因。

**边界（诚实说明）**：Low IL 挡的是「写更高完整性对象」「向更高完整性进程发消息/注入」；它**不是**网络沙箱，也不阻止读普通文件（读由 ACL 决定）。所以 strict 目前只承诺：去特权 + 写保护 + 崩溃回收。

**UIPI 与剪贴板实测（2026-12-10）**：clipboard 包标 `strict` 后在 Medium 麦上跑 `clipboard.write` + `read` + `read formats` → 3 op 全 ok / 191 ms，返回 `integrity: "Low（沙箱/受限）"`，读回 22 字中文；Low 写进去的内容，Medium 的 `Get-Clipboard` 能读到（`low-write-ok`），Medium 写的 59 字文本 Low 也能读回。**结论：UIPI 不阻挡剪贴板读写，strict 下 clipboard 包可正常工作**。跑完 `Get-Process hta` 为 0，无残留。

**注意**：`clipboard.read` 的 `wait:true` 只等「从这次读取开始之后」的变化，对「已经变了」的剪贴板会返回「等了 N ms 剪贴板没有变化」，这是预期语义。

## 4.9 按 capabilities 逐项授权（2026-12-10）

清单说了要什么能力，还要落到「每个 op 允许用哪些能力」：能力包 `pack.json` 里每个 op 自带 `caps`，执行前对照清单声明逐项检查。

- **声明**：`{"ops": {"write": {"tier": "mutate", "layer": "L1", "caps": ["clipboard"]}, "read": {"tier": "read", "layer": "L1", "caps": ["clipboard", "fs"]}}}`；没写 `caps` 的 op 视为纯计算，不需要能力。
- **解析即校验**：`CapabilityPack.Parse` 调 `Capabilities.Clean` 做归一化（小写/去空白/去重），遇到词表外的能力直接报错并指出出处（`能力包 clipboard 的 op read` 里的未知能力），不会静默失效。
- **两道闸门**：宿主 `BuildRegistry` 把所有适配器包进 `GatedAdapter`；工作进程 `hta --app-host` 里再包一层。宿主漏判时，包内 op 仍然越不了权。
- **第三层（本机策略，2026-12-14）**：`policy.json` 的 `denyCapabilities` 是用户侧的硬约束——包清单声明了、op 也标了 `caps`，只要本机禁了这个能力就一律拒，`dry-run` 也拒。清单是包自己的声明（用户改不动），这一层才是「这台机器允许什么」。用 `hta policy` 查看，详见 `commands/policy.md`。
- **拒绝文案**（实测）：`应用包 clipboard 没有声明能力 clipboard，op clipboard.write 需要它；当前清单只声明了 -。拒绝执行——改清单重新安装（hta pack install … --force）`
- **展示**：`hta apps` 每个 app 多一个 `caps` 字典（如 `"excel.open":["com","fs"]`），用户不用装就能看到「哪个 op 要碰剪贴板/文件/UIA」；`ops` 列表保持字符串格式，向后兼容。
- **默认分配**：excel/word/ppt 全部 `com`，`open`/`save`/`export_pdf` 额外要 `fs`；uia 的 `tree`/`find`/`read`/`menu`/`wait` 要 `uia`，`keys`/`type` 要 `input`，`click` 和只读的 `window` 要 `uia+input`/`uia`，`copy`/`paste` 要 `clipboard+input`；clipboard 两个 op 要 `clipboard`。
- **实测**：清单声明 `capabilities=["clipboard"]` → 3 op 全 ok；只把清单改成 `capabilities=[]`（dll 不变）→ 同样 3 op 全被拒，`failed 3`、10 ms 返回，工作进程都没起。
- **还没做**：只检查「声明了没有」；资源级范围（声明了 `fs` 之后限定只能碰哪些目录）见 §4.10，`net` 的白名单机制已实现但还没有 op 使用；`screen`/`process` 仍是词表项，没有 op 使用。

## 4.10 资源级授权：目录白名单与地址白名单（2026-12-10）

能力授权（§4.9）只回答「能不能用这类资源」，资源级授权回答「**能用哪些**」。清单里多一个 `grants`：

```json
{
  "id": "excel",
  "capabilities": ["com", "fs"],
  "grants": { "fs": ["%USERPROFILE%\\Documents\\hta-work"], "net": ["api.example.com:443"] }
}
```

- **三种状态**：不写 `grants.fs` = 该类资源**不受限**（兼容旧包，安装时打印一行提示）；写了数组 = 白名单生效；写了空数组 = **一个都不允许**（最严）。
- **哪些参数算路径**：能力包 `pack.json` 里给 op 标 `"paths": ["path"]`（excel 的 `open`/`save`/`export_pdf`，word/ppt 的 `open`/`save`/`export`）。只校验声明过的参数，避免把 `sheet` 这种名字误判成路径。
- **比较规则**：候选路径先展开环境变量、`GetFullPath` 消掉 `..`、去尾分隔符，再按「等于 + 分隔符边界」比（`C:\work` 放行 `C:\work\a.xlsx`，不放行 `C:\work-evil\a.xlsx`），大小写不敏感；相对路径按**宿主当前目录**解析。
- **地址白名单**：`net` 支持 `host`、`host:port`、完整 URL 三种写法；`host` 不带端口 = 任意端口。目前没有 op 声明 `net`，这套机制由 `GrantsTests` 直接测 `GatedAdapter`。
- **拒绝发生在启动前**：`GatedAdapter.ExecuteAsync` 先 `Authorize`（能力）再 `Enforce`（资源），都通过才进适配器。实测界外 `excel.open` **12 ms 被拒**，Excel 进程数 0。
- **拒绝文案**：`应用包 excel 的 excel.open 要访问 C:\…\scope-outside.xlsx，但清单只允许 C:\…\scope-test\ok。拒绝执行——把目录加进 hta.app.json 的 grants.fs 后重新安装（hta pack install … --force）`
- **展示**：安装时打印 `fs 允许目录：…` / `net 允许地址：…`（空数组打印 `（一个都不允许）`）；`hta apps` 的 JSON 里每个 app 多一个 `grants`（如 `{"fs":["C:\\…\\ok"]}`）。
- **升级**：`SandboxGuard.Loosenings` 把「新增授权键」「新增目录」「取消范围限制」都算扩权，必须 `--allow-sandbox-change` 才装得进去。
- **实测（2026-12-10）**：把 excel 包复制到临时 `HTA_APPS`，`grants.fs` 只留 `.tools\scope-test\ok`：界外 `excel.open` 12 ms 拒、界内 `excel.open(create)` + `info` + `save` 3 op 全 ok / 13.8 s（Medium 会话说）。**注意**：在 Low 会话里由 Low 工作进程拉起 Excel 会在启动阶段卡住（窗口标题只到 `Excel`、无工作簿、进程 Responding=True、>120 s 不返回），这是 Excel 与 Low IL 的兼容问题，不是授权判断；验证放行要用 Medium 会话。
- **边界（诚实说明）**：这是**按声明参数**的白名单，适配器内部自己拼出来的路径拦不住（例如 op 内部遍历目录）。真正的硬边界要 AppContainer/独立用户（见 §6），当前目标是「拒绝误用与手滑」，不是防恶意包。

## 4.11 user 隔离：独立本地账户（可选高级模式，2026-12-10）

清单里写 `"isolation": "user"`，`pack install … --user-isolation` 时宿主会调 `EnsureUserIsolation`，以 UAC 提权跑一次 `hta --provision-user <app> --apps <dir>`。之后这个包的每个 op 都**不在宿主进程里执行**：

```text
宿主（Medium）          守护进程（SYSTEM）              隔离账户（hta_clip_a78c）
  │ 写 <token>.req.json → │ 轮询 %ProgramData%\hta\queue  │
  │                       │ CreateProcessAsUser ────────→ │ hta --app-once --request … --reply …
  │ ← 读 <token>.res.json │ ←──────────────────────────── │ 写应答文件
```

- **组成**：`src/Hta.Core/UserIsolation.cs`（账户、记录、计划任务、`RunAsUser`）、`src/Hta.Core/IsolatedWorker.cs`（`IsolatedQueue` + `IsolatedRunner` + `IsolatedFileAdapter`）、CLI 的 `--provision-user` / `--worker-daemon` / `--app-once`。
- **安装做了什么**：建本地账户 `hta_<id 前 4>_<hash 4>`（随机 24 位密码，只用 PowerShell 账户 cmdlet）→ 写 `%ProgramData%\hta\users\<app>.json`（口令明文，SYSTEM + Administrators 独占）→ `schtasks /SC ONSTART /RU SYSTEM /RL HIGHEST` 注册 `HTAWorker-<app>` → `/Run` → 等 `evidence\<app>-whoami.txt` 出现**非空**内容（30 s 超时，失败打印 `evidence\daemon.log` 尾部）。
- **实测（2026-12-10）**：证据 `desktop-78k7rlm\hta_clip_a78c S-1-5-21-…-1011`（与 MK 不同 SID）；`clipboard.write` + `read` 经队列 2 op / 452 ms / `failed 0`。
- **踩过的坑（都已在代码里处理）**：
  - 仓库构建出的 `hta.exe` 带 **Low 完整性标签**，管理员窗口里跑也按 Low 执行 → `scripts\provision-user.cmd` 先 robocopy 到 `C:\ProgramData\hta\run<随机>` 再跑（新文件继承 ProgramData 标签）。
  - `net.exe` 会被密码里的 `!@#$%^&*` 当元字符、被偏长账户名的「是否继续?(Y/N)」提示卡住（实测挂 7 分钟）→ 全面改用 `New-LocalUser` / `Add-LocalGroupMember`，密码表去掉元字符，子进程 `RedirectStandardInput` + 20 s 超时后杀进程树。
  - 证据文件一开始落在 `users\`（SYSTEM 独占）→ 空文件；改到 `evidence\` 并 `icacls /grant *S-1-5-32-545:(OI)(CI)M`，且**轮询到非空**才算成功。
  - `Process.GetProcessById(...).ExitCode` 对非本对象启动的进程抛 `InvalidOperationException` → 用 `WaitForSingleObject` + `GetExitCodeProcess`。
  - `STARTUPINFO.lpDesktop = "winsta0\default"` 在 session 0 的 SYSTEM 任务里必然 `0xC0000142` → 收敛为「带环境块 + 不指定桌面」（`cmd` 成功、证据 263 字节）。
- **边界（诚实版）**：每 op 一个进程、无跨 op 状态；**GUI 不可用**——notepad / charmap 在隔离账户下稳定 `0xC0000142`（控制台程序正常），要救只能给隔离账户交互会话，代价是剪贴板/UIA 全废（`docs/user-isolation-session.md`）；`grants.fs` 目录需要给隔离账户 `icacls`；卸载用 `scripts\cleanup-user-isolation.ps1`（会 unload HKU 配置单元再删 `C:\Users\hta_*`）。

## 4.12 自描述：装了包，AI 怎么知道它能干什么（2026-12-10 已实现）

分包的诉求是「只装对应包，AI 就知道这个软件能做什么、并且能真的操控它」。所以包不只是 `dll + 声明`，它得是**给 AI 的说明书**。

**单步动作**：`pack.json` 的每个 op 有 `desc` / `params` / `example` / `tier`（read/mutate）/ `layer`（L0/L1/L2）/ `caps` / `paths`；`hta apps --json` 输出、`hta help <op>` 查单条、`hta doctor` 体检。

**一次拿全目录（2026-12-12）**：`hta apps --ops`（或 `--verbose`）把每包的 `ops` 从字符串升级为对象数组 `opsRich`，每条带 `desc` / `example` / `params`；MCP 侧对应 `hta_apps` 传 `{"ops":true}`。默认输出保持旧格式（字符串 op 列表），避免破坏调用方。

**参数覆盖（2026-12-12）**：Excel / Word / PPT 三包共 **37 个 op 补上 `params`**（Excel 24、Word 6、PPT 7，均按适配器里 `args.*` 真实键名写），**7 包合计 65/72 op 有参数说明**（`exec.script` 后来也补了 `steps`/`onError`/`note`）；剩余 7 个是无参 op（`excel.info`、`word.info`、`word.read`、`ppt.info`、`browser.status`、`browser.pages`、`browser.close`）。迁移脚本 `scripts\pack-params.py` 只增不改、可重复运行；测试「包参数：Office 三包带参数的 op 都声明了 params」钉住数量与关键键。

> 上面这段是 **2026-12-12 的历史口径（7 包 65/72）**；现有总数见 §5：8 包 92 op、83 个带 `params`。

**宏（2026-12-12）**：多步编排用内置 `exec.script`（详见 `docs/exec-scripts.md`）——`steps` 数组 + `${id.字段}` / `${id.rows[0][1]}` 变量 + `onError:stop|continue`，失败默认即停并点名第几步，嵌套最多 3 层。没有循环/条件分支：要按结果走分支就拆成两轮。

**报错顺手教（2026-12-12）**：AI 第一次用最容易拼错 op/参数名。现在报错带最近邻与参数清单——拼错 op（`exce.write`、`word.replac`）会提示「（你是不是要：write）」，参数类错误自动追加「可用参数：path（工作簿路径，必填）、…」，参数名拼错（`pth`）也会提示对应正确名。实现 `src\Hta.Core\Suggest.cs`（编辑距离 + 前缀），接在 `OpEngine.RunAsync` 与 `hta help` 的错误路径上；授权/环境类错误不附参数清单，免成噪音。测试「引擎：拼错的 op 名给最近邻」「引擎：参数错误的报错自动附可用参数清单」。

**场景级做法**（2026-12-10 实装）：光有原子动作不够——「什么场景用哪几个 op、有什么前置条件、哪里是能力边界」也得随包走，否则只能沉在 `docs/` 里慢慢漂。`pack.json` 增加三个纯数据字段：

```json
{
  "recipes": [
    { "task": "把区域按部门汇总并画柱状图", "ops": ["open", "read", "pivot", "chart", "save"],
      "note": "pivot 的 rows/cols 用表头文字定位；最后先 calc 再 save" }
  ],
  "gotchas": ["写公式后必须 calc 再 save/export_pdf —— 保存不会自动重算"],
  "limits": ["透视表只建不刷新：改源数据后要重新插入"]
}
```

规则：

- `ops` 可写全名（`excel.open`）或裸名（`open`），校验时去掉本包前缀；**引用不存在的 op 直接让 `pack install` 失败**，避免配方随版本失效还悄悄留着。
- `task` 非空、`ops` 非空、`gotchas`/`limits` 不许空字符串。
- `hta apps --json` 每行带 `recipes` / `gotchas` / `limits`；`hta pack list` 与 `pack install` 打印摘要（配方 → 步骤、注意、边界）。
- 校验代码：`src/Hta.Core/PackDocs.cs`（`PackDocs.Validate` / `Summary`），测试钉住"真 op 引用 + 报错文案"。

首批内容写在 `src/Hta.Excel/pack.json`：3 条配方（透视表+柱状图、条件格式整理、导出 PDF）、3 条注意、3 条边界。

## 4.13 能力覆盖：不穷举 op，而是暴露对象模型 + 受控通用出口

Excel 的对象模型有几千个成员，逐条写 op 既写不完也维护不动。分层策略：

| 层 | 形态 | 用途 |
| --- | --- | --- |
| L0 | 数据接口（clipboard / csv / 文件） | 快、稳、不依赖 UI |
| L1 | UIA 语义（`uia.*`） | 覆盖任何 GUI，包括没有 API 的软件 |
| L2 | 对象模型（COM：Excel / Word / PPT） | 精确、可读回、不依赖焦点 |

在 L2 上「探索全面」的四步：

1. **对象模型目录（一次性）**（**① 已完成，2026-12-10**）：反射 Excel 类型库导出 `object-model.json`（成员名、签名、返回类型、所属对象），配 `hta discover excel <关键词>` 检索。这是字典，不是 op 清单。
   - **已探针验证（`docs/excel-object-model-probe.md`）**：Excel 16 类型库内嵌在 `EXCEL.EXE`（CLSID 下没有 `TypeLib` 注册键），`LoadTypeLibEx` 纯 .NET 可读——**1 035 类型 / 24 820 成员（含 282 枚举 / 2 328 常量）/ 导出 4.9 MB**，参数名与返回类型都有；但**成员说明 0 条、中文名 0 条**。⇒ 结构可自动导出，中文检索靠人工别名表，成员 one-liner 与 `recipes` 人工沉淀。
   - **落地结果（`docs/excel-discover.md`）**：`scripts/build-object-model.ps1` 剪成 **594 KB / 673 类型 / 10 134 成员**（含 **282 个枚举、2 328 个常量**，如 `XlChartType.xlColumnClustered = 51`）随包内嵌；`aliases.json` **84 键 / 180 词条**（图表、数据标签、透视表、条件格式、图例位置、排序方向…），测试逐条校验可解析；`hta discover excel 数据标签` 与 `hta discover excel 柱状图` 不启动 Excel 就能打印类型分组、签名与常量值。`IDiscoverable` 定义在 `Hta.Core`，其他包可按同一接口接入。
2. **受控通用出口** `excel.com`（**② 已完成，2026-12-10 22:25**，`docs/excel-com.md`）：`steps`（≤12 级）逐级取成员，末尾可 `call` 一个方法或 `set` 一个属性（`tier=mutate`、`layer=L2`、`caps:["com"]`）；拒绝 `Run`/`Evaluate`/`SendKeys`/`Quit`/`OnTime`/… 这类会执行代码或退出 Excel 的成员，参数只收 JSON 标量与数组。实测 8 op / 3 917 ms，读 `Range("A1").Value2` 23 ms、设 `Font.Bold` 158 ms、被拒的 `Run` 295 ms 报原文。
3. **高频路径升格**：真实任务里反复出现的组合 → 专用 op 或 `recipes`（要快、要 `diff`、要测试钉死）。
4. **任务基准驱动**：20–30 条真实任务（"按部门汇总并画柱状图"…）跑通率就是覆盖率；失败的补 op / recipe / 文档，而不是靠「看 Excel 有多少功能」拍脑袋。

**安全代价**：通用出口等于把软件全部能力开放给 AI（宏、外部数据连接、DDE）。所以它必须挂在声明了 `com` 能力的包上、受 `grants`（`fs`/`net`）约束、每次调用进 `audit` 可回放；`excel.eval`（VBA 表达式）默认关闭，要显式打开并告警。

## 4.14 Photoshop 包（2026-12-12）

第八个包 `ps`（L0 / com）。Photoshop 没有 DOM，但有两条官方自动化通道，两条都用上：

| 通道 | 用途 | 落点 |
| --- | --- | --- |
| COM 对象模型（`Document` / `ArtLayer` / `LayerSet` 的方法） | 打开/关文档、概览、图层树、新建与改图、保存导出 | 除 `eval` 外的 17 个 op |
| ExtendScript（`DoJavaScript`） | 兜底：任意 JSX 长脚本 | `ps.eval` |

18 个 op：`info` `open` `new` `close` `export` `layers` `text` `layer` `group` `transform` `selection` `fill` `place` `canvas` `image` `adjust` `save` `eval`；`eval` 是 destructive（任意 JSX，要 `--allow-destructive`）。

改造类 11 个 op 的分工：

| op | 做什么 | 主要参数 |
| --- | --- | --- |
| `text` | 新建 / 改写文字层（层名默认取内容） | `action=add\|set` `content` `font` `size` `color` `align` `x` `y` `leading` `tracking` |
| `layer` | 增删改图层 | `action=add\|select\|duplicate\|delete\|rename\|opacity\|blend\|visible\|move` `layer` `name` `opacity` `blend` `direction` |
| `group` | 编组 / 解组 / 合并可见 / 拼合 | `action=group\|ungroup\|merge_visible\|flatten` `layer` `name` |
| `transform` | 缩放 / 旋转 / 翻转 / 平移 | `action=resize\|scale\|rotate\|flip\|translate` `percent` `width` `height` `angle` `direction` `dx` `dy` |
| `selection` | 选区 | `action=all\|none\|rect\|ellipse\|invert\|feather\|expand\|contract` `x` `y` `width` `height` `feather` `amount` |
| `fill` | 纯色填充当前选区或整张画布 | `color` `target=selection\|canvas` `opacity` `mode` |
| `place` | 置入图片/PSD 为智能对象，可缩放定位 | `path` `name` `width` `height` `x` `y` |
| `canvas` | 改图像尺寸 / 画布尺寸 / 裁剪 / 修剪 / 复制文档 | `action=image\|canvas\|crop\|trim\|duplicate` `width` `height` `anchor` `x` `y` `name` |
| `image` | 整图旋转 / 翻转 | `action=rotate\|flip` `angle` `direction=h\|v` |
| `adjust` | 破坏性调整（作用于当前图层） | `action=brightness\|hue\|desaturate\|invert\|equalize\|threshold\|posterize` `brightness` `contrast` `hue` `saturation` `lightness` `level` `levels` |
| `save` | 保存 / 另存为（psd / png / jpg） | `action=save\|saveas` `path` `format` `quality` `as_copy` |

冒烟（Medium，本机 Photoshop 2021 22.1.0，经文件队列常驻执行器）：一条 18 op 链——`ps.new` 640×420 → `fill #101820`（canvas）→ `layer add panel` → `selection rect` + `fill #F0A020` → `selection none` → `text "HTA OPS"` 96pt → `layer opacity 85` → `layer blend screen` → `transform rotate -6` → `canvas 680×460` → `group` → `place neon.png`（宽 180，中心 580,120）→ `layer opacity 65` → `export` PNG → `layers` / `info` → `close`，**18 op / 4.1 s / failed 0**，导出图人工核对：深底 + 橙块 + 斜排屏幕混合文字 + 右下角缩小后的霓虹图。

2026-12-13 01:4x 又补了「保存 / 整图变换 / 调整」三个 op，冒烟链 8 op / 3.4 s / failed 0：`ps.new` 360×260 → `ps.fill #26405E` → `ps.adjust brightness 20 contrast 15` → `ps.text "OPS18"` 44pt → `ps.image flip h` → `ps.save action=saveas path=ops18.psd` → `ps.export ops18.png` → `ps.close`；产物 `artifacts\ps-cases\ops18.psd`（67 568 B）与 `ops18.png`（5 576 B），看图确认背景被提亮、文字正常、整图水平镜像。

`ps.adjust` 的实现要单独记一笔：**PS 22.1 的 DOM 已经把 `Document.adjustBrightnessContrast` / `adjustHueSaturation` 等全部删了**（探针里 `typeof` 全是 `undefined`），只能走 ActionManager——brightness/contrast 用 `BrgC`+`Brgh`/`Cntr`，hue/saturation/lightness 用 `HStr`+`'H   '`/`Strt`/`Lght`（`Strt=-100` 就是去色），invert/equalize/threshold/posterize 分别是 `Invr` / `Eqlz` / `Thrs`+`'Lvl '` / `Pstr`+`PrsL`；同一张单色图跑 `equalize` 会报「图像只有一个亮度值」。

这一轮踩到的 4 个 PS 22.1 坑（都已修，改成通用写法）：

- `Document.place()` 不存在（错误 24「d.place 不是函数」）→ 改走 `placeEvent` 的 `ActionDescriptor.putPath` + `executeAction`。
- `ArtLayer.resize(a, b)` 在这台机器上是「宽百分比, 高百分比」，不是 `(percent, anchor)`；传 `AnchorPosition.*`（是对象不是数值）会报 `错误 1243 非法参数 - 参数 2`。等比缩放要 `resize(pct, pct)`，非等比就分别算宽高百分比。
- `DoJavaScript` **不能失败重试**：脚本中途抛错时已执行的半段会保留，重放会把图组建两次 → 现在只跑一次，错误直接透出最内层 ExtendScript 消息。
- 空选区读 `selection.bounds` 抛 `错误 1302 没有这种元素` → `ps.selection` 用 try/catch 把它当 `bounds: null`。

另两个行为要记住：`ps.canvas action=canvas` 只改画布，不扩背景层内容，新增区域是透明的（导 PNG 显示为白）；`ps.eval` 在主线程同步执行期间 PS 不重绘，别把窗口白底当成结果。

复跑脚本：`scripts\test-ps.ps1`（要在 Medium 里跑；Low 下 COM 直接 `0x80080005`）。
边界：没有滤镜、画笔、图层样式、调整层、蒙版、通道的专用 op——这些仍走 `ps.eval`；`ps.adjust` 是破坏性像素操作（不是调整层），默认只作用于当前图层；`ps.save` 只保存文件，不负责关文档；不处理缺字体之类的模态对话框。

### 4.14.1 案例：三个 PSDEE 风格样张（2026-12-13）

`examples\ps-cases\` 下有 3 个全程序化绘制的案例，用来验证「实时驱动 PS 做设计稿」这条链路：

| 案例 | 画布 | 耗时 | 文件 |
| --- | --- | --- | --- |
| 熔岩火球 `fireball` | 800×800 | ~48 s | `jsx\fireball.jsx` |
| 霓虹灯牌 `neon` | 800×800 | ~25 s | `jsx\neon.jsx` |
| 水墨山水 `ink` | 800×800 | ~27 s | `jsx\ink.jsx` |

每个案例配 `cases\<id>.json`（画布 / 图层结构 / 调色板 / 注意事项），预览图在 `png\`；渲染走 `scripts\run-ps-case.ps1`（把 jsx 里的 `__OUT__` 换成绝对 PSD 路径，然后 `ps.eval` → `ps.export` → `ps.close`）。长脚本放文件里比塞进 JSON 好维护，所以 `ps.eval` 新增 `file` 参数（与 `script` 二选一，`file` 优先），报错也会带出 ExtendScript 的真实信息。

跑法：先起常驻执行器 `artifacts\runner\HtaRunnerFx.exe`（源码 `src\Hta.Runner.Fx\Program.cs`，构建 `scripts\build-runner.ps1`），再 `scripts\submit-job.ps1` 提交任务；PS 要保持打开，所以 `-KeepOpen`。

两个已知现象：`ps.eval` 在 PS 主线程同步执行期间窗口不重绘（会看到新文档白底，导出结果正常）；脚本开头会关闭遗留的 `case-*` 文档，避免标签堆积。

## 4.15 前台/后台：UIA 的 foreground 开关与 window 查询（2026-12-13）

GUI 自动化绕不开一个现实：**键盘输入只会进前台窗口**。之前 `uia.type` / `uia.keys` / `uia.menu` / `uia.copy` / `uia.paste` / `uia.chat` 的做法是「不在前台就自己抢」（`AttachThreadInput` + `SetForegroundWindow` + 空 Alt，2 000 ms 预算），抢不到才报错。这解释了为什么记事本类操作会突然跳到最前面——那是我们在保证按键落到正确的地方。

现在这一层变成可选：

- **`foreground`（默认 `true`，行为完全不变）**：给上述六个键盘类 op 都加了。`false` 时不抢前台；目标窗口不在前台就**直接报错**（`…本次传了 foreground=false，不会自动切前台`），绝不把字打进别的应用。
- **`uia.window`（新增，只读）**：返回 `{ pid, title, winclass, hwnd, foreground, visible, minimized, offscreen }`，用来在动手前**区分**「前台/后台/最小化」，而不是靠猜。
- `uia.click` / `uia.read` / `uia.tree` / `uia.find` / `uia.wait` 走 UI Automation 模式，本来就不抢前台，不需要这个参数。
- **最小化窗口先还原再输入**：真机探针发现「最小化」的窗口仍可能被系统算作前台，旧逻辑会直接早退、把按键丢进最小化窗口（字符数不变）。现在 `EnsureForeground` 在「前台但 `IsIconic`」时先 `ShowWindow(SW_RESTORE)` 再输入；在后台则照常抢前台（带重试）。2026-12-13 Modern 记事本四步实测：最小化的窗口直接 `uia.type` → 标题变 `*fg-hello`、字符数 +8；`uia.keys alt+tab` 切走 → `uia.window` 报 `foreground=false`；带 `foreground=false` 的 `uia.type` 明确报错、字符数不变；随后默认 `uia.type` 抢回前台、字符数再 +8。

**Windows 的能力边界要说清楚**：没有「后台静默键盘输入」这回事——`PostMessage` 能塞键消息，但目标应用不一定会处理，Office/Electron 基本不吃。所以 `foreground=false` 的语义是「要么本来就在前台，要么报错」，不是「在后台偷偷打字」。

**Photoshop 实测（本机 PS 22.1.0，2026-12-13）**：用探针逐条跑 `ps.info` → `ps.new(320×240)` → `ps.text` → `ps.export` → `ps.save action=saveas` → `ps.close`，每步前后采一次前台窗口（`GetForegroundWindow` 的 pid + 标题）——**六步前后前台始终是同一个 Edge 窗口，PS 一次都没跳**。`PhotoshopAdapter` / `hta-js.jsx` 里也没有 `bringToFront` / `Activate` / `refresh`。结论：我们这层不抢 PS 前台；如果实际使用中看到 PS 到前面来，那是 PS 自己在新建/关闭文档窗口时的行为，适配器不做窗口激活，也无法替它决定。

Excel / Word / PPT 的差别在**创建实例**：Excel `Visible=true`、PPT `Visible=-1`、Word 直接 `Process.Start(WINWORD.EXE)`，所以一开就会出现在桌面上。这属于「起应用的可见性」，不是键盘输入的前台问题；要隐藏得另做窗口显示模式的 op（未实现，文档不承诺）。
## 5. 已验证

- `HTA_APPS=<bin>\apps` 下 `hta apps`：**7 个包全部动态加载，共 91 op**（Excel 25 / Word 8 / PowerPoint 8 / UIA 13 / 剪贴板 2 / 浏览器 17 / 宏 `exec` 1 / Photoshop 18），`running` 状态正常（`app`/`op` 列表来自包内 `pack.json`，不启动子进程）；其中 **83 个 op 带 `params` 说明**（无参的只有 `excel.info`、`word.info`、`word.read`、`ppt.info`、`ps.info`、`browser.status`、`browser.pages`、`browser.close`）。
- 安装闭环：`pack install clipboard-0.1.0.htapkg` → `hta run`（`clipboard.write` + `clipboard.read` 回读 24 字）→ `pack remove` → `pack list` 为空。
- 进程隔离（2026-12-09，Medium，`%LOCALAPPDATA%\hta\bin` 副本）：`clipboard.write` + `read` 经工作进程 2 op / 262 ms；`excel-basic` 6 op 经工作进程 `failed 0` / 3.3 s（`open` 附着 2.8 s）；`uia.tree` 经工作进程正常出节点；杀掉工作进程后下一次 `uia.tree` 自动重启并成功。
- 中文参数坑：工作进程管道必须显式 UTF-8，否则 `excel.write` 的中文 values 会被读成「宿主收到坏 JSON」（已修，见 `Program.cs` 的 `StreamReader(Console.OpenStandardInput(), UTF8)` 与 `AppWorker` 的 `StreamReader(BaseStream, UTF8)`）。
- 权限声明（2026-12-10，`scripts\hta.cmd`）：装 `sandbox=strict, capabilities=[clipboard]` 的 demo 包 → 打印 `demo 1.0.0：isolation=process sandbox=strict capabilities=clipboard`，`pack list` 同步显示；再装 `sandbox=normal, capabilities=[clipboard,net]` 的 2.0.0 → 拒绝并列出「sandbox 从 strict 放宽到 normal，新增能力 net」；加 `--allow-sandbox-change` 后安装成功并打印「已确认扩权（…）」。
- 签名（2026-12-10，Medium，`%LOCALAPPDATA%\hta\bin` 副本）：`pack keygen` 出 `dev.pk8`/`dev.pub`（keyId `bf1fcd6bd1be2ad9`）→ `pack trust` → `pack.ps1` 给五个包写签名 → `pack install clipboard-0.1.0.htapkg` 打印「签名有效（keyId …，4 个文件）」并安装成功；改 zip 里一个 dll 后 `pack verify` 报「包内容与签名不符，Hta.Clipboard.dll 被改过」；删掉 `signature.json` 的包被拒（`--allow-unsigned` 放行并警告）。
- strict（2026-12-10，Medium 麦 + `scripts\hta.cmd`）：clipboard 包 `sandbox=strict` 装好后 `clipboard.write`/`read`/`read formats` 3 op / 191 ms 全 ok，`integrity` 报 `Low（沙箱/受限）`；Medium 侧 `Get-Clipboard` 读到 Low 写入的 `low-write-ok`，Low 读到 Medium 写的 59 字文本；结束后无残留 `hta` 进程。Low 麦上（`CreateRestrictedToken` 87）走令牌副本兜底同样跑通，stderr 有 `[strict]` 降级说明。
- 能力授权（2026-12-10，`HTA_APPS` 指向临时目录）：`capabilities=["clipboard"]` 时 3 op ok；把清单 `capabilities` 改成 `[]` 后同样 ops 全被拒（`failed 3`，10 ms，未起工作进程）。
- user 隔离（2026-12-10，见 §4.11）：隔离账户 whoami 证据 SID 与 MK 不同；经文件队列 `clipboard.write` + `read` 2 op / 452 ms / `failed 0`；GUI 类进程在隔离账户下 `0xC0000142`（已定论，不再尝试）。
- 资源授权（2026-12-10，`HTA_APPS` 指向 `.tools\scope-test\apps` 的 excel 副本，`grants.fs` 只留 `.tools\scope-test\ok`）：界外 `excel.open` **12 ms 被拒**、无 Excel 进程；界内 `excel.open(create:true)` + `info` + `save` **3 op 全 ok / 13.8 s**（Medium 会话）。`hta apps` 的 JSON 里能看到 `grants.fs`；无签名副本安装时打印 `fs 允许目录：…`。
- 改过清单的包：`pack verify` 报「包内容与签名不符，hta.app.json 被改过」，目录安装即使加 `--allow-unsigned` 也拒绝——**`--allow-unsigned` 只豁免「没有签名」，不豁免「签名坏了」**（要装改过的包先删 `signature.json` 或重新 `pack sign`）。
- 包自描述（2026-12-10，`.tools\doc-demo-apps` 的 excel 副本）：`src\Hta.Excel\pack.json` 写 3 条配方 / 3 条注意 / 3 条边界 → `hta pack list` 逐行打印「配方：… → open → read → pivot → chart → width → save」；`hta apps` 的 JSON 里 `recipes` 3 条、`gotchas`/`limits` 各 3 条；`pack install` 在装之前就展示这些内容；测试覆盖「配方引用不存在的 op 会让解析失败」。
- 对象模型目录（2026-12-10，`HTA_APPS` 指向 `.tools\doc-demo-apps`，`excel\` 里放新编的 `Hta.Excel.dll`）：`hta discover excel 数据标签` → `Series（69 个成员）` / `DataLabels（37 个成员）`，签名 `ApplyDataLabels(Type, LegendKey, AutoText, HasLeaderLines, ShowSeriesName, …)`；`hta discover excel Chart.ChartType` → `ChartType() [读写] → XlChartType`；`hta discover excel 柱状图` → `xlColumnClustered = 51  [常量]`（枚举值从 `TKIND_ENUM` 的 `VARDESC.lpvarValue` 读出）；`--limit` 数的是类型；`--json --pretty` 可机读。目录本身 594 KB / 673 类型 / 10 134 成员，包 dll 938 KB → 693 KB。
- 任务基准（2026-12-11 00:38，Medium，`HTA_APPS` 指向打包输出）：`scripts\bench.ps1` 跑 `examples\benchmarks\` 的 10 条任务（Excel 4 / Word 2 / PPT 1 / 剪贴板 1 / UIA 1 / 跨包 1）→ **10/10、52.4 秒、5 593 token**；随后修了「附着僵尸 Excel、半退出实例、冷启动受保护视图」三个环境问题，最慢一条 96 s → 31.7 s。说明见 `docs/benchmarks.md`。
- `tests/Hta.Tests` 覆盖清单解析/校验（含 `isolation` 只认 process/inproc/user、`grants` 键在词表内且路径可展开）、目录发现（好包 + 缺 entry + 坏 json + 同 id 重复）、签名（摘要与文件顺序无关、改动/多文件/少文件/陌生公钥都拒、公钥导出导入后 keyId 不变）、资源授权（界内/界外/`..`/相似前缀目录/空白名单；net 的 host+port、URL 默认端口、任意端口；清单三态；升级扩权；`GatedAdapter` 越界拒绝与界内放行）、包自描述（前缀归一、未知 op / 空 task / 空 gotcha 报错、仓库 Excel 包的三条配方都指向真 op）。

## 6. 还没做

- **密钥保护与吊销**：私钥是无口令的本地文件，没有吊销/过期机制；正式分发前要换成受保护密钥（或硬件密钥/证书）。
- **在线分发**：没有索引、版本解析、更新、回滚。
- **用户隔离（可选）**：`isolation: "user"` 时宿主把 op 投进文件队列，由 SYSTEM 计划任务守护进程以独立本地账户执行（机制、实测与坑见 §4.11，边界见 `docs/user-isolation.md` / `docs/user-isolation-session.md`）；只适合文件/CLI 类包，GUI 不可用。
- **硬隔离**：`strict` 目前是「Low IL + 去特权 + Job」，不是安全边界； AppContainer 可行性已探针验证（`docs/appcontainer-probe.md`）：建 profile 需管理员、Excel 在 Low 下起不来，故不做；真硬边界走独立用户账户（§4.11，需管理员一次授权，且只对非 GUI 能力成立）。没有 AppContainer 档，也没有网络出口控制（`grants.net` 只是参数级白名单）。
- **包自描述的内容维护**：机制已实装（§4.12），但目前只有 Excel 包写了配方；其余四包还没有 `recipes`，且 `gotchas`/`limits` 需要随真实任务回流持续补。
- **Excel 能力面扩展**：对象模型目录、`hta discover`、受控 `excel.com` 通用出口、任务基准（见 §4.13）。其中目录、别名表、枚举常量、`hta discover` 与 `excel.com` **已完成**（2026-12-10），剩每包 20–30 条任务基准。
- **`minCore` 校验**、`assets` 解包规则、依赖包（一个包依赖另一个包）。
- 包里若带原生 dll，`AppLoadContext` 已接 `ResolvingUnmanagedDll`，但尚未有真实用例。
