# `hta` 命令参考（2026-12-11）

> 一句话：`hta` 只有一层命令面——**执行（run/call）、发现（apps/help/discover）、运维（serve/client/pack/doctor/audit/warm/ping）、对接（mcp）、转换（pdf）**。
> 这里逐条写清参数、输出与坑位；能力包里的 op 语义看各包文档（如 [`excel-com.md`](../excel-com.md)）。

## 1. 命令一览

| 命令 | 干什么 | 需要权限 | 细节 |
| --- | --- | --- | --- |
| `hta run <file\|->` | 跑一个任务文件（或 stdin 里的 ops 数组） | 由 op 的 tier 决定，`--allow-write` / `--allow-destructive` 放开 | [`run.md`](run.md) |
| `hta call <app.op> [json]` | 临时调一个 op | 同上 | [`call.md`](call.md) |
| `hta apps` | 列出已安装包、运行中的目标、能力与自描述 | 无 | [`apps.md`](apps.md) |
| `hta help [app[.op]]` | 查某个 op 的 tier/layer/说明/示例 | 无 | [`help.md`](help.md) |
| `hta discover <app> <关键词>` | 在 Excel 对象模型里检索成员与常量 | 无（只读元数据） | [`discover.md`](discover.md) |
| `hta pdf <文件>` | 用 LibreOffice 转 PDF（不碰 Office 进程） | 无 | [`pdf.md`](pdf.md) |
| `hta audit [--limit N]` | 看审计日志尾部 | 读 `%HTA_HOME%\audit.jsonl` | [`audit.md`](audit.md) |
| `hta panic [--clear]` | 急停：置标记后所有 op 立刻被拒（dry-run 例外） | 写 `%HTA_HOME%\panic` | [`panic.md`](panic.md) |
| `hta policy [--json]` | 看本机策略：最大档位、禁用的 op 与能力 | 只读 `%HTA_HOME%\policy.json` | [`policy.md`](policy.md) |
| `hta install` / `hta uninstall` | 装/卸 hta 本体：复制到 `%LOCALAPPDATA%\hta\app`、写安装清单、改用户 PATH；`--verify` 核对 | 写 `%LOCALAPPDATA%\hta` 与用户 PATH（不需要管理员） | [`install.md`](install.md) |
| `hta autostart <on\|off\|status>` | 登录自启：写当前用户 Run 键，登录后跑 `serve --hidden` | 写 `HKCU\…\Run` | [`autostart.md`](autostart.md) |
| `hta upgrade [--check]` | 在线升级：查新版、下载、验摘要、装新、失败整目录回滚 | 写 `%LOCALAPPDATA%\hta` | [`upgrade.md`](upgrade.md) |
| `hta warm [--wait]` | 预起应用进程 | 无 | [`warm.md`](warm.md) |
| `hta ping` | 探守护进程是否活着 | 无 | [`ping.md`](ping.md) |
| `hta serve` | 起常驻守护进程（命名管道 + 可选 HTTP） | 无 | [`serve.md`](serve.md) |
| `hta client <list\|add\|rotate\|rm>` | 给调用方登记 token 与权限档；rotate 换 token（立刻生效） | 写 `%HTA_HOME%\clients.json` | [`client.md`](client.md) |
| `hta token <show\|rotate>` | 看 / 换服务端那枚 token（只在没有 clients.json 时才是门禁；rotate 后要重跑 serve） | 写 `%HTA_HOME%\token` | [`token.md`](token.md) |
| `hta pack <子命令>` | 包安装/验签/签名/信任/吊销/建索引/远端搜索与安装 | 部分需要管理员或 `--allow-sandbox-change` | [`pack.md`](pack.md) |
| `hta doctor` | 环境体检（完整性、Office、LibreOffice、包、队列） | 无 | [`doctor.md`](doctor.md) |
| `hta mcp serve` | 给支持 MCP 的 harness 当工具服务端（stdio，5 个工具） | 由 op 的 tier 决定（工具参数 `allowWrite`/`allowDestructive`） | [`mcp.md`](mcp.md) |

另有若干隐藏命令（`--app-host`、`--worker-daemon`、`--app-once`、`--grant-and-launch`、`--session-probe`、`--provision-user`），它们是内核自己拉起子进程用的，**不是给调用方用的**，本文不展开。

## 2. 全局旗标

这些旗标对 `run` / `call` 生效（个别对其它命令也生效，见各页）：

| 旗标 | 作用 |
| --- | --- |
| `--allow-write` / `-w` | 允许 mutate 级 op（写单元格、改文档、移动鼠标键盘） |
| `--allow-destructive` | 允许 destructive 级 op（删表、覆盖保存、强杀进程等） |
| `--dry-run` | 只做授权与参数校验，不真正执行 |
| `--stop-on-error` | 一条失败就停（默认继续跑完剩余 ops） |
| `--keep-open` | 收尾时不结束本次拉起的应用进程（Excel/Chrome 留着，下次 attach 复用；默认收尾时回收） |
| `--via-pipe` | 不进程内执行，改走常驻守护进程的命名管道 `hta-v1` |
| `--via-http` / `--http` | 改走守护进程的 HTTP 通道（`POST /rpc`） |
| `--url <http://127.0.0.1:9325>` | HTTP 基址（默认取 `HTA_HTTP_URL`，再缺省 `http://127.0.0.1:9325`） |
| `--token <token>` | 指定 token（默认取 `HTA_TOKEN`，再取 `%HTA_HOME%\token`） |
| `--apps excel,word` | 只对 `serve`（无登记客户端时的包白名单）与 `client add`（该客户端的包白名单）生效；`run`/`call` 会忽略它 |
| `--pretty` | JSON 缩进输出 |

## 3. 授权三档

| 档位 | 谁来要求 | 放开方式 |
| --- | --- | --- |
| `read` | 默认 | 不用管 |
| `mutate` | op 的 `tier` 是 `mutate` | `--allow-write` |
| `destructive` | op 的 `tier` 是 `destructive` | `--allow-destructive` |

拿不准某个 op 属于哪档：`hta help excel.delete_sheet` 的 `tier` 字段就是答案。
被拒时的报错会直接说明缺哪面旗标，不会静默失败。

## 4. 三条执行通道与 token 身份

| 通道 | 怎么选 | 适用 |
| --- | --- | --- |
| 进程内（默认） | 不加 `--via-*` | 本地一次性任务，最快 |
| 命名管道 `hta-v1` | `--via-pipe` | 连续多次调用、要复用已起的 Office 进程 |
| HTTP | `--via-http` | 跨语言/跨进程（MCP 壳、其它机器上的客户端） |

- 两条守护进程通道都要先 `hta serve`；连不上时的报错分别是「连不上 … 的守护进程（先 hta serve --http）：…」与「连不上守护进程（管道 hta-v1，等了 N 秒）…」。
- 管道重连等待由 `HTA_PIPE_WAIT_MS` 控制（默认 180 000 ms），5 秒时会提示「守护进程暂时没响应，继续等…」。
- 有 `%HTA_HOME%\clients.json` 时，**token 就是身份**：`hta client add` 登记过的 token 只能碰登记过的包、只能到登记过的授权档；没登记过的 token 直接报「token 未登记」。没有这个文件时退回单 token 全权模式（本地开发的老用法）。

## 5. 输入格式与退出码

`run` 接受两种写法（JSON 允许 `//` 注释与尾逗号）：

```json
// 裸数组
[{ "op": "excel.open", "args": { "path": "a.xlsx" } }]
```

```json
// 信封
{ "ops": [ { "op": "excel.open", "args": { "path": "a.xlsx" } } ], "opts": {} }
```

退出码：

| 码 | 含义 |
| --- | --- |
| `0` | 全部成功（`--dry-run` 也算成功） |
| `1` | 用法错误/输入非法/连不上守护进程/`doctor` 的用法类失败 |
| `2` | 有 op 失败，或 `doctor` 查出问题，或 `discover` 没命中 |

## 6. 环境变量

| 变量 | 作用 | 缺省 |
| --- | --- | --- |
| `HTA_HOME` | 状态根目录（token、审计、锁、已装包） | `%LOCALAPPDATA%\hta` |
| `HTA_APPS` | 已装包目录（覆盖 `HTA_HOME\apps`） | 空 |
| `HTA_REPO` | 仓库根提示（`PdfConverter` 据此反推 `.tools\libreoffice` 等） | 自动探测 |
| `HTA_TOKEN` | 守护进程 token | 读 `%HTA_HOME%\token` |
| `HTA_HTTP_URL` | HTTP 基址 | `http://127.0.0.1:9325` |
| `HTA_PIPE_WAIT_MS` | 管道重连等待毫秒 | `180000` |
| `HTA_ATTACH_MS` | 附着已运行 Office 进程的等待毫秒（Excel 默认 25000，Word/PPT 上限 120000） | 按包 |
| `HTA_TRACE` | 打开适配器 TraceLine（打到 stderr） | 关 |
| `HTA_APP_INPROC` | 包在宿主进程内跑（不进 app-host 子进程，调试用） | 关 |
| `HTA_NO_PREWARM` | 跳过启动时预热 | 关 |
| `HTA_QUEUE` | 用户隔离模式的队列目录 | 见 `IsolatedWorker` |
| `HTA_SOFFICE` | 指定 LibreOffice 的 `soffice.exe` | 自动探测 |
| `HTA_WORKER` | 子进程标记：由宿主设成 `1`，不是给用户设的 | 内部 |

## 7. 状态目录里有什么

`%HTA_HOME%`（默认 `%LOCALAPPDATA%\hta`，本仓库脚本用 `.tools\hta`）下：

- `token` —— 守护进程 token（`hta serve` 首次会自动生成）；
- `audit.jsonl` —— 审计日志，一行一条，`hta audit` 读它；
- `policy.json` —— 授权策略；
- `clients.json` —— 登记过的调用方（`hta client`）；
- `apps\<包名>\` —— 已安装的包（`pack.json` + 适配器 dll + `signature.json`）。
- `keys\` —— 包签名的私钥（`<名字>.pk8`，DPAPI 加密、别外传；`hta pack protect` 加密旧明文）、公钥（`<名字>.pub`）、信任列表（`trusted\<keyId>.pub`）与吊销名单（`revoked.json`，`hta pack revoke` 写）；
- `remotes.json` —— 登记过的包远端（`hta pack remote`），`pack search` / `install-remote` 从这些本地目录或 http 地址取索引；
- `panic` —— 急停标记，存在时所有非 dry-run 的 op 都被拒（`hta panic` 置、`hta panic --clear` 解除）。
- `bin\` —— `scripts\hta.cmd` 把 `hta.exe` 复制到这里再跑（副本是 Medium 完整性，绕开沙箱里编译出来的 Low 标签）。
- `app\` + `install.json` —— `hta install` 装的本体与安装清单（`hta install --verify` 读它）。

仓库内还有一层本机辅助设施：**常驻执行器** `artifacts\runner\HtaRunnerFx.exe` + `artifacts\queue\`（任务/结果/心跳，均被 `.gitignore` 忽略）。
低完整性会话里要驱动 PS/Office 时，用 `scripts\submit-job.ps1` 把命令丢给它执行；设计与坑位见 [`../runner.md`](../runner.md)。

## 8. 出问题先跑 `hta doctor`

它一次性列出：完整性级别、守护进程在不在、Excel/Word/PowerPoint 的可执行文件与版本、LibreOffice、审计条数、已装包（含 op 数与授权）、排队中的请求。
`ok:false` 时逐条读 `problems`，比逐个命令试错快。
