# `hta mcp serve` —— 把 HTA 变成 MCP 工具

> 一句话：`hta mcp serve` 在 stdio 上跑一个 MCP（Model Context Protocol）服务端，把 91 个 op 收成 **5 个工具**。
> Claude Code / Claude Desktop / Codex 这类支持 MCP 的 harness 配一次，就能自己发现 op、自己填参数、自己跑任务，不用先把 op 清单塞进 prompt。

## 1. 为什么不把 91 个 op 铺成 91 个工具

工具定义本身也吃 context。91 个 op 的描述 + 参数 schema 大概 10K token，每轮都在；而且模型只能「盲选」一个名字，参数照样要猜。
所以这里只暴露 5 个工具，把「有哪些 op、参数怎么填」变成**可以按需查询的数据**：

| 工具 | 做什么 | 关键参数 | 返回 |
| --- | --- | --- | --- |
| `hta_apps` | 列出已装包：op（带档位）、配方、注意事项、授权范围 | 无 | `{apps:[{app,title,transport,ops:["excel.read:read"...],recipes,gotchas,limits,...}]}` |
| `hta_help` | 查一个 op 或一个包的说明与示例 | `topic`（`excel.chart` 或 `excel`） | op 的 `tier/layer/desc/params/example` |
| `hta_discover` | 在 Excel 对象模型目录里检索类型与成员 | `app`、`query`、`limit` | 类型/成员/常量值（如 `XlChartType.xlColumnClustered = 51`） |
| `hta_run` | 执行一批 op（按顺序） | `ops`、`allowWrite`、`allowDestructive`、`dryRun`、`stopOnError` | 与 `hta run` 相同的 `{ok,results,cost}` |
| `hta_doctor` | 体检：完整性、守护进程、Office/LibreOffice、包与队列 | 无 | `{ok,facts,problems,...}` |

典型对话是三步：`hta_apps` 看有什么 → `hta_help` 看某个 op 怎么填 → `hta_run` 跑起来。

## 2. 接进 harness

服务端是 stdio、一行一条 JSON-RPC 2.0 消息，所以任何 MCP 客户端都能接。

Claude Code：

```powershell
claude mcp add hta -- hta mcp serve
```

Claude Desktop / 其它写 `mcpServers` 的客户端（`claude_desktop_config.json`）：

```json
{
  "mcpServers": {
    "hta": { "command": "hta", "args": ["mcp", "serve"] }
  }
}
```

Codex（`~/.codex/config.toml`）：

```toml
[mcp_servers.hta]
command = "hta"
args = ["mcp", "serve"]
```

如果 `hta` 不在 PATH 上，或者要用仓库里的包装器（会自动把 exe 复制到 `%LOCALAPPDATA%\hta\bin`）：

```json
{
  "mcpServers": {
    "hta": {
      "command": "powershell",
      "args": ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "C:\\path\\to\\scripts\\hta.cmd", "mcp", "serve"]
    }
  }
}
```

**完整性提醒**：Office 与浏览器只能在普通用户（Medium）下驱动。仓库目录带 Low 标签，直接从 `src\Hta.Cli\bin\...\hta.exe` 起进程会被压到 Low——要么用 `scripts\hta.cmd`（复制到 `%LOCALAPPDATA%`，不带标签），要么先 `icacls <exe> /setintegritylevel M`。`hta_doctor` 的 `facts` 里会直接写 `integrity=...`。

## 3. 授权映射

命令行上靠 `--allow-write` / `--allow-destructive`，MCP 里靠布尔参数，语义完全一致：

| 工具参数 | 等价命令行 | 放开的档位 |
| --- | --- | --- |
| （都不给） | 默认 | `read`：只读 op（读单元格、快照、`text`） |
| `allowWrite: true` | `--allow-write` | `mutate`：写单元格、填表单、保存 |
| `allowDestructive: true` | `--allow-destructive` | `destructive`：删除、覆盖、`browser.eval`、强杀 |

档位不够时 op 不会跑，返回里写明缺什么：

```
op browser.eval 需要 destructive 授权，当前仅 read。加 --allow-write 或 --force 重试
```

模型看到这句就会补参数重试——这比「静默失败」或「直接执行」都安全。

## 4. 错误怎么回

两类错误分开走，别混：

| 情况 | 回法 | 模型该做什么 |
| --- | --- | --- |
| 工具内部失败（op 报错、参数不对、找不到文件） | `result.content[0].text` + `"isError": true` | 读文本，改参数重试。连接不断 |
| 协议层错误（坏 JSON、未知方法、批量请求） | `error.code`：`-32700` / `-32600` / `-32601` / `-32602` / `-32603` | 这是客户端写错了，不是任务失败 |

`tools/call` 里 op 的失败一律走 `isError`，**不会**把整条连接弄断：一个任务跑砸了，模型还能接着调下一个。

## 5. 实测（2026-12-12 00:25，Medium，仓库构建）

用 6 条消息喂给 `hta.exe mcp serve`：

| 消息 | 结果 |
| --- | --- |
| `initialize` | `protocolVersion=2025-06-18`、`capabilities.tools.listChanged=false`、`serverInfo.name=hta`、带中文 `instructions` |
| `tools/list` | 5 个工具，`inputSchema` 齐全（`hta_run` 的 `ops` 是数组，元素 `{op,args}`） |
| `tools/call hta_apps` | 真实载荷：7 个包 / 91 op / 每条 op 带档位 |
| `tools/call hta_run {"ops":[{"op":"browser.status"}]}` | `ok=true`，返回 `running/profile/...` |
| `tools/call hta_run {"ops":[{"op":"browser.eval",...}]}`（只读） | `ok=false`，`error="op browser.eval 需要 destructive 授权，当前仅 read..."` |
| `tools/call nope` | `error.code=-32602`、`message="未知工具 nope。可用：..."` |
| `ping` | `result={}` |

单测覆盖同一批语义（`tests/Hta.Tests/Program.cs` 的 `McpTests`，5 项）：协议版本与能力、工具列表与 schema、中文不转义、工具报错/抛异常转 `isError`、未知方法/坏 JSON/通知/批量请求。

## 6. 边界

- 只做 **tools**：没有 `resources` / `prompts` / `sampling`，也没有服务端主动推送（`listChanged=false`）。
- stdio 一次一行：消息里不能有裸换行；请求不分批（收到数组回 `-32600`）。
- 单进程服务：一个 harness 实例起一个 `hta mcp serve`，别多个客户端抢同一个 stdio。
- 会话结束默认会回收自己拉起的 Excel/Chrome；起服务时带 `--keep-open`（`args: ["mcp","serve","--keep-open"]`）则保留进程供下次 attach 复用，关不关由用户决定。
- op 的执行语义与 `hta run` 完全一致（同一套 registry/engine/审计/幂等），所以「MCP 能做的事」就是「op 能做的事」，不会多也不会少。

## 7. 和 CLI 的关系

同一批 op 三条入口，选一个顺手的：

| 入口 | 适合 |
| --- | --- |
| `hta call` / `hta run` | 人调试、脚本化、CI |
| `hta mcp serve` | 支持 MCP 的 harness（工具自动发现） |
| `skills/hta/SKILL.md` | 只支持「技能/提示词文件」、不做 MCP 的 harness（把同样的流程写成文档） |