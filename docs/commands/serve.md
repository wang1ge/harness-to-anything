# `hta serve`（2026-12-11）

> 一句话：**常驻守护进程**——命名管道 `hta-v1` 与可选 HTTP 两个口子，Office 进程与已加载的包只起一次，后续调用都很快。

## 1. 用法

```bat
hta serve [--http] [--port 9325] [--allow <read|mutate|destructive>] [--apps excel,word] [--prewarm] [--keep-open] [--caller-check off|warn|require]
```

| 旗标 | 作用 |
| --- | --- |
| `--http` | 同时开 HTTP 通道（不开就只有命名管道） |
| `--port` | HTTP 端口，默认 `9325` |
| `--allow` | **服务端授权上限**：客户端就算请求更高也会被降到这里 |
| `--apps` | 只加载这些包；有 `clients.json` 时还兼作未登记客户端的兜底白名单 |
| `--prewarm` | 一起来就把 Office 全拉起并等它们能接活（默认**不预热**：不写这个旗标就谁也不启动，省内存；设了 `HTA_NO_PREWARM` 则一律不预热） |
| `--keep-open` | 退出时保留已拉起的 Excel/Chrome，下次调用 attach 复用（默认退出时回收） |
| `--caller-check` | 管道调用方签名检查，三档见 §4；不写就跟随 `policy.json` 的 `callerCheck`（默认 `off`） |

启动时 stderr 打印：

```
hta 守护进程已启动（管道 hta-v1，HTTP 127.0.0.1:9325）。Ctrl+C 退出。
token 文件：…\token
日志：…\serve.log
授权上限：mutate（客户端写更高也会被降到这里）
```

`Ctrl+C` 退出（默认会先回收 Office 进程与 STA 线程；带 `--keep-open` 则只停守护进程、保留应用进程供下次复用）。HTTP 端口被占用时不退出，只打印「HTTP 通道没起来（端口 9325）：…」，管道通道照常可用。

## 2. 两个通道

### 命名管道 `hta-v1`

- 一行一个 JSON 请求、一行一个 JSON 回复（`Wire.Line`，以 `\n` 结尾）。
- 客户端 `--via-pipe` 用它；重连等待由 `HTA_PIPE_WAIT_MS` 控制（默认 180 000 ms）。
- 支持命令：`run` / `apps` / `help` / `ping` / `shutdown`。

### HTTP

- `POST /rpc`：body 是一条 `WireRequest` JSON，回复同 `run` 结构。
- `GET /health`：`{"ok":true,"service":"hta","pid":N}`。
- **Host 头必须是 `127.0.0.1:<port>` 或 `localhost:<port>`**，否则 403 `{"ok":false,"error":"bad_host"}`（防 DNS rebinding）。
- 其它方法/路径 404 `error:"not_found"`；空 body 400 `error:"empty_body"`。
- 鉴权：`X-HTA-Token` 头，或 body 里的 `token` 字段。

调用示例：

```powershell
$token = Get-Content .tools\hta\token -Raw
Invoke-RestMethod http://127.0.0.1:9325/rpc -Method Post -Headers @{ 'X-HTA-Token' = $token.Trim() } `
  -ContentType 'application/json' -Body (@{ command = 'run'; ops = @(@{ op = 'excel.info' }) } | ConvertTo-Json -Depth 5)
```

## 3. 身份与授权

- 没有 `clients.json`：单 token 全权模式（本地开发用法），token 不匹配时回「token 不匹配，请读取 …\token」。
- 有 `clients.json`：token 即身份，只能碰登记过的包、到登记过的档；未登记 token 回「token 未登记。运行 hta client add <名字> 生成一个，或用 hta client list 查看」。
  - 注意这个表是**全部**身份来源：`clients.json` 存在时，连 serve 自己 `token` 文件里那个 token 也不在表里、同样被拒。要留一个全权身份就先 `hta client add` 再把它换给 serve。
- **热更新**：`clients.json` 每次请求都会重读，`hta client add / rotate / rm` 立刻生效、不用重启；读坏或读成空表时沿用上一份，不会放宽成单 token 模式。换服务端那枚 token 是另一回事（`hta token rotate`），它不会热更新，要重跑 serve——见 [`token.md`](token.md)。
- 服务端 `--allow` 是**上限**，与客户端请求取更小者。

## 4. 管道调用方签名（`--caller-check`）

管道用的是**共享 token**：同一用户下任何进程，只要读到 `%LOCALAPPDATA%\hta\token`（或 clients.json 里发给它的 token）就能驱动桌面应用。token 回答不了「是谁在读」，进程身份可以——管道服务端能拿到对端的 pid，顺着 pid 取映像路径，再用 `WinVerifyTrust` 验它的 Authenticode 签名。

| 档位 | 行为 |
| --- | --- |
| `off`（默认） | 不查，和以前完全一样（本机脚本、`dotnet xxx.dll` 这类没签名的调用方照常可用） |
| `warn` | 查，把 `管道调用方：pid=… 路径（签名结论）` 写进 `serve.log`，**仍然放行** |
| `require` | 没有可验证签名的调用方直接拒，回 `{"ok":false,"error":"调用方没有可验证的 Authenticode 签名，被 policy 拒了：pid=… 路径（…）。…"}` |

- 只认**嵌在文件里**的签名。靠系统 catalog 签名的系统程序（`powershell.exe`、`notepad.exe`）文件本身没签名，`require` 下会被拒——它们确实没有「这个程序自己的签名」，作为调用方判据不该算过。
- 拼错的档位直接报「不认识的 callerCheck 档位「…」；可用：off / warn / require」并退出，不会静默降级成 `off`。
- 结论**只用 WinVerifyTrust**（`WINTRUST_ACTION_GENERIC_VERIFY_V2`，`WTD_REVOKE_NONE`：不做联网吊销检查，离线机器也能用）；证书 Subject/指纹只用来展示，不做白名单。
- HTTP 通道没有这层检查（客户端进程不可见），它靠 token + Host 头；要更强就在前面套本机反代并做你的鉴权。
- 实测（2026-12-14，`artifacts\tmp\caller-e2e2.ps1` 经 Medium 队列跑）：`require` 下 PowerShell 客户端被拒、日志同时有「管道调用方」与「按 callerCheck 拒绝」；`warn` 下同一条连接放行、日志只有前者；不写参数时日志里没有调用方行。

## 5. 坑位

- 守护进程里的 COM 对象必须在**同一个 STA 线程**上创建与回收（`StaDispatcher`）；自己写客户端时别试图跨进程复用 RCW。
- 端口被占时 HTTP 静默失败但进程活着——`hta ping` 只证明管道在，想确认 HTTP 得直接打 `/health`。
- 一个 token 文件对应一个守护进程；换 `HTA_HOME` 就换了一个 token 与日志。
- 低完整性会话能起守护进程，但驱动 Office 仍会失败：先 `hta doctor`。