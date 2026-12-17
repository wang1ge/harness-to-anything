# HTTP 通道（给沙箱里的大模型用）

`hta serve --http` 在命名管道之外，再开一个只绑 `127.0.0.1` 的 HTTP 端口。
传输方式变了，协议没变：进去一行 wire JSON，出来一行 wire JSON，
`WireRouter` 是同一个——所以 COM 线程亲和、预热、授权检查与管道模式完全一致。

存在的理由只有一个：**沙箱里的 harness 进程碰不到用户的命名管道，但能连 127.0.0.1。**
没有这个通道，被沙箱的 AI 只能退回去做屏幕点击。

## 启动

```powershell
# 普通 PowerShell（不是沙箱）
.\scripts\hta.cmd serve --http --allow read
```

- `--http`：同时开 HTTP（默认端口 9325，`--port N` 改）
- `--allow read|mutate|destructive`：**服务端授权上限**。客户端请求里 consent 再高，
  到这里也会被压到这一级，引擎会逐条报「需要 mutate 授权，当前仅 read」。
  不给就是全开（和管道模式一致，管道靠 ACL 保护）。
- `HTA_HTTP_URL`：客户端默认目标，默认 `http://127.0.0.1:9325`
- 状态目录：`HTA_HOME` 决定 token/日志/注册表位置；不给就是 `%LOCALAPPDATA%\hta`

## 端点

| 方法与路径 | 用途 |
| --- | --- |
| `GET /health` | 探活：`{"ok":true,"service":"hta","pid":1234}` |
| `POST /rpc` | 一条 wire JSON（`{"command":"run","ops":[...]}`） |

```powershell
curl.exe http://127.0.0.1:9325/health
curl.exe -X POST http://127.0.0.1:9325/rpc ^
  -H "X-HTA-Token: <token>" -H "Content-Type: application/json" ^
  -d "{\"command\":\"apps\"}"
```

CLI 直接走 HTTP：

```powershell
.\scripts\hta.cmd ping --via-http
.\scripts\hta.cmd run examples\excel-basic.json --allow-write --via-http
.\scripts\hta.cmd run task.json --via-http --url http://127.0.0.1:9400
```

## 鉴权

两条路二选一，都必须匹配 `%HTA_HOME%\token` 的内容：

- 请求头 `X-HTA-Token: <token>`（HTTP 客户端用这个）
- 请求体里的 `"token": "<token>"`（wire 协议本来的位置）

token 不匹配返回 HTTP 200 + `{"ok":false,"error":"token 不匹配..."}`，
不区分「没带」和「带错了」。token 文件权限是当前用户可读，别的用户进程连不上回环端口
也读不到文件，所以它挡的是同机其他普通进程和浏览器里的页面（它们拿不到 token）。

## 每个调用方一个身份（clients.json）

单 token 只适合「本地 CLI 一个用户」。当 harness 跑在沙箱里、或者你想让 Qoder 只能碰 Excel，
就需要按调用方区分。`%HTA_HOME%\clients.json` 一旦存在，token 就变成身份：

```powershell
# Medium 窗口里，替每个 harness 发一个 token
.\scripts\hta.cmd client add qoder --apps excel --allow read
.\scripts\hta.cmd client add claude --apps excel,word --allow mutate
.\scripts\hta.cmd client list
```

调用方自己带 token：`--token <token>` 或环境变量 `HTA_TOKEN`（不写则读 `%HTA_HOME%\token`，
那是单 token 全权模式）。服务端只认 clients.json 里登记过的 token，没登记的一律
`token 未登记`。

两层限制，都取更严的那个，而且客户端参数只能在服务端划定的范围内收紧，不能自己放宽：

| 谁 | 限制什么 | 写在哪 |
|---|---|---|
| 客户端身份 | 能碰哪些应用（`--apps`） | clients.json 的 `apps` |
| 客户端身份 | 最高授权（`--allow`） | clients.json 的 `allow` |
| 服务端 | 所有客户端的总上限（`--allow`） | `serve --allow` |
| 服务端 | 没登记客户端时的兜底白名单（`--apps`） | `serve --apps` |

实现要点：broker 收到 `run` 后，用 token 找到 profile，**覆盖**（不是合并）
`request.opts.allowedApps`，所以请求体里自填 `allowedApps` 无效；`consent` 先被
profile.allow 压低，再被 serve 的 `--allow` 压低。引擎在 Resolve 之后、执行之前检查白名单，
未开放的应用返回 `本服务未开放应用 excel（允许：word）`，模型只看得见这条错误，看不见别的应用。

## 安全边界（写清楚，别含糊）

- 只绑 `127.0.0.1`，且校验 `Host` 头只接受 `127.0.0.1:{port}` / `localhost:{port}`，防 DNS rebinding。
- 不是 TLS：回环流量不出机器。要跨机器用，请自己套 SSH 隧道或反向代理，别把端口暴露到 `0.0.0.0`。
- 没有 CORS 头：浏览器页面读不到响应；但页面**能发** POST（简单请求），
  所以 token 是最后一道锁 —— 这也是不把 token 放进 URL 的原因。
- `--allow` 是纵深防御：给 harness 的常驻服务只开 `read`，要写的时候再单独起一个 `mutate` 的。

## 连接复用与超时（2026-12-14）

一条 TCP 连接可以连发多个请求，省掉「每单都重新握手」：

- HTTP/1.1 默认保活，HTTP/1.0 默认关闭；`Connection: close` / `Connection: keep-alive` 能改掉这个默认。响应头里会如实回 `Connection: keep-alive` 或 `close`。
- 空闲多久算完：首单读头给 **10 秒**、一条已建立的连接上等下一单给 **30 秒**、读请求体给 **120 秒**；超时就当对端走了，安静关掉，不再占着处理任务。
- 一条连接最多处理 **200** 个请求就主动换一条，避免某个客户端把连接当永久租约。
- 请求头解析抽成了 `HttpFraming.Parse` / `HttpFraming.ResponseHead`（`src/Hta.Core/Broker.cs`，纯函数），所以「1.1 默认保活、1.0 默认关、Connection 覆盖」这些规则有单测，不用起端口去试。

实测（2026-12-14，`artifacts/tmp/http-keepalive-probe.ps1`）：同一条 socket 上依次发 `GET /health`、两个 `POST /rpc {"command":"ping"}`、再一个带 `Connection: close` 的 `POST`，四次都是 `200`，前三次响应头 `keep-alive`、第四次 `close` 且连接被关；中间插入一个「只发半行请求头就断开」的连接，不影响后续探活。

## 已知限制

- 请求之间仍然严格串行（一条连接内部保活，但多个连接共用同一个 STA 线程与同一批适配器）。
- 没有流式进度、没有取消：一个长请求会占住 STA 线程，后续请求排队。
- 预热还没完成时，第一条 `run` 会排在预热后面等（ping 不受影响）。

## 验证过的

2026-12-08，Low 完整性沙箱内（Excel 本身跑不起来，但通道可验）：

- `GET /health` → `{"ok":true,"service":"hta","pid":3004}`
- `POST /rpc {"command":"ping"}` → `pong`
- 错 token → `{"ok":false,...,"error":"token 不匹配..."}`
- 服务端 `--allow read` + 客户端 `--allow-write` 跑 `examples\excel-basic.json`：
  6 个 op 全部被拒，错误为「需要 mutate 授权，当前仅 read」，`excel.read` 真正执行并返回
  「当前没有打开的工作簿」——说明请求确实到达了 STA 线程上的适配器。
- 客户端身份（`hta client add qoder --apps excel --allow read` / `wordy --apps word`）：
  未登记 token → `token 未登记`；`wordy` 请求 `excel.info` → `本服务未开放应用 excel（允许：word）`；
  `qoder` 请求 `excel.info` → 通过白名单，报「当前没有打开的工作簿」（Low 沙箱里 Excel 起不来）。