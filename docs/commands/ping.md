# `hta ping`（2026-12-11）

> 一句话：**确认守护进程还活着**——发一条 `{"command":"ping"}`，原样打印回包。

## 1. 用法

```bat
hta ping              :: 走命名管道
hta ping --via-http   :: 走 HTTP
```

| 旗标 | 作用 |
| --- | --- |
| `--via-http` | 改走 HTTP（默认走命名管道 `hta-v1`） |
| `--url` / `--token` | HTTP 基址与凭据（同 `run`） |

## 2. 行为与输出

- 默认连命名管道 `hta-v1` 发一条 `{"command":"ping"}`；加 `--via-http` 则 POST 到 `/rpc`。
- 连上后把守护进程的回复原样打印到 stdout（一行 JSON）。
- **连不上会报错并返回退出码 1**，报错形如「连不上守护进程（管道 hta-v1，等了 N 秒）…」。
- 连上时**永远返回 0**，不解析回包内容（回包 `ok` 为 false 也算 0）。

## 3. 与 `/health` 的区别

| 探针 | 证明什么 |
| --- | --- |
| `hta ping` | 命名管道在、守护进程能收发一行 JSON |
| `GET /health` | HTTP 通道在（`{"ok":true,"service":"hta","pid":N}`） |

`serve` 里 HTTP 端口占用失败时进程仍活着：此时 `ping` 成功、`/health` 连不上，别据此判断守护进程挂了。

## 4. 常用写法

```powershell
if (-not (hta ping 2>$null)) { Start-Process scripts\hta.cmd -ArgumentList 'serve','--http' }
```

## 5. 坑位

- 等待时长受 `HTA_PIPE_WAIT_MS` 影响（默认 180 秒），脚本里探活建议先调小：`$env:HTA_PIPE_WAIT_MS='3000'`。
- 多个 `HTA_HOME` 各有一个管道名（同名 `hta-v1`，但监听属于各自进程），跨 `HTA_HOME` 的 ping 会连错进程。