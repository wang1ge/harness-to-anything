# `hta panic`（2026-12-14）

> 一句话：**人不在键盘前时的一根急停绳**——置一个标记文件，之后所有非 dry-run 的 op 立刻被拒；删掉文件（或 `--clear`）就恢复。

## 1. 为什么不是热键

早期设计里把它叫「panic 热键」。落地时做成了**命令 + 标记文件**：

- 全局热键要 `RegisterHotKey` 挂在某个窗口/线程上，还得常驻；沙箱里注册不上，`serve` 重启后也没了。
- 标记文件对所有通道都生效——进程内 `run`、`--via-pipe`、`--via-http`、MCP、执行器队列里的任务，全都在引擎的同一个入口检查。
- 用户自己 `del %HTA_HOME%\panic` 就等于解除，不需要记得命令。

真要在键盘上急停，`hta panic`（或者直接删文件）和热键只差一次回车。

## 2. 用法

```bat
hta panic                        :: 置标记（不写原因）
hta panic --reason "AI 在乱改表"  :: 置标记并记下原因（会出现在报错里）
hta panic --clear                :: 解除（本来没有就返回「本来就没有 panic 标记」）
```

- 标记文件：`%HTA_HOME%\panic`（默认 `%LOCALAPPDATA%\hta\panic`，本仓库脚本用 `.tools\hta\panic`）。
- 内容四行纯文本，人可读：`ts=` / `pid=` / `reason=` / 一行 `#` 注释。
- 重复置标记会覆盖（换成新的时间与原因）。

## 3. 被拦下来是什么样

```json
{"ok":false,"results":[{"i":0,"status":"error","op":"clipboard.read",
  "error":"已按 panic 要求中止（AI 在乱改表）。处理完加 hta panic --clear 再继续","ms":7}]}
```

- 拦在**每个 op 开始执行之前**：已经在跑的 op 不会被打断（一个 `excel.open` 卡在冷启动里，照样等它返回）。
- `--dry-run` 放行：只做授权与参数校验，不动应用——排查「本来会做什么」时不用先解标记。
- 报错用的是普通 `OpException`，所以 `--stop-on-error` 的语义不变；默认继续跑完剩余 op 时，每一条都会被拒（都带同一段原因）。

## 4. 和其它安全开关的关系

| 开关 | 粒度 | 谁改 | 用途 |
| --- | --- | --- | --- |
| `--allow-write` / `--allow-destructive` | 单次请求 | 调用方 | 这次允不允许改 |
| `policy.json` 的 `maxTier` / `denyOps` / `denyCapabilities` | 本机长期 | 用户手改 | 这台机器永远不许做什么（见 [`policy.md`](policy.md)） |
| `hta panic` | 本机长期，一键解除 | 用户 | 现在立刻停，别等下一条请求 |

三者是叠加的：panic 只加一条「全部拒绝」，不改授权档，也不写策略文件。

## 5. 实现位置

- `src/Hta.Core/Panic.cs`：`IsSet()` / `Describe()` / `Raise(reason)` / `Clear()`。
- `src/Hta.Core/Engine.cs`：`RunCoreAsync` 解析出 op 规格之后、真正执行之前检查一次（`exec.script` 宏与普通 op 共用这个入口）。
- `src/Hta.Cli/Program.cs`：`CmdPanic`，帮助文本里有一行。
- 测试：`tests/Hta.Tests/Program.cs` 的「panic 标记：置上以后 op 全拒，dry-run 仍能看，清掉恢复」——置标记、dry-run 放行、清掉恢复、重复清返回 false 全钉住。
