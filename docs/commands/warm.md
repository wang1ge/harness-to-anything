# `hta warm`（2026-12-11）

> 一句话：**先把应用进程起好、把包加载好**——第一次调 Excel 要几十秒，预热之后第一个 op 就是热启动。

## 1. 用法

```bat
hta warm           :: 只起进程，立刻返回
hta warm --wait    :: 等到所有包都「能接活」再返回
```

## 2. 两种行为

不加 `--wait`：

```json
{"ok":true,"warmed":true,"waited":false,"hint":"只起了进程；要等到能接活请加 --wait"}
```

返回时只是**发出了预热请求**，不代表进程已就绪。

加 `--wait`：

```json
{ "ok": true, "waited": true, "ms": 8421, "apps": { "excel": true, "word": true, "ppt": true, "uia": true, "clipboard": true } }
```

`apps` 里每个包一个布尔：true 表示该包已能接活。**任一为 false 时 `ok:false`、退出码 2**。

## 3. 什么时候用

| 场景 | 做法 |
| --- | --- |
| 批量跑基准/任务前 | `hta warm --wait`，把冷启动成本挪到最前面 |
| 交互式反复试 op | 先 `hta warm`，之后每次 `call` 都快 |
| CI 一次性跑一条 | 不用预热，预热反而多花时间 |

配合守护进程更划算：`hta serve` 常驻时进程不会退出，预热一次长期有效。

## 4. 坑位

- 预热只对**能预热的包**有效；纯剪贴板包本来就快，`apps` 里照常列出 true。
- 低完整性会话里 Excel 进程可能起不来或立刻崩，`--wait` 会一直等到超时并给 false——先 `hta doctor` 看 `integrity`。
- `--wait` 的 `ms` 是**总耗时**，不是每个包单独计时；想知道谁慢，看日志里各包的预热行。