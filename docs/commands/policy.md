# `hta policy` —— 看本机策略

```powershell
hta policy            # 人读：文件在哪、最大档位、禁了哪些 op / 能力
hta policy --json     # 给脚本读
```

它**只读**：策略文件永远要用户自己编辑。模型能给你建议，但不该能给自己放权。

## 策略文件

`%HTA_HOME%\policy.json`（默认 `%LOCALAPPDATA%\hta\policy.json`），不存在就全用默认值。四个字段：

| 字段 | 默认 | 作用 |
|---|---|---|
| `maxTier` | `mutate` | 最高授权档。`read` / `mutate` / `destructive`，命令行只能再收紧（`--allow-write` 不会突破它） |
| `denyOps` | 空 | 禁用的 op 全名，如 `["browser.eval", "excel.com"]` |
| `denyCapabilities` | 空 | 禁用的**能力类**，如 `["screen", "input"]`；任何用到该能力的 op 一律拒 |
| `callerCheck` | `off` | 管道调用方签名检查 `off` / `warn` / `require`（见 [serve.md](serve.md) §4） |

能力词表（`hta.app.json` 的 `capabilities` 与 `pack.json` 的 `caps` 共用）：
`com` / `uia` / `clipboard` / `fs` / `net` / `process` / `input` / `screen`。

```json
{
  "maxTier": "mutate",
  "denyOps": ["browser.eval"],
  "denyCapabilities": ["screen", "input"],
  "callerCheck": "warn"
}
```

## 三层关系

1. **包清单**（`hta.app.json`）声明这个包*需要*哪些能力；`pack.json` 每个 op 再声明自己用哪几个（`caps`）。
   op 需要而清单没声明 → 拒，提示改清单重装（`GatedAdapter.Authorize`）。
2. **资源级授权**（清单的 `grants.fs` / `grants.net`）限定具体目录与地址，实参超出范围就拒。
3. **本机策略**（`policy.json`）是最后一道：这台机器不许出现的能力，包清单声明了也不放行。
   例子：装了个 `capabilities: ["screen"]` 的截图包，但你这台机器上 `denyCapabilities: ["screen"]` —— 它一样跑不了。

三层的判断顺序是 策略 → 清单 → 资源；任何一层不过都不执行，错误信息里会写清是哪一层拒的。

## 拼错会报错，不会静默失效

`denyCapabilities` 里写了个不存在的名字（比如 `camera`），`OpEngine` 构造时就抛：

```
policy.json 的 denyCapabilities 里有不认识的能力：camera；可用：com / uia / clipboard / fs / net / process / input / screen
```

`hta doctor` 也会把它列为 `problems` 里的一项。理由：拼错的名字如果只是"没匹配上"，
用户会以为已经禁了、但其实什么都没发生——这是安全设置里最不能有的失败方式。

## 和 panic / 授权档的区别

| 手段 | 生效范围 | 谁改 |
|---|---|---|
| `--allow-write` / `--allow-destructive` | 这一次调用 | 命令行（人或模型可传，但受 `maxTier` 封顶） |
| `policy.json` | 这台机器长期 | 用户手改 |
| `hta panic` | 立刻，所有非 dry-run op | 任何人都能置，一次 `--clear` 解除 |
| `serve --apps` / `clients.json` | 谁来驱动、能碰哪些包 | 用户 |

## 实现位置

- `Policy`（含 `DenyCapabilities`、`Denied()`、`UnknownCapabilities()`）：`src\Hta.Core\Engine.cs` 顶部；
- 逐 op 检查 `CheckCapabilities`、构造时校验词表：`src\Hta.Core\Engine.cs` 的 `OpEngine`；
- 命令：`src\Hta.Cli\Program.cs` 的 `CmdPolicy`；
- 用例：`tests\Hta.Tests\Program.cs`「策略可禁用能力」「策略里把能力名拼错会在启动时报错」。
