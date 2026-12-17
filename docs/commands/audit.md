# `hta audit`（2026-12-11，2026-12-14 补参数与重放）

> 一句话：**看审计日志的尾巴，必要时把某一条原样再跑一遍**——每次 `run`（或 `call`）一行，记下授权档、是否 dry-run、总耗时、每条 op 的结局，以及**脱敏后的参数**。

## 1. 用法

```bat
hta audit [--limit N]            :: 看最后 N 条（默认 20）
hta audit --request 3            :: 把倒数第 3 条还原成请求 JSON，不执行
hta audit --replay 3             :: 把倒数第 3 条真的再跑一遍
```

- `--limit` 默认 20（`TakeLast` 取尾部）；给 0 或负数也按 1 条算。
- 没有审计文件时打印「(还没有审计记录)」并返回 0。
- 输出是**原始 JSONL 行**（不解析、不美化），可以直接管道给 `ConvertFrom-Json`。
- `--request N` / `--replay N` 的 N 是**倒数序号**：`1` 是最后一条。越界报「没有第 N 条审计记录」。
- `--replay` 会沿用记录里的 `consent`，仍可追加 `--dry-run` / `--stop-on-error` / `--keep-open` 覆盖。

## 2. 一条记录长什么样

```json
{"ts":"2026-12-14T01:57:16.1726878+08:00","consent":"read","dry":false,"stopOnError":false,"ms":153,"layer":"L1","ok":true,
 "ops":[{"op":"clipboard.read","status":"ok","ms":153,"error":null,
         "args":{"format":"text"},"redacted":false,"truncated":false}]}
```

| 字段 | 含义 |
| --- | --- |
| `ts` | 本地时间，ISO 8601（带偏移） |
| `consent` | 本次请求的授权档：`read` / `mutate` / `destructive` |
| `dry` / `stopOnError` | 是不是 `--dry-run` / `--stop-on-error` |
| `ms` / `layer` | 整批耗时、实际用到的最高隔离层（L0/L1/L2） |
| `ok` | 整批是否全成功 |
| `ops[]` | 每条 op 的 `op` / `status` / `ms` / `error` / `args` / `redacted` / `truncated` |

参数的处理规则：

- **敏感键脱敏**：键名含 `token` / `password` / `secret` / `apikey` / `authorization` / `cookie` / `credential` / `private_key` / `access_key` 等（不区分大小写）时，值一律记成 `"***"`，并给该条打 `"redacted":true`。
- **长参数截断**：单条参数超过 8000 字符时，只留前 8000 字符 + 「…（已截断）」，并给 `"truncated":true`。
- 脱敏与截断的记录**拒绝重放**（`--replay` 直接报错），否则等于拿 `***` 或半截参数去调接口——宁可让人重跑原始命令。

## 3. 常用查法

```powershell
# 最近的失败
hta audit --limit 200 | % { $_ | ConvertFrom-Json } | ? ok -eq $false

# 谁在这台机器上用了 destructive
hta audit --limit 500 | % { $_ | ConvertFrom-Json } | ? consent -eq 'destructive'

# 昨天那条 excel 批跑，参数到底是什么（脱敏后）
hta audit --request 4

# 复现一条读操作（写操作请先看 --request 再决定）
hta audit --replay 4 --dry-run
hta audit --replay 4

# 今天一共多少条
(Get-Content .tools\hta\audit.jsonl).Count
```

## 4. 坑位

- 文件是**追加写**、没有轮转；长期跑要自己归档。
- 一行对应**一次请求**（不是一次 op）；`ops[]` 里才是逐条明细。
- 审计写入失败是**静默忽略**的（`Audit.Write` 里 `catch` 只吞不报），日志缺一条不代表 op 没执行；排查时设 `HTA_TRACE=1`，会多打一行「[audit] 这条没记上：…」。最常见的失败原因是 `HTA_HOME` 指向了没有写权限的目录。
- `--replay` 只还原 **op 与参数**，不还原当次的 token 身份与应用白名单；服务端 `--allow` / `clients.json` 的限制照常生效。
- `--limit` 只影响显示条数，不会改动日志。
