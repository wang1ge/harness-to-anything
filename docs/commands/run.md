# `hta run`（2026-12-11）

> 一句话：**一个文件描述一串 op，一次调用跑完**——CI、基准、给 AI 的任务脚本都用它。

## 1. 用法

```bat
hta run <任务文件> [旗标]
hta run -            :: 从 stdin 读
```

```powershell
'[{"op":"excel.info"}]' | hta run -
```

不给文件也不从 stdin 传时，报「没有输入。用 hta run ops.json，或把 JSON 从 stdin 传进来」。

## 2. 输入格式

裸数组：

```json
[
  { "op": "excel.open", "args": { "path": "a.xlsx" } },
  { "op": "excel.read", "args": { "range": "A1:C10" } }
]
```

信封（可带 `opts`）：

```json
{
  "ops": [
    { "op": "excel.open", "args": { "path": "a.xlsx" } },
    { "op": "excel.read", "args": { "range": "A1:C10" }, "expect": { "cell": "B2", "equals": 42 } }
  ],
  "opts": {}
}
```

- JSON 允许 `//` 注释与尾逗号（解析用 `CommentHandling=Skip` + `AllowTrailingCommas`），所以任务文件顶部可以写验收说明。
- 数组为空时明确报错：「ops 是空的：run 需要 `[{op,args}, ...]` 这样的数组；单个 op 也要包在 `[ ]` 里」。
- 非 JSON 报「输入不是合法 JSON：…」。
- `expect` 只支持三种：`file_exists`、`cell` + `equals`、`cell` + `matches`，其余形式会记成 `skipped: 无法识别的 expect 形式`。

## 3. 旗标

| 旗标 | 作用 |
| --- | --- |
| `--allow-write` / `-w` | 允许 mutate 级 op |
| `--allow-destructive` | 允许 destructive 级 op |
| `--dry-run` | 只校验不执行 |
| `--stop-on-error` | 一条失败就停（默认继续） |
| `--keep-open` | 收尾不结束拉起的应用进程（Excel/Chrome 留着，下次 attach 复用；默认关掉）。应用包走 `--app-host` 子进程时会透传 `HTA_KEEP_OPEN=1`，子进程收尾也不 Quit |
| `--via-pipe` / `--via-http` | 改走守护进程（先 `hta serve`） |
| `--url <地址>` / `--token <token>` | 守护进程通道的地址与凭据 |
| `--pretty` | JSON 缩进 |
| `--no-spill` | 大结果也原样放进响应（默认 >256 KB 落盘并返回路径，见 §4） |

> `--apps` 在这个命令上**不生效**（只服务 `serve` 与 `client add` 的白名单）。

## 4. 输出

```json
{
  "ok": true,
  "results": [
    { "i": 0, "status": "ok", "op": "excel.open", "data": { "book": "a.xlsx", "sheet": "Sheet1" }, "ms": 921 },
    { "i": 1, "status": "ok", "op": "excel.read", "data": { "rows": [[1, 2], [3, 4]] }, "ms": 412 }
  ],
  "cost": { "ms": 1834, "ops": 2, "failed": 0, "layer": "L0", "estTokens": 512 }
}
```

- `status` 取 `ok` / `dry` / `error` / `skipped`；失败的那条带 `error`，带 `expect` 的任务会回填一条期望说明。
- `replayed:true` 表示这次没真执行，返回的是同一幂等键第一次的结果。
- `ok` 是整体结论：任一 op 失败即 `false`，此时退出码 2。

### 大结果落盘

单条 op 的 `data` 超过 **256 KB** 时（截图转 base64、整表读取都在这个量级），响应里不再原样塞它，而是：

```json
{
  "spilled": true,
  "op": "excel.read",
  "bytes": 1839204,
  "path": "C:\\Users\\demo\\AppData\\Local\\hta\\results\\20261214-141233-excel-read-21184-1.json",
  "preview": "{\"rows\":[[1,2],...",
  "note": "结果 1839204 字节，超过 262144 字节的阈值，已落盘。完整内容读上面的 path；要原样塞进响应就加 --no-spill（或把 HTA_SPILL_BYTES 调大）"
}
```

- 落盘目录 `%HTA_HOME%\results`，文件名带时间、op、进程号和序号，同一秒连跑也不会覆盖；**不会自动清理**，自己按需删。
- `preview` 是最多 2048 字符的 JSON 文本片段，够看结构。
- 阈值：`HTA_SPILL_BYTES=<字节>` 改，`0` 表示整体关掉；单次请求用 `--no-spill`。
- `expect` 仍然拿**完整** data 比对，落盘只影响怎么交给你。

## 5. 示例

```bat
:: 只读，跑完给 agent 读结果
hta run examples\benchmarks\01-excel-clean.json

:: 写盘操作要显式授权
hta run my-task.json --allow-write --pretty

:: 先看一遍审计会怎么记、参数对不对
hta run my-task.json --dry-run --allow-write
```

基准脚本的调用方式（带全部授权、超时由脚本自己管）：

```powershell
Start-Process scripts\hta.cmd -ArgumentList 'run', $file, '--allow-write', '--allow-destructive', '--pretty'
```

## 6. 宏：`exec.script`

一次调用里按顺序跑一串 op，后面的步骤引用前面步骤的结果——长流程不用由模型逐步编排（少几轮往返，也少几次应用启动开销）。

```json
[
  {"op":"exec.script","args":{"steps":[
    {"id":"o","op":"excel.open","args":{"path":"C:\\work\\a.xlsx"}},
    {"op":"excel.read","args":{"range":"A1:C10"}},
    {"op":"excel.write","args":{"range":"E1","values":[["来自第 2 步"]]}}
  ]}}
]
```

- **变量**：`${1.字段}`（按下标，从 1 起）或 `${id.字段}`（步骤带 `"id":"o"` 时按名字）引用前面步骤的 `data`；`${last}` 是上一步。整串占位保留原类型（数字还是数字、数组还是数组），混在字符串里按文本替换。
- **结果**：`data.steps` 是每步的 `{step,id,op,status,data|error}`；整体 `ok=false` 时 `error` 点名「第 N 步 xxx 失败（前 N-1 步已完成）」。
- **授权**：`exec.script` 本身要 mutate；每个步骤再按自己的档位逐条检查，所以有写操作的宏要 `--allow-write`。
- **失败即停**：某步失败后面的步骤不跑，避免半成品继续被改。
- **不支持**：宏里不能再套 `exec.script`；变量只能引用本宏前面步骤的结果。

## 7. 坑位

- **相对路径**：`excel.picture` 之类的 op 会把路径 `GetFullPath`，但任务文件里的相对路径是相对**当前工作目录**，不是任务文件所在目录；基准脚本因此都先 `Set-Location` 到仓库根。
- **授权不是按文件给的**：同一个文件里既有读又有写时，必须整体加 `--allow-write`；想分级就拆文件。
- **失败不中断**：默认继续跑剩下的 op，所以「后面的 op 报找不到工作表」往往只是前面那条写失败了，先看第一条 `status:"error"`。
- 守护进程通道下 `--allow-*` 仍会与服务端 `--allow` 上限取小：客户端要得再高也会被降级，日志里会写明。