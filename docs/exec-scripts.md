# exec.script：把一串 op 包成一次调用

`exec.script` 是内置的「宏」op：把多条普通 op 按顺序塞进一个请求，省掉逐条 `hta call` / MCP 往返。
它不新增任何底层能力，每一步仍然走各自的包、各自的授权档位与各自的审计记录。

```json
{"steps":[
  {"op":"excel.open","args":{"path":"C:\\work\\a.xlsx"}},
  {"id":"src","op":"excel.read","args":{"range":"A1:B3"}},
  {"op":"excel.write","args":{"range":"D1:D3","values":[["${src.rows[0][1]}"],["${src.rows[1][1]}"],["${src.rows[2][1]}"]]}},
  {"op":"excel.save"},
  {"op":"excel.close"}
]}
```

CLI 用法：`hta call exec.script "{\"steps\":[...]}"`，或直接写进 `hta run` 的 JSON（`examples/scripts/*.json` 就是这种文件）。

## args

| 字段 | 类型 | 说明 |
|---|---|---|
| `steps` | 数组 | 每步 `{id?:"名字", op:"excel.open", args:{...}, continueOnError?:true}`；`args` 可省略 |
| `args` | 对象 | 给每一步补参数：键可以是 `*`（全部）、op 名（`save` / `excel.save`）、`id`、步号（`"3"`），越具体越优先；步骤自己的 `args` 最后合并（**配方里的 `steps` 例外**：配方写的是默认值，调用方 `args` 覆盖它） |
| `recipe` | 字符串或对象 | 按包里的配方跑（见下节），与 `steps` 二选一 |
| `apps` | 数组 | 声明这条宏只碰哪几个包；声明了却用了别的包会直接拒掉（防止误改别的应用） |
| `onError` | string | `stop`（默认，出错即停）或 `continue`（跳过错误步继续跑） |
| `rollback` | bool | 默认 `true`：失败时把已完成的**可撤销**步骤倒着撤一遍（错误串里会带「已回滚 N 步」） |
| `checkpoint` | string | 给这条宏起个名字，成功后把进度存盘；下次同名的宏 `resume` 默认 `true`，跳过已成功的步 |
| `resume` | bool | 配合 `checkpoint`，`false` 表示清掉旧进度从头来 |
| `note` | string | 可选，写进审计，方便事后辨认这条宏是干嘛的 |

每步的 `id` 只是给变量引用用的名字，不写就用步号（`${1.字段}`）。

## 变量引用

后一步的 `args` 里可以用 `${id.路径}` 引用前面某一步返回的 `data`（是 `data` 里面的内容，不用再写 `.data`）：

- `${o.file}` —— 对象字段；
- `${src.rows[0][1]}` —— 数组下标（`[数字]`，也兼容老写法 `.0.1`）；
- 整串就是占位时保留原类型（数字进数字参数、矩阵进矩阵参数）；混在文本里按文本替换。

引用不存在的变量会直接报「exec.script 第 N 步引用了不存在的变量」。
**只支持字段与下标**：`${src.rows.length}` 这类表达式不支持，要用长度就单独加一步返回它。

## 配方（recipes）

包的自描述里可以写 `recipes`：一句任务名 + 一串 op。宏能直接按任务名跑：

```json
{"recipe":"excel.把明细表按维度汇总成透视表并配一张柱状图"}
{"recipe":{"app":"word","task":"纪要点"}}
{"recipe":"clipboard"}          // 只说包名，该包有多条时会让你说具体点
```

任务名按**包含**匹配，命中多条会报错并列出候选，不猜。两种配方：

- **带 `steps`**：步骤里写好了参数（`open` 的路径、`fill` 的文案），一条 `exec.script` 就能从头跑到尾。`args` 里还可以放默认参数，调用方传 `args` 覆盖它。
- **只有 `ops`**：只列了「先 open 再 read 再 save」，没有参数。直接跑会报「配方只列了 op…用 args 按 op 名给参数」，这是故意的——无参运行等于瞎猜文件路径。

`hta apps --json` 里每条配方都带 `ops`；带 `steps` 的能一把跑完，只有 `ops` 的当清单用。

## 撤销与断点

两步都写在**步骤**上，不是写在外面：

```json
{"steps":[
  {"op":"clipboard.write","args":{"text":"临时内容"},"undo":{"op":"clipboard.write","args":{"text":"原来的内容"}}},
  {"op":"clipboard.read","args":{"format":"不存在的格式"}}
]}
```

- `undo` 只在失败停止时用（`rollback` 默认开）：按**逆序**把每一步声明的 `undo` 跑一遍，没写 `undo` 的步骤只能留着。
  成功撤回的步数、失败原因都拼进错误串（`；已回滚 2 步，回滚失败 1 步（…）`）——回滚发生在报错路径上，所以没有结构化字段，看这条消息。
- 撤不回来的动作就别写 `undo`，也别指望它"可能失败就自动撤销"——删除、覆盖文件这类操作要么先备份，要么别放进宏里。
- `checkpoint:"名字"` 成功后把进度存到 `%HTA_HOME%\scripts\<名字>.json`（写成路径就存到那）；下次同名宏默认
  `resume:true`，已成功的步直接跳过（结果里 `status:"skipped"`、`resumed:true`），并把它上次的 `data` 放回变量表，
  后面步骤照样能 `${id.字段}`。
- 进度绑在步骤内容的指纹上：改了 `steps` 就自动作废旧进度，不会拿旧结果对新脚本。`resume:false` 是显式从头来。
- 有 `checkpoint` 时每步都带幂等键 `script:<名字>:<步号>`，配合 `docs/idempotency.md` 的规则防重复写。
- 失败后回滚过，进度会被清掉（回滚与续跑不能同时成立）。

## 编排基准

五条跨应用基准就是"这些能力真的串起来了"的证据（`examples/benchmarks/`，全量批跑与其余 132 条一起跑）：

| 编号 | 串联 | 证明什么 |
|---|---|---|
| 133 | Excel → Word | 表格数据插值进正文、导出 PDF |
| 134 | Excel → 剪贴板 → Word | 中间态通过剪贴板跨应用搬 |
| 135 | 浏览器 → Word | 页面里抓到的文本直接成文（`browser.eval` 是 destructive 档） |
| 136 | Excel → PPT → PDF | 两个 Office 应用接力，插值填两页 |
| 137 | Photoshop → Word | 位图导出、字节数插进文档 |

## 失败策略

- 默认 `stop`：第 k 步失败就抛 `exec.script 第 k 步 <op> 失败（前 k-1 步已完成）：<原因>`——已完成的可撤销步骤会按 `rollback` 撤掉。
- `onError:"continue"`（整条宏）或单步 `"continueOnError":true`：失败步记进结果，继续跑下一步。
- 返回：`{"steps":[{step,id,op,status,data?,error?,resumed?}...],"failed":N,"ok":true|false,"recipe":…,"resumed":bool,"skipped":M,"checkpoint":"<路径>"}`；`ok` 只有 `failed==0` 才为 true，续跑时已完成的步骤 `status:"skipped"` 且带上一次的 `data`。

## 嵌套

`exec.script` 可以嵌 `exec.script`（例如把一段通用子流程当零件复用），最多 3 层；
内层的变量只在内层可见，不会串回外层。

## 示例

`examples/scripts/` 是四条真跑通的跨应用脚本（开箱可用，产物落在 `artifacts/bench/`）：

| 文件 | 串起来的包 | 做什么 |
|---|---|---|
| `quarterly-report.json` | Excel → Word | 写表格、读回来、把表头与首行插值进报告正文、导出 PDF |
| `clipboard-bridge.json` | Excel → 剪贴板 → Word | 表格取数 → 剪贴板中转 → 写进备忘录 |
| `web-to-doc.json` | 浏览器 → Word | 打开本地页面、抓两段文本、写成周报并导出 PDF |
| `web-to-doc.html` | — | 上面那条用的页面 |

```powershell
scripts\hta.cmd run examples\scripts\quarterly-report.json --allow-write --pretty
```

`browser.eval` 是 destructive 档，含它的脚本要 `--allow-destructive`。

## 限制（用之前先知道）

- 没有循环、条件分支、重试——要按结果走分支，就先跑一批、读结果、再发第二批。
- 整条宏仍是单次授权：`mutate` 宏里不能夹带 destruct 步（会被单独拒掉并停下）。
- 各包的导出参数名不统一：`word.export` / `excel.export_pdf` 收 `path`，`ppt.export` / `ps.export` 收 `out`，写错会报「缺少参数」并列出真名。
- 别指望它当工作流引擎：长流程、需要人工确认的流程请拆成多轮（agent 本身就是循环）。

## 相关

- `hta help exec.script`（CLI 里看一段说明）
- `docs/app-packs.md` 第四节「自描述」里关于 op 目录的说明
- `docs/commands/run.md`、`docs/commands/call.md`
- `scripts\test-orch.ps1`：配方 / 参数注入 / 回滚 / 断点 / per-app 授权 / 嵌套上限的语义探针
  （11 条、约 2 秒；编排的「成功」常常是 `ok:false`，所以它直接看 JSON 字段和报错文本）
