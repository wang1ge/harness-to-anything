---
name: hta
description: 用 hta 命令驱动本机桌面应用（Excel / Word / PowerPoint / Photoshop / 剪贴板 / UIA / 浏览器）——读数据、写表格、生成图表、填网页表单、改图导出、批量转 PDF。需要操作真实软件而不是只生成文件时用这个。
---

# 用 hta 操作桌面软件

`hta` 把「点 Excel 的菜单」变成一次 JSON 调用。每个动作叫一个 **op**（`应用.动作`，如 `excel.read`），
op 有档位：`read`（只读）→ `mutate`（改东西）→ `destructive`（删除/覆盖/任意 JS）。

## 三条入口，按环境挑

1. **支持 MCP 的 harness**：配 `{"mcpServers":{"hta":{"command":"hta","args":["mcp","serve"]}}}`，
   然后直接用 `hta_apps` / `hta_help` / `hta_discover` / `hta_run` / `hta_doctor` 五个工具。优先这条。
2. **只有 shell**：用下面的命令行流程。
3. **什么都不给**：本文件就是流程说明。

## 先看有什么，再动手

```powershell
hta apps                     # 装了哪些包、每个包有哪些 op（带档位）、配方与注意事项
hta help excel.chart         # 某个 op 的参数与示例，别猜
hta discover excel 柱状图     # Excel 对象模型里检索（只有 excel 有目录）
```

`hta apps --json` 的输出里有 `ops`、`recipes`（成套做法）、`gotchas`（坑）、`limits`（做不到的事）。
**先读 recipes 和 gotchas**，它们通常已经写好了你要做的这件事。

## 读懂一个 op 再动手（2026-12-12 起）

三档信息，够用就别再猜：

```powershell
hta apps --ops               # 全目录：每包 opsRich（desc / example / params 一次拿全）
hta help excel.write         # 单个 op：tier、desc、example、params
```

MCP 对应：`hta_apps {"ops":true}`、`hta_help {"topic":"excel.write"}`。
`params` 里的键名就是 `args` 该传的键；带「必填」的是 `StrReq`，缺了会报「缺少参数 x」。

**报错会自己教**：拼错 op 会提示「（你是不是要：write）」；参数类错误自动追加
「可用参数：path（工作簿路径，必填）、…」；参数名拼错（`pth`）也会点出正确名。
先按提示改，不要立刻把整个 op 清单再拉一遍。

**目录里没有的操作**，按代价从低到高找逃生舱，不要硬拼 UIA：
1. `excel.com`（VB 代码）/ `browser.eval`（JS）——对象模型层面直接做；
2. `uia.tree` / `uia.click` 按文字定位——界面层面硬做；
3. 都不行再改代码加新 op（`docs/developing.md` 三步：声明 + 实现 + 打包，改完要重新 `pack`/`install`）。

**跑法与省时**：多步任务尽量一条 `hta run` 批量串完（后一步能引用前一步结果，只加热一次）；
不同应用写在同一个请求里也行（引擎按序串行执行）。写操作先 `--dry-run` 看解析出来的参数对不对，
再真跑。

## 跑任务

单个 op：

```powershell
hta call excel.info
hta call excel.read '{"range":"A1:C10"}'
```

多步（推荐：一个 `hta run` 跑完一批，省启动开销，后一步能看到前一步结果）：

```powershell
@'
[
  {"op":"excel.open","args":{"path":"C:\\work\\report.xlsx"}},
  {"op":"excel.read","args":{"range":"A1:D20"}},
  {"op":"excel.chart","args":{"data":"A1:B10","type":"column","at":"F2","title":"季度"}},
  {"op":"excel.save"},
  {"op":"excel.close"}
]
'@ | hta run -
```

返回是 `{"ok":true,"results":[{"i":0,"status":"ok","data":{...}}],"cost":{...}}`；
`ok=false` 时逐条看 `results[i].error`，原文通常就写清了怎么修。

跑完默认会关掉这次拉起的 Excel/Chrome；想留着自己再用（下次自动 attach 复用）就加 `--keep-open`（`run`/`call`/`serve`/`mcp serve` 都认）。

## 授权

默认只读。要写东西加 `--allow-write`（或 `-w`），要删/覆盖加 `--allow-destructive`。
先演练就加 `--dry-run`。被拒绝时会明说缺哪一档：

```
op excel.save 需要 mutate 授权，当前仅 read
```

## 硬约束（踩过就记住）

- **完整性**：Office 与浏览器只能在普通用户（Medium）下驱动。在沙箱/受限终端里跑会看到
  `integrity=Low`，此时 `hta doctor` 会点名原因；请让用户在普通 PowerShell 里跑，或走 `scripts\hta.cmd`。
  实在只能在 Low 里干活（又需要 Medium）时，用常驻执行器：`scripts\submit-job.ps1` 提交命令，
  前提是那台机器上 `artifacts\runner\HtaRunnerFx.exe` 已经手动起过（心跳在 `artifacts\queue\runner.heartbeat`，
  8 秒内算活着）；细节见 `docs/runner.md`。
- **同一个文件别开两个会话**：先 `excel.close` 再开；否则 Windows 上会撞锁。
- **路径写绝对路径**，反斜杠要转义（JSON 里 `C:\\work\\a.xlsx`）。
- **浏览器 ref 会失效**：`navigate`、`switch_page`、`eval` 之后快照 ref 全部作废，要重新 `browser.snapshot`；
  基准/稳定脚本用 `selector`（CSS）而不是 ref。
- **桌面是共享资源**：跑完把开着的文档/浏览器关掉（`excel.close`、`browser.close`），别留给下一个人。
- **不确定就先 `hta doctor`**：它会告诉你 Excel 版本、LibreOffice、守护进程、包与队列状态。

## 宏：一次调用跑一串 op（`exec.script`）

要的步骤多、又不想一条条 `hta call` 往返，就包成宏——`args` 写：

```json
{"onError":"stop","steps":[
  {"id":"o","op":"excel.open","args":{"path":"C:\\work\\a.xlsx"}},
  {"op":"excel.read","args":{"range":"A1:B2"}},
  {"op":"excel.write","args":{"range":"D1","values":[["${o.data.rows[0][1]}"]]}}
]}
```

- **变量**：后面步骤引用前面步骤的 `data`——`${o.data.rows[0][1]}` 支持对象字段和数组下标；整串占位保留原类型。
- **失败策略**：默认 `stop`（某步失败即停，报「第 N 步失败（前 M 步已完成）」）；
  `onError:"continue"` 或单步 `"continueOnError":true` 会跳过错误步，结果里 `failed/ok` 如实标。
- **嵌套**：允许（内层变量不外泄），最多 3 层。
- **限制**：没有循环/条件分支；要按条件走就先读结果、再发第二批。

## 常用配方

读一段数据做判断：

```powershell
@'
[{"op":"excel.open","args":{"path":"C:\\work\\sales.xlsx"}},
 {"op":"excel.read","args":{"range":"A1:F200"}},
 {"op":"excel.close"}]
'@ | hta run -
```

填网页表单并确认结果：

```powershell
@'
[{"op":"browser.launch","args":{"url":"https://example.com/form","headless":true}},
 {"op":"browser.fill","args":{"selector":"#name","text":"HTA"}},
 {"op":"browser.click","args":{"selector":"#submit"}},
 {"op":"browser.text","args":{"contains":"提交成功"}},
 {"op":"browser.close"}]
'@ | hta run -
```

看/改 Photoshop 文档（`eval` 是 destructive，要 `--allow-destructive`）：

```powershell
@'
[{"op":"ps.info"},
 {"op":"ps.layers","args":{"depth":3}},
 {"op":"ps.export","args":{"out":"C:\\work\\preview.png"}}]
'@ | hta run - --allow-write
```

把 Office 文档转 PDF（走 LibreOffice，不动 Office 进程）：

```powershell
hta pdf C:\work\report.docx --out C:\work\report.pdf
```

## 安装这个技能

- Claude Code：把 `skills/hta/` 复制到 `~/.claude/skills/hta/`（或项目里的 `.claude/skills/hta/`）。
- 其它 harness：把本文件内容作为系统提示/技能文档喂进去即可，命令完全一样。