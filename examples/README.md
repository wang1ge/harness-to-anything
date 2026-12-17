# 例子

## excel-basic.json —— 最小闭环

```powershell
hta run examples/excel-basic.json --allow-write
```

一条命令做六件事：新建工作簿 → 写入 6 行数据 → 读回来核对 → 按销量降序排 → 写合计公式 → 保存。
返回里 `cost.estTokens` 就是这次操作让模型「看到」的全部开销（约 380 token，而截一次图通常 2–3 万）。

先看它要干什么、不动真的文件：

```powershell
hta run examples/excel-basic.json --allow-write --dry-run
```

## 剪贴板最小闭环

```powershell
hta run examples/clipboard-basic.json -w
```

写一段文本进剪贴板 → 等序号变化再读回来 → 列出当前所有格式名。用来确认 `clipboard` 通道可用；
`uia.copy` 就是靠它把「复制成功」变成可验证的事实（自绘窗口读不回文本时尤其有用）。

## 应用包（适配器不再编进 hta.exe）

适配器现在按包分发：`hta pack install <包>` 装到 `%LOCALAPPDATA%\hta\apps\<id>\`，核心启动时按目录发现。

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\pack.ps1   # 生成 artifacts\packs\*.htapkg
hta pack list
hta pack install artifacts\packs\excel-0.1.0.htapkg
hta pack remove excel --yes
```

开发时不想装进用户目录，就把 `HTA_APPS` 指到构建输出：

```powershell
$env:HTA_APPS = "$PWD\src\Hta.Cli\bin\Debug\net10.0-windows\apps"
hta apps        # 应看到 clipboard / excel / ppt / uia / word 五个包
```

细节见 `docs/app-packs.md`。

## 授权

默认只读。改数据要显式加 `--allow-write`/`-w`，破坏性操作（删文件、覆盖保存）还要 `--allow-destructive`。
这个限制在 daemon 侧也会各自执行一遍，不是只靠命令行自觉。

## 常驻进程

Excel 冷启动很慢（这台机器约 60 秒）。如果你要连着跑多条命令：

```powershell
hta serve            # 另开一个窗口
hta run examples/excel-basic.json -w --via-pipe
```

第二次之后不再付启动成本。

## 导 PDF

不靠 Office 自己导（会被 Foxit 之类加载项劫持，弹出「打印机设置」对话框然后一直挂着）：

```powershell
hta pdf artifacts/demo.xlsx --out artifacts/demo.pdf
```

转一次 9.7 秒，第二次起 3.6 秒。`export_pdf` op 的 `engine` 默认是 `auto`：**先用 Excel 自带的 `ExportAsFixedFormat`，失败才退 LibreOffice 的 `hta pdf` 通道**——2026-12-11 实测这台机器上便携版 LibreOffice 26.8 的 per-user 安装起不来（弹「安装无法完成」且 `--headless` 挡不住），所以 Excel 优先更稳。也可以显式写 `"engine": "excel"` 或 `"engine": "libreoffice"`。

## 通用出口：先 discover 再 com

50 个 op 覆盖的是常见路径；遇到包内没有的成员，先查再调，不要回头写代码：

```powershell
hta discover excel 数据标签          # 中文别名 → Series.HasDataLabels / DataLabels.*
hta discover excel 柱状图            # 常量带值：XlChartType.xlColumnClustered = 51
```

查到之后直接拼 `excel.com`（受控通用出口，`caps: ["com"]` + `grants` + audit 三层管着）：

```powershell
hta run examples/excel-com.json --allow-write
```

示例演示四件事：读 `Range("A1").Value2`；把带参属性当方法调（`Cells.Item(4, 2)`）；
三步路径 `Range("A1:B1").Font.Bold = true`；写完 `read` 读回核对。`Run`/`SendKeys`/`Quit`
这类会执行代码或退出 Excel 的成员被拒绝名单挡住，报错会直说「需要就走专用 op」。

## 任务基准

10 条真实任务（Excel 清洗 / 排版 / 透视表+图表 / 公式→PDF、Word 纪要 / 模板、PPT 四页、剪贴板、UIA 记事本、跨包流水线）：

```powershell
$env:HTA_APPS = "$PWD\src\Hta.Cli\bin\Debug\net10.0-windows\apps"
.\scripts\bench.ps1            # 全跑，约 1 分钟
.\scripts\bench.ps1 -Only 03   # 只跑某一条
```

结果写 `artifacts/bench/summary.md`（每条 op 数、耗时、token、失败原因）。必须在**普通（Medium）** PowerShell 里跑，
Low 完整性 shell 会把 Excel 拖到无法接受。说明与实测数字见 `docs/benchmarks.md`。

## 重放安全：`idempotencyKey`

写操作带上它，超时重发不会写两遍：

```json
{ "op": "excel.write", "idempotencyKey": "job-42-step-1", "args": { "range": "A1:B1", "values": [["x", 1]] } }
```

同 key 同参数重放直接返回第一次的结果（`replayed:true`，实测 66 ms → 6 ms），同 key 换参数直接报错；`read` 不记账。
见 `docs/idempotency.md`。
## 已打通的范围

- `excel.open / info / read / write / sort / save / export_pdf / sheet / calc / format / condformat / chart / width / freeze / pivot / filter / dedupe / name / validation / merge / com`（21 op），
  全部走 COM（L0 语义层），不碰 UI、不截图；项目级实战见 `examples/excel-projects/`（12 个业务项目、100 行数据一次跑通）
- `hta discover excel <词>`：673 个类型 / 10 134 个成员（含 282 个枚举 / 2 328 个常量）+ 中文别名表，不启动 Excel
- `hta pdf` 独立通道（LibreOffice 无头模式），不依赖 Office，也不受 Office 加载项影响
- `expect` 回读校验：`cell` + `equals`/`matches`、`file_exists`
- UIA 通道（11 op）：`uia.tree / find / click / type / read / keys / menu / wait / chat / copy / paste`，看 `examples/uia-basic.json`；**动作后自校验**看 `examples/uia-verify.json`（`verify=closed|visible|text`，实测 35–78 ms；`wait normalize=count_suffix` 去掉标题未读数）；微信 4.x 的搜索链路看 `examples/uia-wechat-search.json`（`focus_keys` / `focus_wait`，**不要顺手接 Enter**），要发消息用 `examples/uia-wechat-chat.json`（`uia.chat`，一个 op 内完成「搜索 → 进会话 → 发消息」）；剪贴板通道（2 op）：`clipboard.read / write`，看 `examples/clipboard-basic.json`
- 三级授权、策略收窄、审计日志（`hta audit`）
- 已知问题：Office 冷启动要几十秒（`hta serve` 可以摊掉）；`--via-pipe` 需要客户端与服务端在同一登录会话里。
