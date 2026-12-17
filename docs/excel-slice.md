# Excel 纵向切片 —— 跑通记录

> 目的：用最小的一个闭环，验证「AI 用 JSON ops 驱动桌面软件」这条路在本机真的成立，并量出成本。
>
> **现状（2026-12-09）**：本文前半段是 7 op 时代的历史记录；后来扩到 **20 op**，并用 `examples/excel-projects/` 的
> 12 个业务项目做端到端验收（每个项目 24–109 op、稳态 0.7–5 s、独立 `verify.py` 全绿）。op 清单与逐项目小节见文末。

## 验收动作

一条命令：

```powershell
hta run examples/excel-basic.json --allow-write
```

新建工作簿 → 写 6×3 数据 → 读回核对 → 按销量降序排 → 写合计公式 → 保存。
每一步都带回读校验（`expect`），不是「调用成功就算成功」。

## 实测

**最终（2026-12-08 20:28，用户的 Medium 窗口，带文档启动 + 附着）**：

| op | 耗时 | 说明 |
|---|---|---|
| excel.open（带文档启动，附着到新实例） | **2882 ms** | `opened: "attached"`，含等窗口 + 附着 + 打开工作簿 |
| excel.write A1:C6 | 158 ms | 整块数组赋值，一次 COM 调用 |
| excel.read A1:C6 | 26 ms | 整块读回 |
| excel.sort（expect: B2=340） | 39 ms | 内存排序后写回，expect 通过 |
| excel.write E1:E2（公式） | 7 ms | |
| excel.save（expect: 文件存在） | 74 ms | |
| **合计** | **3190 ms / 6 op** | **failed 0，estTokens 373，layer L0** |

对比基线：一次截图大约 2–3 万 token，还得来回几轮。这里整条链路模型只需要读一次 373 token 的结果。

> 早期那版「63 秒」是 **Low 完整性沙箱**里的数字（沙箱拉起的 Excel 被降权，卡在初始化），
> 不是产品行为；根因与对策见 `docs/env-issues.md` 2.5 / 2.6。Medium 下同一个工作负载是 **3.19 秒**。

## 三个环境坑（及其产品级对策）

这三点都不是本机特例，写进产品里能让它在别人机器上也不炸。

1. **`Workbooks.Add()` 可能永远失败（0x800A03EC）**
   本机无论可见不可见、无论有没有许可，都 41ms 秒失败；而 `Workbooks.Open()` 正常。
   对策：新建工作簿时不再调用 `Workbooks.Add()`，改为落一份 1.5KB 的内置空白模板再 `Open`。
   顺带好处：不依赖用户的默认模板和区域设置。

2. **Excel 冷启动 62 秒 + 每次跑完就崩 —— 是本机 Office 装坏了**
   用 `New-Object -ComObject Excel.Application` 和直接 `Start-Process EXCEL.EXE` 都是 62–63 秒，
   并且每次 run 结束约 1 秒后 EXCEL.EXE 会崩。事件日志和 WER 记录把话说得很明白：

   ```
   EventType=OFFICE_MODULE_VERSION_MISMATCH
   错误模块名称: mso20win32client.dll      异常代码: 0x1e2e3511
   ```

   文件版本也对得上：`XLINTL32.COMMON.DLL` 是 `16.0.20326.20022`，而 `EXCEL.EXE` / `mso.dll` / `OART.DLL`
   都是 `16.0.20326.20232` —— Office 的更新只装了一半，模块版本不一致，于是启动慢、跑完自杀。

   对策：
   - 环境侧：修 Office（根因又是一条：本机 schannel 坏了导致更新失败），见 [`env-issues.md`](./env-issues.md)。
   - 产品侧：`hta serve` 常驻只能摊薄"第一次"的 62 秒，摊不掉"每次都崩"；
     适配器的兜底是 `Guarded()` —— 连接类错误（`0x800706BA` / `0x80010108` 等）自动丢缓存重连一次，
     不让一次崩溃毒死整个会话。

3. **`ExportAsFixedFormat` 会被第三方加载项劫持，COM 调用永远不返回**
   一开始以为是崩溃（`0x800706BE` 进程直接死），后来抓到了真相：Foxit 的 `ExcelAddin.ExcelAddinRD`
   （FoxitReader PDF Creator）加载项在 `connect=True` 时会接管导出，弹出一个「打印机设置」对话框，
   然后**等用户点确定**——模型这边看到的就是一次永不返回的调用，最坏的一种失败。
   设 `ActivePrinter` 无效；程序化 `Connect=false` 报「此加载项为此计算机上的所有用户安装，但只能由管理员连接或断开」。
   对策：默认不再让 Office 自己导。新增 `hta pdf <文件>` 和 `export_pdf` 的 `engine: "auto"`，
   用 LibreOffice 无头模式从磁盘转换，**完全不碰 Office 进程**；`engine: "excel"` 保留给干净机器。

## 那 60 秒到底是什么（已排除的可能）

一次 Excel 冷启动的模块时间线（每 200ms 采样一次进程模块，`Start-Process EXCEL.EXE` 之后）：

| 时刻 | 发生了什么 |
|---|---|
| 0.4 s | `EXCEL.EXE` + `mso20/30/40/50/98win32client.dll` + `mso.dll` 全部装载 |
| 0.6 s | `MsoAria.dll` |
| 5.6 s | `POWRPROF.DLL` |
| **5.6 → 61.5 s** | **没有任何新模块，CPU 只用了 600ms，没有一条 TCP 连接** |
| 61.5 s | `TextShaping.dll`（开始画窗口），随后才是 Foxit / VSTO / TCSCConv 等加载项 |

据此排除掉的：

- **不是加载项**：`FPC_ExcelAddin_x64.dll`、`vstoe.dll`、`VSTOLoader.dll`、`TCSCCONV.DLL` 全都在 61 秒**之后**才装载。二分法改 `LoadBehavior` 也测不出稳定差异（同一配置三次能差 10 倍）。
- **不是机器/Office 整体坏了**：`WINWORD.EXE` 1763 ms、`POWERPNT.EXE` 847 ms 就出窗口，只有 Excel 慢。
- **不是 WPAD/代理自动探测**：把 `HKCU\...\Internet Settings\AutoDetect` 设成 0，A/B 三轮（1/0 交替）全是 0.4–0.7 秒，没有差别。
- **不是网络**：整个等待期间 Excel 没有一条非环回 TCP 连接，Office 的 C2R 进程也没在跑。

剩下的是"Excel 自己在初始化某个东西，等一个约 60 秒的超时"，和 `XLINTL32.COMMON.DLL` 停在 `20022`（其余模块 `20232`）的版本不一致大概是同源问题。修它需要补包。

## 启动路径：附着、带文档启动、实例生命周期

2026-12-08 重做了 `App()` 的三条路，起因是一次 152 秒的 `excel.open`。日志把问题指得很清楚：

| 现象 | 证据 |
|---|---|
| 窗口附着一路从没成功过 | `serve.log` 里 `附着到已有的 Excel` 出现 **0 次**，`新起了一个 Excel 实例` 出现 10 次 |
| 附着失败的原因是找错了窗口 | `AccessibleObjectFromWindow 失败 hr=0x80004005（hwnd=0xE01A4）` —— `XLMAIN` 上取不到 `NATIVEOM` |
| 真正的 `NATIVEOM` 在子窗口上 | Excel 的工作簿窗口是 `XLDESK` 的子窗口 `EXCEL7`，`EnumWindows` 只能看到顶层窗口，所以永远找不到 |
| 裸启动最慢 | `EXCEL.EXE` 不带文档启动，ROT 登记要 11–60 秒；`CoCreateInstance` 更要 60 秒量级 |

现在代码里是这样：

- **附着先试 `EXCEL7`、再退回 `XLMAIN`**（`Com.TryAttachToWindow(IReadOnlyList<string> classNames, ...)`，`FindWindow` 用 `EnumChildWindows` 找子窗口）。成功会打 `从窗口附着成功：EXCEL7（hwnd=0x...）`。
- **没有 Excel 在跑时，按"文档关联"启动**：`Process.Start(文档路径, UseShellExecute: true)`，
  也就是双击走的那条路。**不要用 `EXCEL.EXE + 参数`**：用户会话（Medium）实测这条路要 90 秒、
  还弹一个 `NUIDialog`，而文档关联启动 1.7 秒就出 splash。
- **pid 以"新出现的 EXCEL 进程"为准**：ShellExecute 返回的可能是壳进程（3 秒就退出），
  所以 `FindNewExcelPid()` 用启动前后的进程集差来定位真正的 EXCEL.EXE。
- **启动阶段一个 COM 调用都不要有**：只做纯窗口枚举等 `EXCEL7` 出现（`Com.WaitForWindow`，不发跨进程消息），
  出现之后再 `AccessibleObjectFromWindow` 附着一次。反过来（边等边探测 COM）会让 Excel 从 2–4 秒
  拖到 60 秒，最后弹「内存或磁盘空间不足」——`AccessibleObjectFromWindow` 是同步调用，会往目标 UI
  线程发 `WM_GETOBJECT`，在它装载的关键路径上反复敲就是灾难。
- **阻塞对话框要报出来**：`Com.DialogText()` 抓 `NUIDialog` / `#32770` 的子控件文字，
  `WaitForRot` 每 2 秒打一次——Excel 起不来时框里写的才是真原因（标题只会是"Microsoft Excel"）。
- **受保护视图**：带文档启动时文件可能落在「受保护的视图」里，那种工作簿不在 `Workbooks` 里、读写全废。`LeaveProtectedView()` 按文件名匹配 `ProtectedViewWindows`，对上了就 `Edit()` 启用编辑，然后再找一次工作簿。
- **实例生命周期**：`DisposeAsync()` 无条件 `QuitOwnInstance()`，只关「我们自己起的」实例（`ShouldQuit()` 用启动 pid 判断；ClickToRun 的 shim 把活交给真正的 `EXCEL.EXE` 后自己退出，也算我们的）。失败启动的进程用 `DiscardLaunch()` 收掉。以前的泄漏就在这里：`_created` 的实例永远没人关，一轮测试攒一个。
- **`Workbooks.Open` 失败就重试一次**（`when (!retried)`，不再要求「不是我们起的实例」）：受保护视图 / 半死实例都该被换掉，不该让用户来发现。
- `hta serve` 的预热改成把 `HTA_HOME\hta-prewarm.xlsx` 写成空白工作簿、带文档启动；真正来命令时 `CloseScratch()` 关掉它。

沙箱内实测（**Low 完整性**，`HTA_TRACE=1 HTA_ATTACH_MS=15000`）：

| 阶段 | 结果 |
|---|---|
| 带文档启动 | pid 拿到、进程起来了，但 Low 的 Excel 卡在「内存或磁盘空间不足」对话框，**始终没有 `EXCEL7`** |
| 15 秒预算用尽 | `带文档启动后 15 秒内没等到可以附着的 Excel` → `收掉没能附着的 EXCEL.EXE` → 退回 `CoCreateInstance` |
| CoCreateInstance | 63.1–63.4 秒 |
| 6 个 op | 全部 ok（95286 ms 总 `excel.open`，其余 5 个 op 合计 470 ms） |
| 退出后 | `已关闭 hta 自己拉起的 Excel 实例`，几秒后 `Get-Process EXCEL` 为 0 |

所以 Low 完整性下仍是 95 秒——这是环境限制（低完整性 Excel 写不了自己的临时文件，会直接弹「内存不足」），不是代码问题。**Medium 会话下预期 `excel.open` 降到 2–4 秒**（用户双击探测：窗口 1.7 秒、工作簿标题 3.9 秒）。

## `hta doctor`：先把环境问题从程序问题里摘出来

```powershell
.\scripts\hta.cmd doctor --pretty
```

会一次列清：守护进程在不在、EXCEL.EXE 路径与版本、`XLINTL32.COMMON.DLL` 版本、当前有几个 Excel 进程、
LibreOffice 找到没、`HTA_HOME`。启动慢先看**进程完整性**和**残留实例数**（见 `env-issues.md` 2.5），
版本不一致现在只当作崩溃的嫌疑，不再当作慢启动的结论。

## 冷启动：第一次的 73 秒挪到哪去了

用户机器实测（火绒已退出、用新二进制）：

| 顺序 | `excel.open` | 整条 6 op |
|---|---|---|
| 第一次（Excel 没在跑） | 73254 ms | 73.6 s |
| 第二次（附着已有实例） | **4 ms**（`opened:"attached"`） | **63 ms** |

这两个数字是**改造前**的：第一次那 73 秒主要是「裸启动 + 死等 90 秒 ROT + 再 CoCreate 一次」。
改造后第一次应当只剩 Excel 真正把工作簿打开的 2–4 秒（带文档启动 + 窗口附着），第二次仍是毫秒级。

- 三条挪法仍然都在：`hta serve` 后台预热、每处理完一条命令补预热、`hta warm` 手动预热（`HTA_NO_PREWARM=1` 可关）。
- 已有实例在跑时，`SpawnAndAttach()` 不再起第二个，而是在预算内等它；预算默认 90 秒，可用 `HTA_ATTACH_MS` 调。

## PDF 通道

Office 自己导出不可靠（见上），所以 PDF 走独立通道：

```powershell
hta pdf artifacts/demo.xlsx --out artifacts/demo.pdf
```

| 场景 | 耗时 | 说明 |
|---|---|---|
| 首次转换 | 9.7 s | 要初始化 LibreOffice 的 profile |
| 之后每次（复用 profile） | 3.6 s | profile 放在 `HTA_HOME\lo-profile` |
| 冷 profile（并发时退路） | ~9.5 s | 拿不到锁就用一次性 profile，不排队 |

- LibreOffice 26.8.3，用 `msiexec /a` 只解包到 `.tools/libreoffice`，不写注册表、不动系统目录。
- 查找顺序：`HTA_SOFFICE` 环境变量 → `PATH` → 常见安装位置（含系统装的 LibreOffice）→ 仓库 `.tools/libreoffice`。
- 转出来的 PDF 29661 字节，与 Excel 直出的版面一致；`export_pdf` 在完整链路里 expect 通过，`engine:"libreoffice"` 会如实回显。
- **低完整性（沙箱）下的 auto**：Excel 的 `ExportAsFixedFormat` 会卡在「打印机设置」对话框上（实测能挂 30 分钟），所以 `engine:"auto"` 在低完整性进程里会直接改走 LibreOffice（有就转、没有就报一句可操作的错）。真想硬试 Excel 传 `engine:"excel"`。2026-12-11 全量基准里 04 走的就是这条：8 op / 122 秒 / `engine:"libreoffice"`、`scope:"book"`。

## 2026-12-08 收尾：服务化与线程亲和

`serve` 这条路径今天补上了最后一块：**所有 COM 调用必须待在同一条活着的 STA 线程上**。

- 之前：预热线程建完实例就退出，apartment 被拆，RCW "分离"，之后每个 op 都在 0–9 ms 内失败
  （`COM object that has been separated from its underlying RCW cannot be used.`）。
- 现在：`Hta.Core.StaDispatcher` 用一条后台 STA 线程承载预热、每次执行、请求后补预热、退出回收；
  `ping` 在预热进行中也能立刻响应。
- 已知边界：`export_pdf` 会真正 `await`，续体可能落到线程池，所以「export_pdf 后面还跟 COM op」这种同批组合不安全；
  单独跑、或把它放最后都可以。

**已复验（2026-12-08 21:20）**：`serve --http --allow write` 下 `ping --via-http` 通；`run --via-http` 6 op 全 ok、**191 ms**（open 22 `attached` / write 15 / read 13 / sort 20 / write 3 / save 115）；同一条命令走 `--via-pipe` 只要 **107 ms**（open 8 `attached`）。此前 20:55 的冷启动版本是 2.29 s，差距来自这次真的附着到了预热好的实例。

## 还欠的

- **本机 Office 要修**：模块版本不一致（见上面第 2 条）。它不再是「慢」的原因，
  但会让 Excel 跑完就崩——实例活不下来，守护进程就永远热不起来。
- ~~Medium 下待实测~~：已完成（2026-12-08 20:28）：`excel.open` **2882 ms / `attached`**，整链 3.19 s、0 失败。
- **HTTP 与管道双通道用户已复验（2026-12-08 21:20）**：`serve --http --allow write`，`run --via-http` 总 191 ms、`run --via-pipe` 总 107 ms，6 op 全 ok，`opened:"attached"`（证明复用了预热实例）；两个通道跑完 Excel 都没关。
- **`serve --via-pipe` 用户已复验（2026-12-08 20:55，RCW 修复后）**：`ping` → `{"ok":true,"pong":true}`；`run --via-pipe` 6 op 全 `ok`，总 **2289 ms**（open 1422 / write 696 / read 19 / sort 24 / write 9 / save 116），`estTokens` 378，`failed=0`；跑完 Excel 没有被关。
- **受保护视图**：已能识别并绕开，但「在受保护视图里直接编辑」这条路还没打通（目前是放弃该实例、换一条路）。
- **PDF 参数的颗粒度**：目前整本导，还没有「只导某几页 / 某个工作表 / 加页边距」这类参数。
- **崩溃恢复只做了"一次"**：`Guarded()` 重连一次就放弃，还没做「重建后重放整个请求」。

## 2026-12-09：从 7 个 op 扩到 14 个，跑通 datacamp 项目②

需求来源是 datacamp 那篇「12 个 Excel 项目」——只做单元格读写的 7 个 op 做不了任何真实项目，
于是先拿最简单的「个人预算跟踪器」当驱动，把缺的能力补上。

### 新增 op（全部 L0 / COM）

| op | 做什么 | 项目②里的用法 |
|---|---|---|
| `sheet` | add / rename / delete / select | 新建「汇总」表 |
| `calc` | 整本或区域重算；区域模式顺带回读 | 强制重算 B2:B13 并读回 |
| `format` | bold/italic/size/color/bg/number_format/wrap/align | 表头底色、金额千分位 |
| `condformat` | 单元格值比较 / 公式表达式，可清空 | 大额类别标红 |
| `chart` | column/bar/line/line_markers/pie/doughnut/area/stacked_* | 支出构成饼图 + 月度支出折线 |
| `width` | 列宽自适应或指定 | A:E 自适应 |
| `freeze` | 冻结窗格（cell=A2 冻首行） | 汇总表冻首行 |

纯函数部分（颜色 BGR 换算、列号解析、图表类型/条件运算符/对齐映射）拆到 `src/Hta.Excel.Spec/`，
由 `Hta.Tests` 直接单测：`80 项全 PASS`（新增 9 项）。

### 项目②端到端实测（Medium，2026-12-09）

`examples/excel-projects/02-budget/`：100 行流水 → 22 个 op → `budget-solution.xlsx`。

| 指标 | 数值 |
|---|---|
| `excel.open` | **95694 ms**（Excel 冷启动；前几轮 Low 尝试把实例弄崩过） |
| 其余 21 个 op 合计 | **约 1.5 s**（write 4–46 ms / chart 187–219 ms / width 240 ms） |
| 整批 | 97167 ms，failed 0，estTokens 1295 |
| 回读校验 | 23 个汇总数字全部与 expected.json 一致，2 张图表 + 1 条条件格式落盘 |

公式（`SUMIF` / `SUMPRODUCT(MONTH(...))`）用英文函数名 + 逗号即可，与界面语言无关；
`excel.write` 写以 `=` 开头的字符串就是写公式（Excel 的 Value2 语义）。

冷启动 95 秒仍是环境问题（`XLINTL32` 版本不一致，见上文），不是 op 的开销。

## 2026-12-09：补 pivot / filter，跑通项目①客户流失

| op | 做什么 | 项目①里的用法 |
|---|---|---|
| `pivot` | 建数据透视表：`source` 可带表名，`rows/cols/values` 选字段，`agg` 选 count/sum/average/max/min | 地区 × 状态 × 客户数 |
| `filter` | 自动筛选：`field` 列号 + `criteria`，可 `clear`；返回可见格数/可见行数 | 筛出「已流失」并核对 21 行 |

### 三个 COM 坑（都踩过并记在这里）

1. `Workbook.PivotCaches` / `PivotCaches.Create` / `CreatePivotTable` 都是**方法**，用反射的 get-property 会报 `0x80020006 未知名称`，必须走 `Com.Run`；
2. `Workbook.Range("数据!A1:G101")` 这种带表名的参数化属性，反射同样报 `0x80020006`——先按 `!` 拆出表名，`Worksheets.Item(name)` 再 `Range(addr)`；
3. 值字段必须**先** `Orientation = 4` 再设 `Function`，反过来会报「不能设置 PivotField 的 Function 属性」。

### 项目①实测（Medium，2026-12-09）

`examples/excel-projects/01-churn/`：100 行（5 地区 × 20 户，21 户流失，MRR 20021）。

| 指标 | 数值 |
|---|---|
| 整批 | **32 个 op，failed 0**，estTokens 1619，总 745 ms（Excel 已在运行） |
| pivot | 54 ms，透视表 1 张 |
| filter | 46 ms，可见 22 格（21 行 + 表头） |
| 回读校验 | **31 项全 PASS**：地区/套餐流失率、KPI、透视表、2 张图表、自动筛选、冻结窗格 |

## 2026-12-09：跑通项目⑥库存管理仪表板（XLOOKUP + 预警）

`examples/excel-projects/06-inventory/`：100 行（5 分类各 20 个 SKU；补货 17、偏低 13、正常 70；库存总值 2394703.19）。

| 指标 | 数值 |
|---|---|
| 整批 | **53 个 op，failed 0**，estTokens 2300，总 700 ms |
| 看板 | KPI（商品数/需补货/偏低/正常/库存总值/平均单价）+ 分类汇总 + 状态分布 + XLOOKUP 查询区 |
| 数据表 | 状态列 `IF(E<=F,"补货",IF(E<=F*1.5,"偏低","正常"))`、金额 `=E*G`，条件格式红/橙、自动筛选、冻结 |
| 回读校验 | **33 项全 PASS**（KPI、5 分类、状态、XLOOKUP、筛选/冻结、2 张图表、2 条条件格式） |

### recipe 写法的四个硬约束（这次踩到）

1. 每个 op 的入参必须包在 `"args": {…}` 里，平铺写会全部报「缺少参数」；
2. `write` 的 `range` 尺寸必须和 `values` 完全一致——写 6 行竖向数据要写 `A3:A8`，不能只写 `A3`；
3. `condformat` 的类型键是 **`rule`**（`rule:"formula"` + `formula:"=$H2=…"`），不是 `type`；
4. `chart` 的数据源键是 **`range`**（不是 `source`），`source` 只属于 `pivot`。

XLOOKUP 不需要新 op：`write` 写 `=IFERROR(XLOOKUP(...),"未找到")` 即可，Excel 365 上正常计算。

## 2026-12-09：跑通项目④销售仪表板（透视表 + 三图 + 逐列列宽）

`examples/excel-projects/04-sales-dashboard/`：100 行 Q1 销售流水（4 区域 × 4 产品，总额 317099.22）。

| 指标 | 数值 |
|---|---|
| 整批 | **35 个 op，failed 0**，estTokens 1695，总 5.5 秒（含 Excel 附着） |
| 看板 | KPI（总额/订单数/平均单额）+ 月度趋势 + 区域×产品透视表 + 产品占比表 |
| 图表 | 折线（月度）、柱状（透视表 4 系列）、饼图（1 系列 4 扇区） |
| 回读校验 | **24 项全 PASS** |

这轮没有加新 op，而是补了两处参数：

1. `chart` 新增 **`byColumns`**：`SetSourceData(source, 2)`（xlColumns）。不传时 Excel 自己猜方向——
   饼图会按行拆成 4 个系列（每个 1 个扇区），传 `byColumns:true` 才是「1 系列 4 扇区」；
2. `width` 的 **`widths`** 支持对象：`{"A":22,"B":14}` 逐列设置（之前只能 autofit 或统一列宽）。

### 这轮踩到的三个坑

1. **透视表会占两行表头**：`at:"D5"` 时 D5 是「求和项:销售额」，D6 才是 `行标签 / 产品列头`，
   区域行从 D7 开始。布局时按 `at + (0..1)` 预留，写数据要避开 `at` 往下的 `行数+2` 行；
2. **图表 shape 会互相压住**：先放 420×280 的折线图在 `A10`（约 14 行高），再往 `A24` 插柱状图会报
   「该对象无标题。」——不是参数问题，是位置重叠。挪到 `A32` 立刻成功；
3. **改完代码要 `-c Debug -m:1` 重建**：`scripts/hta.cmd` 用的是 `bin\Debug\net10.0-windows`，
   并用 `fc /b hta.dll` 判断 `%LOCALAPPDATA%\hta\bin` 的副本是否是本次构建，Release 构建不会被它用到。

## 2026-12-09：跑通项目⑨数据清理（dedupe + 文本函数）

`examples/excel-projects/09-data-cleaning/`：100 行「脏」订单（10 行完全重复、姓名大小写混乱带空格、
邮箱大写、日期金额是文本、2 行日期是「未知」）。

| 指标 | 数值 |
|---|---|
| 整批 | **33 个 op，failed 0**，estTokens 1563，总 1.6 秒（不含 Excel 附着） |
| 清洗 | `PROPER(TRIM())` 姓名、`LOWER(TRIM())` 邮箱、`DATEVALUE()` 日期、`VALUE(SUBSTITUTE(...))` 金额、`IF(...)` 校验列 |
| 去重 | 新 op `dedupe`：`RemoveDuplicates`，100 → 90 行（210 ms） |
| 回读校验 | **22 项全 PASS**（去重、清洗值、异常 2 行、分区合计 206902.14、图表/条件格式/冻结） |

新 op `excel.dedupe`：`range` 必填，`keys` 是列字母逗号分隔（相对区域左边界），`header` 默认 true；
底层 `Range.RemoveDuplicates(Columns, Header)`，返回剩余数据行数。

### 两个小坑

1. `RemoveDuplicates` 的 `Columns` 参数是**相对区域左边界的 1 基列号**，不是工作表列号；
2. `write` 一次写 90×7 的公式矩阵完全没问题（38 ms），但 `range` 必须写成 `A2:G91`，
   Excel 会逐格求值，别指望 `A2` 自动扩展。

## 2026-12-09：跑通项目⑦财务报表（SUMIFS 月度损益 + 边框）

`examples/excel-projects/07-financial-report/`：100 笔交易（收入/成本/费用，2024 全年）。

| 指标 | 数值 |
|---|---|
| 整批 | **109 个 op，failed 0**，总 4.7 秒（含 Excel 附着） |
| 损益表 | 12 个月 × 6 行（收入/成本/毛利/费用/净利/净利率）+ 合计列 N |
| 公式 | 全部 `SUMIFS` + `EDATE(月份,1)` 滚动区间，合计 `SUM`，净利率 `IFERROR` |
| 年度汇总 | 总收入 3013304.50 / 净利润 1930535.83 / 净利率 64.07% |
| 回读校验 | **22 项全 PASS**（12 个月收入成本净利、4 个合计、净利率、5 项年度汇总、边框、图表） |

`format` 新增 **`border`**：`thin/medium/thick/double/none`，四边同款。
财报这种「表要像表」的场景，没有边框就只是数字堆，所以顺手补上了。

### 一个教训

先写 `N4:N7` 再写 `N9` 时漏了 `N8`，`N9 = IFERROR(N8/N4,0)` 于是恒为 0——**整列合计必须显式覆盖每一行**，
`write` 不会帮你补齐中间行。这和前面「range 尺寸必须与 values 一致」是同一个约束的两种表现。

## 2026-12-09：跑通项目⑧员工调查（双透视 + 三图 + 条件格式跨表）

`examples/excel-projects/08-survey/`：100 份问卷（5 部门 × 满意度/远程天数/工龄/是否推荐）。

| 指标 | 数值 |
|---|---|
| 整批 | **31 个 op，failed 0**，冷启动约 98 秒（含首次附着），热态约 1.5 秒 |
| 指标卡 | 问卷数 100、平均满意度 3.26、平均远程 1.92 天、推荐率 61% |
| 透视① | 部门 × 平均满意度（5 行），研发部最低 2.75 |
| 透视② | 是否推荐 × 计数（Y 61 / N 39） |
| 图表 | 部门满意度柱状、推荐占比饼图、评分分布柱状 |
| 回读校验 | **22 项全 PASS** |

### 两个新发现

1. **条件格式必须显式带 `sheet` 参数**：`excel.condformat` 默认取 `ActiveSheet`，而本机
   通过 `excel.sheet(action=select)` 切表后 `ActiveSheet` 并没有跟着变（条件格式写到了
   分析表而不是问卷表）。改成 `{"op":"excel.condformat","args":{"sheet":"问卷",...}}` 后落点正确。
   **结论：多表操作一律显式传 `sheet`，不要依赖「先 select 再操作」。**
2. 透视表在 `at` 位置的表头是固定的：`行标签` + `平均值项:满意度`（或 `计数项:工号`），
   数据行紧接下一行开始，总计行在最后。校验脚本按这个布局取值，不要按「标题在里面」猜。

## 2026-12-09：跑通项目⑪订单跟踪（逾期判定 + 三色预警 + 筛选）

`examples/excel-projects/11-order-tracking/`：100 笔订单（已签收 32 / 运输中 32 / 已发货 31 / 异常 5）。

| 指标 | 数值 |
|---|---|
| 整批 | **34 个 op，failed 0**，约 4.7 秒（Excel 已预热时） |
| 逾期 | 29 单、93,276.34 元（TODAY() 相对生成日，隔天重跑数值会漂移） |
| 表格 | 明细表 A6:H106（逾期天数 = 已签收按实际-预计，未签收按 TODAY-预计） |
| 条件格式 | 已签收=绿、异常=橙、逾期天数>0=红（三条规则、两条落在同一列） |
| 回读校验 | **13/13 PASS**（KPI、四类状态计数、抽查 10 行逾期天数、图表、筛选） |

### 已知限制：`excel.freeze` 在「新增工作表」上不稳

冻结窗格依赖 Excel 窗口的当前选区与滚动位置。在本机自动化环境里，对新建表执行
`freeze(cell="A7")` 有时会写进 `ySplit=7/8`（多冻 1~2 行）或把 `topLeftCell` 写成
滚动位置。已尝试「先 Goto 再设 SplitRow」「冻结后再 Goto」等顺序，均不能稳定复现正确值；
`freeze(cell="A2")`（只冻 1 行）在 ④/⑨ 上一直正常。**结论：示例里不再用 A7 级冻结，
这个 op 暂记为实验性。** 如果用，请自己打开文件点一下「视图 → 冻结首行」确认。

## 2026-12-09：跑通项目③运费计算器（体积重 + 续重 + 保价 + 统计）

`examples/excel-projects/03-shipping-cost/`：100 笔订单，4 种运输方式、3 种包装。

| 指标 | 数值 |
|---|---|
| 整批 | **29 个 op，failed 0**，约 4.2 秒（Excel 已预热时） |
| 总运费 | 4,906.10 元、平均 49.06 元/单 |
| 公式 | 计费重 = MAX(毛重, 长×宽×高/6000)；运费 = 首重 + 续重×超出；保价 = 金额×0.3% |
| 回读校验 | **17/17 PASS**（逐行计费重/总费用、各方式单数/金额/客单价、柱状图+饼图） |

### 坑

- `make_data.py` 里的期望值要用 **Excel 的 ROUND 语义（四舍五入）**，Python `round()` 是银行家舍入：
  17.575 会得到 17.57，Excel 是 17.58，逐行对比会差 0.01。
- `excel.close` 不存在（合法 op 里没有 close），示例以 `save` 结尾即可。
- 上一次 Excel 进程残留会让 `open` 报 `RPC_E_CALL_REJECTED`（调用被拒绝）——跑示例前先杀掉 EXCEL。

## 2026-12-09：跑通项目⑤动态图表（下拉框 + IF 辅助列 + 折线图）

`examples/excel-projects/05-dynamic-chart/`：100 周销售/利润。

| 指标 | 数值 |
|---|---|
| 整批 | **8 个 op，failed 0**，约 4.4 秒 |
| 交互 | 看板 B2 下拉框（销售额/利润），辅助区 A5:B105 用 `=IF($B$2="销售额",数据!B2,数据!C2)` 切换 |
| 图表 | 折线图数据源 A5:B105，切下拉框即换曲线 |
| 回读校验 | **11/11 PASS**（下拉列表项、辅助列公式、图表引用 B6:B105 / A6:A105） |

### 新增 op

- `excel.validation`：给区域加下拉列表（`list` 或 `source`）。
- `excel.name`：创建/更新定义名称（命名公式）。**注意**：Excel COM 的
  `Chart.SetSourceData` 不接受字符串形式的名称（`=窗口`），只接受 Range 对象；
  所以「纯 OFFSET 命名区域直接做图源」这条路线在 COM 下走不通，动态图表改用
  「下拉框 + IF 辅助列」实现（更稳，也更容易校验）。

## 2026-12-09：跑通项目⑫项目排程（WORKDAY + 公式甘特 + 负责人统计）

`examples/excel-projects/12-schedule/`：100 个任务（按负责人轮转、迭代阶段、开始日、工期 2~10 个工作日）。

| 指标 | 数值 |
|---|---|
| 整批 | **24 个 op，failed 0**，约 4.8 秒 |
| 结束日 | 排程 C5:C104 = `=WORKDAY(B5,D5)`（100 行全部与 Python 口径一致） |
| 甘特 | 30 天日期表头 E4:AH4（`=E4+1`），条件格式公式 `=AND(E$4>=$B5,E$4<=$C5)` 填 `#C6E0B4` |
| KPI | 任务数 100 / 平均工期 6.38 / 最早开始 2024-03-04；负责人 5 人各 20 个任务 |
| 图表 | 负责人负载 bar 图 1 张 |
| 回读校验 | **9/9 PASS**（逐行结束日、30 天连续表头、条件格式、KPI、图） |

### 经验

- 公式单元格要先 `excel.calc`（`full:true`）再 `save`，openpyxl 用 `data_only=True` 才读得到缓存值。
- 数字格式别一把套在整列：KPI 里「计数」套 `yyyy-mm-dd` 会被显示成 1900 年日期。
- Python 生成 expected 时，WORKDAY 的语义要写成「从 start 往后数 n 个工作日、不含 start 当天」，才能和 Excel `WORKDAY(start, n)` 对齐。

## 2026-12-09：跑通项目⑩发票生成器（下拉选票 + INDEX/MATCH 明细 + PDF）

`examples/excel-projects/10-invoice/`：10 张发票 × 10 行明细 = 100 行；`发票` 表用 B2 下拉框选发票号，
10 行明细走 `INDEX/MATCH`（键列 `发票号|序号`），小计/13% 税额/价税合计用公式，最后 `export_pdf` 导出。

| 指标 | 数值 |
|---|---|
| 整批 | **32 个 op，failed 0**，约 5.3 秒（含 Excel 导出 PDF） |
| 默认发票 | INV-2024-001 → 小计 10790.60、税 1402.78、合计 12193.38 |
| 布局 | 标题 A1:E1 合并居中；A6:E16 细边框；金额 `#,##0.00` |
| PDF | `artifacts/invoice-INV-2024-001.pdf`（约 62 KB，Excel `ExportAsFixedFormat`） |
| 回读校验 | **11/11 PASS**（VLOOKUP、逐行金额、合计、合并、下拉、PDF 合法性） |

### 新增 op

- `excel.merge`：合并单元格，`center:true` 时居中。`export_pdf` 本来就有（`scope=sheet|book`、`engine=auto|excel|libreoffice`）。

### 经验

- 明细用「发票号|序号」拼键 + `MATCH` 精确查找，比 `FILTER`/数组公式稳，也不依赖 365 动态数组。
- Excel 导出的 PDF 拿不到 `/Type /Page` 明文（对象流压缩），校验用 `%PDF-` 头 + `%%EOF` 尾 + 体积。

## 结论

模式成立：**语义层直连（COM）→ 批量 op → 回读校验 → 结构化小返回**，一条命令完成 6 步，**3.19 秒**，373 token，0 失败。
这套壳（协议、授权、expect、审计）跟具体应用无关，换成 Word / 浏览器 / Unity 只需要再写一个适配器和一份 `pack.json`。
## 2026-12-11：补四个高频 op + 图表外观

按「真实工作里最常被要、却一直得走 `com` 绕」的缺口补了四个 op，并把现有 op 的两个缺口补齐：

| op / 扩展 | 参数 | 说明 |
|---|---|---|
| `excel.comment` | `cell`、`action=add/read/delete`、`text` | 批注写/读/删；add 会先删旧批注再写 |
| `excel.hyperlink` | `cell`、`address`、`text` | 单元格超链接，显示文字缺省同 address |
| `excel.picture` | `path`、`at`、`width`/`height`（像素） | 以 `at` 为左上角锚点插图；不给宽高保持原图 |
| `excel.print` | `orientation`、`paper`、`zoom`、`fit_to_width`/`fit_to_height`、`print_area`、`title_rows`、`center` | 页面设置；`fit_to_width` 会先关掉 Zoom 再开 FitToPages |
| `excel.chart` 扩展 | `style`(1–48)、`legend=right/top/left/bottom/none`、`data_labels` | 图表样式、图例位置、系列数据标签 |
| `excel.validation` 扩展 | `input_title`/`input_message`、`error_title`/`error_message`、`show_input`/`show_error`、`no_dropdown` | 输入提示与错误提示；个别版本不支持的属性静默跳过 |

词表（图例/打印方向/纸张）落在 `Hta.Excel.Spec`，单测覆盖到 181 项；任务基准新增 `27-excel-extras.json`。

**环境前提（都是 Excel/沙箱的硬约束，不是 op 的参数问题）**：

- `excel.print`：Excel 的 `PageSetup` 依赖系统里至少一台打印机。没有打印机时连 `PageSetup.Orientation` 都取不到（`0x800A03EC`），此时 op **软跳过**：返回 `{"applied": false, "reason": "..."}`，不报错；`27-excel-extras.json` 因此不再断言 `Orientation=2`。
- `excel.picture`：在 **Low 完整性**会话里 Excel 连 PNG/BMP 都「导入此文件时出错」并弹模态框把 COM 卡死，所以基准 27 不含插图；该 op 在普通（Medium）桌面上手工验证（`Path.GetFullPath` 已修——`AddPicture` 不解析相对路径）。
- `excel.chart` 的 `data_labels`：部分 Excel 版本 `SeriesCollection.Item` 是方法而非属性，代码先按属性取、`0x80020003` 时退回按方法调（`PropOrCall`）。
## 2026-12-14：归属与多实例（「做 30 的时候又把 27 弹出来」）

**现象**：跑 `scripts\bench-excel.ps1` 时，前面的任务文件会在后面任务里重新冒出来
（用户看到 30 附近弹 27、32 弹 29）。窗口标题带文件名，说明是真工作簿窗口，不是空壳。

**查到的两个缺陷**（都不是"恢复会话"——硬杀 Excel 留下的恢复记录重启后不会自动恢复，
我做过对照实验：COM 打开 → 打改动 → `taskkill /F` → 重启，只出一个空的 `Excel` 窗口）：

1. **ROT 是全机器一张表，不看 pid**。`WaitForRot` 里 `Com.TryGetActive(ProgId)` 拿到的是
   *先登记* 的那个实例，传进去的 pid 只用于日志。冷启动实测会出现两个 EXCEL：

   `
   3,621 ms  EXCEL#34472 | 正在打开 - Excel     ← 带文档启动拉起的
   5,368 ms  （消失，被 DiscardLaunch 收掉）
   6,352 ms  EXCEL#3204  | 21-detail.xlsx - Excel ← CoCreateInstance 兜底新起的
   `

   附错实例的后果：工作簿开进 B，收尾时 `GetActiveObject` 关的是 A 里的簿，B 里那份一直开着；
   下一条任务再激活 B，旧窗口就"弹"回前台。

2. **带文档启动打开的簿不算自己的**。`LaunchAndAttach` 用 `Process.Start(path)` 让 Excel
   自己打开任务文件，随后 `Open()` 的 `FindOpen` 命中，走 `opened:"attached"` 分支——
   这条路径从不 `_openedBooks.Add(...)`，于是"我们拉起的"被当成"用户本来就开着"，
   `EndOfRun` 不关，桌面上留一个窗口。

**修法**（`src\Hta.Excel\ExcelAdapter.cs`）：

- `WaitForRot` 拿到 ROT 实例后用 `PidOf(app)`（`Hwnd` → `GetWindowThreadProcessId`）核对；
  不是要找的 pid 就打 trace、释放、继续等，不再"拿到就用"。
- 新增 `IsFromOurLaunch(app)` + `TrackOwned(book)`：命中已有的簿时，如果实例就是本进程
  带文档启动拉起的，登记进 `_openedBooks`（收尾照关），不再按"用户资源"放过。
- 新增 `CloseOwnBooksInOtherInstances`：收尾时如果还有第二个 EXCEL 进程，按窗口附着上去，
  把归属名单里同名的簿也关掉（`Saved=true` 先压住「是否保存」，再 `Close(false)`）；
  附着不上就跳过——收尾是尽力而为，不能把一次成功的请求变成失败。
- `SpawnAndAttach` 记下"启动前就有的进程"，失败时 `DiscardLaunch(proc?.Id, before)`
  收掉**本次新冒出来的所有** EXCEL（ShellExecute 会二次拉起，按单 pid 收会漏）。
- 多实例时优先挑"已经有窗口"的那个进程去等（`SafeWindowTitle`），别在空壳上白等一整个预算。

**`scripts\bench.ps1`** 新增 `Reset-OfficeRecovery`：强杀 Office 会在
`HKCU:\Software\Microsoft\Office\16.0\{Excel,Word,PowerPoint}\Resiliency\DocumentRecovery`
留下记录（值是二进制，路径以 UTF-16 编在里面），并在 `%APPDATA%\Microsoft\Excel` 留 `*.xlsb`、
`Word` 留 `*.asd`。每条 Office 任务开跑前、每次切组时按"路径里带 `artifacts` / `bench`"
筛着清——用户自己崩掉没保存的文档一条都不动。没有路径的条目（例如只剩一个 `APP-PPT` 的
PowerPoint 记录）无法归属，保持原样。

**验证**：先杀 EXCEL + 清恢复记录再跑整轮（冷启动），**12/12、14.6 秒**、跑完 EXCEL 进程 0、
窗口时间线里没有前置任务的窗口；热机复跑 12/12、14.3 秒。冷启动单条 trace 里能看到
`带文档启动：2273ms 时看到「受保护的视图」，这条附着路径放弃` → `收掉没能附着的 EXCEL.EXE`
（两个 pid）→ `按请求新起了一个 Excel 实例` → 收尾 `已关闭本次运行打开的工作簿：21-summary / 21-detail`。

## 2026-12-14：数据有效性读写、网络标记与导出 PDF 的打印机坑（E 组）

| 扩展 | 参数 | 说明 |
|---|---|---|
| `excel.validation` 的 `action` | `add`（默认）/`read`/`delete` | `read` 回 `{sheet, range, has, type, formula1, formula2, in_cell_dropdown}`；`delete` 调 `Validation.Delete` 回 `{sheet, range, deleted:true}`；`add` 仍是原来的 `type`/`source`/`operator`/提示文字那套 |
| `excel.open` 的 `unblock` | `true` | 打开前清掉 `Zone.Identifier`（网络标记）。不给就只报告：返回对象里多 `motw`/`unblocked` 两个字段 |
| `excel.read` / `excel.calc` 的错误值 | — | COM 的 `Value2` 把 `#DIV/0!` 读成 `-2146826281`，直接进 JSON 没人看得懂。`ExcelErrors`（`src\Hta.Core\ExcelErrors.cs`）译回 `#DIV/0!`、`#N/A`、`#REF!`、`#VALUE!`、`#NAME?`、`#NUM!`、`#NULL!`、`#GETTING_DATA` 八个标准文字；`expect cell` 的探测走同一条路，断言照 Excel 显示的样子写 |

- **为什么加 `unblock`**：从邮件/网页下载的工作簿带 `Zone.Identifier`（ZoneId=3），Office 会进「受保护的视图」，COM 里根本没有这份簿，`open` 卡到超时也打不开。与其让用户手点「启用编辑」，不如显式要求去掉标记——`Motw.Clear` 只在 `"unblock": true` 时才动文件，默认只报告（`motw:true`），不偷偷改用户文件的元数据。
- **`Motw`**（`src\Hta.Core\Motw.cs`）：`StreamPath` 是 `路径 + ":Zone.Identifier"`；`HasMark`/`Read`/`ZoneId`/`Clear`/`Describe`。`Clear` 对不存在或没权限返回 false，不抛。单测在非 NTFS 卷上打不上标记时会提前跳过并打一行说明。
- **导出 PDF 的打印机坑（环境）**：`export_pdf engine=excel` 走 `ExportAsFixedFormat`，机器上默认打印机是 `Microsoft Print to PDF`（端口 `PORTPROMPT:`）时 Excel 弹「打印机设置」模态框，COM 卡死；用户点取消后 op 报 `COM 调用失败 (0x800A03EC)：当前打印机不可用，请选择其他打印机`。同类虚拟打印机（Foxit 两个）也一样。
  - 基准 25/28/33/34 因此都改成 `engine=auto`（优先 LibreOffice，不需要打印机）；`engine=excel` 的按表导出在有静默打印机的机器上手工验，错误路径本身是清楚的（`RPC 调用失败` / `打印机不可用` + 「可以试 engine=libreoffice」的提示）。
  - 别在无人值守的机器上给 `engine=excel` 传 `scope=sheet` 跑批：弹窗会让整轮基准挂到超时。

- **错误值（2026-12-14 补）**：ead/calc/expect cell 三处统一走 ExcelErrors.Map。普通负数（比如 -1）不会被误认，只有 8 个标准错误码会翻译；读回的数据因此可以直接给人看，也能直接和 #DIV/0 这样的断言比。

新基准：`33-excel-comment-validation.json`（validation 的 add→read→delete 与 comment 的中文往返）、`34-excel-motw.json` + `34-excel-motw.pre.ps1`（钩子先复制 `blank.xlsx` 并写 `Zone.Identifier`，再让 `open unblock=true` 打开）。
