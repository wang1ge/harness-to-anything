# `excel.com`：受控的通用出口（2026-12-10）

> 一句话：**先把高频路径做成 op，剩下长尾交给 `excel.com` + `hta discover`**——查得到的成员名与常量值，能直接拼成一次调用；执行面仍受能力授权、拒绝名单和 audit 约束。

## 1. 为什么需要它

Excel 有 673 个可检索类型 / 10 134 个成员，而包只暴露 21 个 op。每加一个 op 都要写适配器、测试、文档、重打包；但「把某个图表的图例挪到顶部」这种需求，可能一年只出现一次。

两种极端都不对：

- **只写 op**：覆盖不全，AI 遇到没封装的功能只能干瞪眼；
- **开放任意 COM**：等于把 `Application.Run`、`Quit`、`SendKeys` 全交出去，隔离与审计白做。

`excel.com` 取中间：**成员名与参数由调用方给，能不能调由规格层决定**（`src/Hta.Excel.Spec/ComSpec.cs`）。

## 2. 调用契约

```json
{ "op": "excel.com", "args": {
    "steps": [
      { "get": "ActiveSheet" },
      { "get": "Range", "args": ["A1:B3"] },
      { "get": "Font" }
    ],
    "set": { "name": "Bold", "value": true }
} }
```

| 字段 | 必填 | 说明 |
| --- | --- | --- |
| `steps` | 是（除非只设 `Application` 自己的属性） | 从 `Application` 起逐级取成员。每项是字符串 `"ActiveSheet"` 或 `{"get":"Range","args":["A1:B3"]}` |
| `call` | 否 | 最后一个成员按方法调，`{"name":"AutoFit","args":[]}`；`args` 可省略 |
| `set` | 否 | 设最后一个成员的值，`{"name":"Value2","value":"via-com"}`；`value` 必须有（可以是 `null`） |

规则与边界（都由 `ComSpec.Parse` 检查，**在碰 Excel 之前**就报错）：

- `call` 与 `set` 互斥，最多一个；
- `steps` 最多 **12 级**；
- 成员名**不能带点号**——`"Sheet1.Range"` 会被拒，要求逐级写（否则一眼看不出路径深度，也没法逐级判权）；
- 参数只支持 JSON 标量、`null`、以及它们的嵌套数组（COM 对象参数无法从 JSON 传）；
- `get` 带参数时走属性取（`Range("A1")`、`Cells.Item(2,1)` 都是属性）；`call` 先按方法调，遇到 `DISP_E_MEMBERNOTFOUND` 再按带参属性取——`Item`/`Offset` 这类两种写法都通。

补充：`Application` 自己也是合法的 `steps` 空路径——`{"steps":[],"set":{"name":"DisplayAlerts","value":false}}` 会设到 Application 上。

## 3. 安全边界

| 约束 | 落点 |
| --- | --- |
| 能力声明 | `pack.json` 里 `excel.com` 的 `caps` 是 `["com"]`，与其它 Excel op 同级；没有 `com` 授权就调不到 |
| 拒绝名单 | `run` / `evaluate` / `executeexcel4macro` / `shell` / `sendkeys` / `quit` / `ontime` / `onkey` / `registerxll`（大小写不敏感），命中即报「会执行代码或退出 Excel，excel.com 不允许（需要就走专用 op）」 |
| 资源授权 | `excel.com` 不改变 `grants.fs`：动文件仍要落在清单允许的目录里（`open`/`save`/`export_pdf` 才碰 fs） |
| 审计 | 每次调用记 `excel.com` 与路径字符串（如 `Application.ActiveSheet.Range("B2").Value2 = "via-com"`），不展开成参数细节 |
| 返回值 | 标量原样、二维数组转行优先、COM 对象给 `{comObject:"$A$2" / "Chart 1" / "Sheet1"}`（依次试 `Name`/`Address`/`Text`） |
| 层级 | `layer: "L2"`——比包内 L0 的 op 高一档，出问题先怀疑通用出口的调用形状 |

## 4. 实测（2026-12-10 22:25，Medium 会话，Excel 16）

8 个 op，全部 ok，总 3 917 ms（首次 `open` 附着已运行的 Excel 耗时 3 590 ms，其余都是毫秒级）：

| 调用 | 结果 | 耗时 |
| --- | --- | --- |
| `ActiveSheet.Range("A1").Value2` | `"名称"` | 23 ms |
| 设 `Range("B2").Value2 = "via-com"` | 读回 `via-com` | 5 ms |
| `ActiveSheet.Cells.Item(2, 1)`（带参属性） | `{comObject:"$A$2"}` | 5 ms |
| 设 `Range("A1:B3").Font.Bold = true` | 三步路径（Range → Font → Bold） | 158 ms |
| `excel.read A1:B3` 复核 | `[["名称","值"],["甲","via-com"],["乙",2]]` | 36 ms |

被拒对照（同样在 Medium 会话）：

```
excel.com {"steps":"Run","call":{"name":"Anything"}}
  → 成员 Run 会执行代码或退出 Excel，excel.com 不允许（需要就走专用 op）  295 ms
excel.com {"steps":"ActiveSheet","set":{"name":"SendKeys",…}}
  → 成员 SendKeys 会执行代码或退出 Excel…  5 ms
excel.com {"steps":[{"get":"Sheet1.Range"},…]}
  → 成员名里不要写点号：Sheet1.Range（逐级写成多个 step）  0 ms
```

## 5. 和 `hta discover` 配合

`discover` 给名字与常量值，`excel.com` 负责执行——两步都不启动 Excel：

```powershell
.\scripts\hta.cmd discover excel 柱状图          # → XlChartType.xlColumnClustered = 51
.\scripts\hta.cmd discover excel Chart.ChartType # → ChartType() [读写] → XlChartType
```

得到的常量直接当参数用：

```json
{ "op": "excel.com", "args": {
    "steps": [ { "get": "ActiveSheet" }, { "get": "ChartObjects" }, { "get": "Item", "args": [1] }, { "get": "Chart" } ],
    "set": { "name": "ChartType", "value": 51 }
} }
```

## 6. 已知边界

- **不能调事件、回调、宏**：`Run`/`OnTime`/`OnKey` 在拒绝名单里；
- **不能传 COM 对象参数**：JSON 只有标量与数组；要「把 A1 的值写到 B1」得两次调用，或走专用 op；
- **路径要逐级写**：没有自动展开，`Application.ActiveSheet.Range("A1").Font.Bold` 是 4 个 step；
- **不支持命名参数**：`Com.Run` 按位置传参，`SaveAs(FileName, FileFormat, …)` 里省略中间参数就得用专用 `save` op；
- **`Cells` 别只传一个参数**：`Cells` 无参或单参都落在 A1；`Cells(1048576,1)` 才是「A 列最后一行」，配 `End(-4162)`（xlUp）才拿得到末行号，否则 `End` 出来恒为 1（基准 37 踩过）；
- **能收字符串区域的地方直接给字符串**：`ListObjects.Add(1, "A1:C5", false, 1)`、`Range("A1")` 都不需要先拿 COM 对象（基准 35）；
- **写受保护的工作表会抛** `0x800A03EC`：先 `Unprotect` 再写；别在主流程里故意写受保护区域（基准 36）；
- **状态不跨 op**：`--app-host` 进程态复用有共享实例，但 user 隔离档每 op 一进程，别指望 `excel.com` 改的临时状态留到下一个 op；
- **隐藏表要改 `Visible`**：`sheet` 只做增删改选，0=隐藏、-1=显示，读回 `Visible` 证明生效（基准 41）；
- **页眉页脚是 `PageSetup` 的字符串属性**：`CenterFooter`/`LeftHeader` 里 `&P`/`&N` 是页码占位符，读回是原样文本（基准 42）；
- **条件格式读 `FormatConditions.Item(1).Type`**：1=xlCellValue，`Count` 归零才算清掉（基准 43）；
- **保护工作簿结构传第二参**：`Workbook.Protect("pw123", true)`，读 `ProtectStructure`；解锁后新增表照常（基准 46）；
- **`PageSetup` 的属性只能用 `get` 读**：`steps:[{get:"ActiveSheet"},{get:"PageSetup"},{get:"PrintTitleRows"}]` 才拿得到值；用 `call` 取 `PrintTitleRows` 会报 `0x800A03EC`（基准 49）；
- **打开后活动表是最后一张**：多表工作簿里读 `PageSetup`/`FilterMode` 前先 `excel.sheet {action:"select"}`，否则读到的是最后一张表（基准 49/50 踩过）；
- **`Names` 里混着 Excel 自己的名字**：`_FilterDatabase`（自动筛选）、`_xlnm.*`（打印区域）都算一条；`name action=list` 会跳过 `_` 开头，`Count` 却包含它们（基准 52）；
- **读到 null 会报错**：`PrintArea` 没设时读它，`excel.com` 报「路径断在 PrintArea：返回了 null」——这是设计，空值断言要「先设再读」；- **返回的对象不可再用**：`{comObject:"$A$2"}` 只是展示，不能把它当作下一个 op 的输入。

## 7. 什么时候该把它升格成 op

同一段 `excel.com` 调用被重复写第三次，就该考虑升格：加 op 能拿到 `expect`、`dry-run`、`verify`、diff 和更精确的审计。判断标准写在 `docs/app-packs.md` §4.13。