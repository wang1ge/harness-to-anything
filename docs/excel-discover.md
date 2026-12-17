# Excel 对象模型目录与 `hta discover`

Excel 有 **1 000 多个 COM 类型、2 万多个成员**。AI 只读我们封装的 9 个 op 时，
遇到「给折线图加数据标签」「按列求和」这类需求就只能猜；猜错的代价是启动一次 Excel
（Medium 下 13 秒）才发现方法不存在。

`hta discover` 把 Excel 的类型库导成一份可检索的目录，让 AI **在动手之前先查**：
名字对不对、要几个参数、返回什么类型。

```
$ hta discover excel 数据标签
「数据标签」→ 检索词：DataLabels、Series.HasDataLabels、Series.ApplyDataLabels、数据标签

Series（69 个成员）
  ApplyDataLabels(Type, LegendKey, AutoText, HasLeaderLines, ShowSeriesName, …)  [方法] → variant
  HasDataLabels()  [读写] → variant

DataLabels（37 个成员）
  Default()  [方法] → variant
  …
```

枚举常量也查得到值（这是 E2 补上的第二步）：

```
$ hta discover excel 柱状图
「柱状图」→ 检索词：XlChartType.xlColumnClustered、Chart.ChartType、柱状图

Chart（149 个成员）
  ChartType()  [读写] → XlChartType

XlChartType（81 个成员）
  xlColumnClustered = 51  [常量]
```

## 1. 目录从哪来

| 步骤 | 位置 | 说明 |
|---|---|---|
| 探针 | `.tools\TypeLibProbe\`（不入库） | 用 `LoadTypeLibEx` 读 `EXCEL.EXE` 的类型库，导出 `.tools\TypeLibProbe\object-model.json`（4.9 MB，含枚举常量） |
| 剪枝 | `scripts\build-object-model.ps1` | 去样板、去重、折叠签名，输出 `src\Hta.Excel\object-model.json` |
| 打包 | `src\Hta.Excel\Hta.Excel.csproj` | 作为嵌入资源 `Hta.Excel.object-model.json`，随包 dll 分发 |
| 检索 | `src\Hta.Core\ObjectModel.cs` | `Find / Resolve / Search / Discover`，与 app 无关，别的包也能用 |

探针的结论与复现步骤见 `docs/excel-object-model-probe.md`。
目录是**构建期生成**的，运行时不依赖 Office——`discover` 不会启动 Excel。

体积：原始导出 1 035 类型 / 24 820 成员 / 4.9 MB；剪枝后 **673 类型 / 10 134 成员 / 594 KB**
（其中 282 个枚举、2 328 个常量），`Hta.Excel.dll` 693 KB。

重新生成：

```powershell
# 前提：.tools\dotnet 已就绪
# 1) 探针（需本机装了 Office；直接跑 exe，别给 dotnet run 传多余参数）
.tools\dotnet\dotnet.exe build .tools\TypeLibProbe\TypeLibProbe.csproj
.tools\TypeLibProbe\bin\Debug\net10.0\TypeLibProbe.exe
# 2) 剪枝（脚本存 UTF-8 BOM，否则 PS 5.1 按 GBK 解析报 Unexpected token）
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build-object-model.ps1
# 3) 再单独编 Excel 包（CLI 不引用它，dotnet build Hta.Cli 不会编到）
dotnet build src\Hta.Excel\Hta.Excel.csproj
```

> 注意：`dotnet run --project … -m:1` 会把 `-m:1` 当成程序参数传进去，导出文件会变成
> 工作区根目录下的 `-m:1`（一个 NTFS 备用数据流，路径不可用）——先 build 再直接跑 exe。

## 2. 剪枝规则（为什么签名看起来"少了东西"）

| 规则 | 例子 | 原因 |
|---|---|---|
| 丢 IUnknown/IDispatch 样板 | `QueryInterface`、`AddRef`、`Invoke`、`_NewEnum` | 每个类型都有，检索时全是噪声 |
| 同名类型合并，保留成员最多的一份 | `_Chart` / `IChart` → `Chart` | Excel 类型库把同一批成员存三份 |
| 丢占位成员 | `_Dummy1`、`Dummy` | 类型库生成器的填充物 |
| 优先不带下划线的名字 | `_SaveAs` → `SaveAs` | 同一成员的两个版本 |
| get/put 合成一条 | `k = get` / `put` / `get/put` | 属性在类型库里是两个函数 |
| 折叠 `[out, retval] RHS` | `Value(RangeValueDataType, lcid, RHS) → VT_HRESULT`<br>→ `Value(RangeValueDataType, lcid) → variant` | RHS 是 C 风格返回值占位，参数名没有信息量 |
| 保留枚举常量及其值 | `XlChartType.xlColumnClustered = 51` | 常量在类型库里是 `TKIND_ENUM` 下的 `VARDESC`，值从 `lpvarValue` 读 |

`hta discover` 显示的中文类型名是**翻译过**的 `k` 字段，不是 Office 的本地化名字。

## 3. 中文别名表

`src\Hta.Excel\aliases.json`：`{"数据标签": ["DataLabels", "Series.HasDataLabels", "Series.ApplyDataLabels"]}`。

- 词条三种写法：类型名（`Chart`）、类型.成员（`Chart.ChartType`）、裸成员（`FreezePanes`）。
- 以 `_` 开头的键（如 `_comment`）是注释，加载时跳过。
- 每条词条都必须能解析到类型或成员——`tests\Hta.Tests` 里有一条测试遍历全表，
  写错一个名字就会 FAIL（这一条拦住过 `Columns.AutoFit`、`Workbook.Open` 这类错误）。
- 覆盖范围：图表、数据标签、坐标轴、透视表、切片器、条件格式、排序筛选、冻结窗格、
  导出 PDF、单元格/区域、合并、边框字体填充、数字格式、公式重算、查找替换、复制粘贴、
  命名区域、批注、工作表/工作簿、保存关闭、保护、图片形状、智能表格、样式、视图。

## 4. 检索行为

| 检索词 | 打分 | 说明 |
|---|---|---|
| `Chart.ChartType` | 240 | 精确成员 |
| `Chart` | 220 + 6 条样例 200 | 精确类型，附带"能干活"的样例方法 |
| `AutoFit`（裸成员名） | 210 | 所有类型里叫这个名字的成员 |
| 其余 | 150/120/80 | 精确 / 前缀 / 包含（类型名 +20） |

- 样例方法优先挑 `Add`/`Create`/`Open`/`Save`/`Export` 这类动作，再挑带参数的调用、
  有具体返回类型的属性；`Application`/`Creator`/`Parent` 和老式 `Arcs`/`Lines` 被排除。
- **`--limit` 数的是类型**，不是行：否则一个类型刚命中标题，它的样例方法就被截掉了。
- 一个词都没命中时回退成对原文的包含搜索；输出 `--json` 可直接给脚本用。

## 5. 已知边界

- **枚举只有常量名与值，没有本地化名字**：`XlChartType.xlColumnClustered = 51` 能查到，
  但「柱状图」这种中文对应关系靠别名表，不是 Office 提供的。
- **不能顺着对象走**：`Chart.SeriesCollection` 返回 `object`，目录里没有"从 Chart 怎么到 Series"的路径，
  这类链式知识靠别名表补（如 `Series.ApplyDataLabels`）。
- **不是万能出口**：目录只解决"知道名字和签名"；真正调用任意成员用 `excel.com`（2026-12-10 已落地，见 `docs/excel-com.md`——`steps` 逐级取成员，末尾 `call`/`set`）。
- 目录是**类型库**的静态快照，不反映当前工作簿里有哪些对象。

## 6. 常见问题

**`生成失败。0 个警告 0 个错误`**：MSBuild 复用了上一个进程留下的节点（常见于先跑过沙箱会话）。
构建前设 `MSBUILDDISABLENODEREUSE=1` 或加 `-m:1`。

**`At …build-object-model.ps1:36 char:1 + } + Unexpected token '}'`**：
PowerShell 5.1 按 GBK 读无 BOM 的 UTF-8 脚本，中文注释被解析坏。
用 `[IO.File]::WriteAllText($p, $t, (New-Object Text.UTF8Encoding($true)))` 存成 UTF-8 with BOM。

**`hta discover` 说"没有命中"**：先 `hta apps` 确认 excel 包已安装；再 `hta discover excel Chart`
看目录是否加载（能列出 Chart 的成员就说明目录没问题）；也可以用 `--json` 看检索词展开成了什么。