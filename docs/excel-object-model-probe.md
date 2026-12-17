# Excel 对象模型探针（2026-12-10）

> 目的：回答「Excel 功能那么多，怎么让 AI 知道能做什么」，而不是一条功能一个 op。
> 结论：**类型库可以完整读出来（1 035 类型 / 24 820 成员，含 282 枚举 / 2 328 常量），但只有英文名、零文档**——所以「探索」= 结构自动导出 + 中文别名与说明人工沉淀，不是找现成答案。

## 1. 怎么加载（本机的坑）

`Excel.Application` 的 CLSID `{00024500-0000-0000-C000-000000000046}` 下**没有 `TypeLib` 子键**（HKCR 的 64/32 位视图都查过），所以 `QueryPathOfRegTypeLib` 这条路不通。类型库内嵌在 `EXCEL.EXE` 里：

```
HKCR\Excel.Application\CLSID → {00024500-…}
HKCR\CLSID\{00024500-…}\LocalServer32 → "C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE" /automation
LoadTypeLibEx(EXCEL.EXE, REGKIND_NONE) → ITypeLib（libname=Excel，版本 1.9，lcid=0）
```

纯 .NET 即可（`System.Runtime.InteropServices.ComTypes.ITypeLib` / `ITypeInfo`，无互操作程序集、无 Office PIA、不启动 Excel）。

## 2. 实测数字

| 指标 | 值 |
| --- | --- |
| 类型（ITypeInfo） | 1 035，其中 753 个有成员、746 个接口、**282 个枚举** |
| 成员（函数/属性/常量） | **24 820**（含 **2 328 个枚举常量**，如 `xlColumnClustered = 51`） |
| 导出 JSON | 4.9 MB（未剪枝；剪枝后 594 KB / 673 类型 / 10 134 成员） |
| 带 doc string 的成员 | **0**——Excel 类型库不带帮助文本 |
| 中文成员名 | **0**——全是英文（`Chart`、`PivotTable`） |
| 参数名 | **有**：`_Chart.SetSourceData(Source, PlotBy)`、`_Worksheet.Range(Cell1, Cell2)` |
| 返回值类型 | **可解析**：`Workbooks`、`Range`、`XlChartType` 等 |
| IUnknown 样板成员 | 2 716 条（12%），剪掉即可 |

能读到的成员形如：

```
_Chart.HasTitle        get  bool
_Chart.HasTitle        put  void
_Chart.SetSourceData   method (Source, PlotBy) -> void
_Chart.ChartType       get  XlChartType
_Worksheet.Range       method (Cell1, Cell2) -> Range
```

## 3. 对产品的含义

1. **结构可以自动导出**：类型、成员、参数、返回值、读写方向都能拿到 → `object-model.json` 可以在打包时生成，随包分发，`hta discover excel 图表` 检索它。
2. **中文检索必须靠别名表**：类型库 0 个中文名。`图表 → chart`、`透视表 → pivottable`、`条件格式 → formatcondition` 这类映射要人工维护（首批 60–100 条覆盖高频任务即可），否则用户用中文问就是 0 命中。
3. **成员说明也要人工写**：类型库没有 doc string，`Help` 全空。这不影响"能不能调用"（名字+参数够了），但影响"AI 该选哪个"——所以高频成员的 one-liner 和 `recipes` 要人工沉淀（和包自描述是同一件事）。
4. **剪枝后再分发**：去掉 IUnknown 7 个样板成员、合并同名的 get/put、截断超长类型列表，预计 1–1.5 MB；也可以只随包带"高频 200 个类型 + 全部成员名"的索引，全量放仓库。
5. **通用出口才有意义**：检索到 `_Chart.SetSourceData(Source, PlotBy)` 之后，必须有一个能真调用它的出口（`excel.com`），否则导出只是词典。两者必须一起做。

## 4. 复现

探针工程在 `.tools/TypeLibProbe/`（不入库）：

```powershell
$env:DOTNET_ROOT = ".tools\dotnet"
.tools\dotnet\dotnet.exe .tools\TypeLibProbe\bin\Debug\net10.0\TypeLibProbe.dll .tools\TypeLibProbe\object-model.json
```

输出：`types_with_content=753 interfaces_with_members=746 members=22492 chinese_member_names=0`、`written=…\object-model.json bytes=4531835`。

关键 P/Invoke：

```csharp
[DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
static extern void LoadTypeLibEx(string path, REGKIND regKind, out ITypeLib typeLib);
// 遍历：GetTypeInfoCount / GetTypeInfo / GetTypeAttr(cFuncs) / GetFuncDesc / GetNames / GetDocumentation
```

## 5. 后续状态（2026-12-10 晚）\n\n- ✅ `hta discover excel <关键词>` 已完成（`docs/excel-discover.md`），枚举常量走 `TKIND_ENUM` 已带值。\n- ✅ 导出/剪枝脚本已固化进仓库：`scripts/build-object-model.ps1`。\n- ✅ 别名表已落地：`src/Hta.Excel/aliases.json`（84 键 / 180 词条）。\n- ⬜ 受控通用出口 `excel.com`（`{"type":"Chart","method":"SetSourceData","args":[...]}`，走 `caps:["com"]` + `grants` + `audit`）仍待做。\n\n### 原计划（留档）

- `hta discover excel <关键词>`：读包内 `object-model.json` + 别名表，输出 `类型.成员(参数) -> 返回值`，支持 `--type Chart`、`--limit`。（已做）
- `scripts/typemodel.ps1`：打包时从 EXCEL.EXE 重新导出 + 剪枝 + 校验（Office 升级后成员会变）。
- 受控通用出口 `excel.com`：`{"type":"Chart","method":"SetSourceData","args":[...]}`，走 `caps:["com"]` + `grants` + `audit`。
- 别名表 `excel-aliases.json`：中文 → 英文成员/类型，首批 60–100 条。