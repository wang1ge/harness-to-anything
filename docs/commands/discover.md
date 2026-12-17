# `hta discover`（2026-12-11）

> 一句话：**把「我想要个带边框的柱状图」翻成 COM 成员名与常量值**——查元数据，不启动 Excel。

## 1. 用法

```bat
hta discover <app> <关键词> [--limit N] [--json] [--pretty]
```

- `app` 目前只有 `excel` 有对象模型目录；其它包会明确说「{app} 还没有对象模型目录（目前只有 excel）…」。
- `--limit` 默认 20，上限 200。
- `--json` 直接出结构化结果；不加就出人读的文本。
- 无位置参数时打印用法并返回退出码 1。
- **没命中返回退出码 2**（脚本里可据此判断要不要换词）。

## 2. 输出长什么样

实测 `hta discover excel 柱状图 --limit 3`：

```
「柱状图」→ 检索词：XlChartType.xlColumnClustered、Chart.ChartType、柱状图

Chart（149 个成员）
  ChartType()  [读写] → XlChartType

XlChartType（81 个成员）
  xlColumnClustered = 51  [常量]
```

- 第一行给出**实际用来检索的词**（别名展开后的结果），词不对时先看这行。
- 按类型分组，组头是「类型名（成员数）」；**组按该类型内最好得分排序**，同分按类型名；组内按得分降序。
- 每个成员带标记：`[方法]` / `[只读]` / `[只写]` / `[读写]` / `[常量]`，常量直接给数值。
- 类型名后面的 `→ 返回类型` 说明成员返回什么，便于继续往下钻。
- **`--limit` 数的是「类型」个数，不是行数**——一个类型命中后它的成员会整组给出，所以 `--limit 3` 最多出 3 个类型。

## 3. 检索怎么匹配

- 中文提问先查别名表：`aliases.json` 里该词映射到一个或多个英文类型名/成员名/常量名，再加上原词一起检索。
- 每个检索词先按「类型名或成员名的精确匹配」解析；一个都没命中时退回模糊搜索（子串/前缀，按得分排序）。
- 词太泛（如「格式」）会命中多个类型，配合 `--limit` 收窄，或换成更具体的词（「条件格式」「图例」）。

## 4. 典型用法

```bat
:: 想知道「合并单元格」对应哪个成员
hta discover excel 合并单元格 --limit 5

:: 找图表类型常量
hta discover excel 圆锥图 --limit 5

:: 给脚本用
$hits = hta discover excel 数据标签 --json | ConvertFrom-Json
```

拿到成员名后，用 `excel.com` 的 `steps` 拼调用：

```json
{ "op": "excel.com", "args": {
    "steps": [ "ActiveSheet", { "get": "ChartObjects", "args": [1] }, "Chart", "ChartTitle" ],
    "set": { "name": "Text", "value": "七月销售" }
} }
```

## 5. 坑位

- `discover` 只查元数据，**不验证这条调用参数对不对**；参数类型/个数错了要到 `excel.com` 执行时才报。
- 对象模型目录是按 Excel 版本抓的（当前 673 类型 / 10 134 成员）；本机 Office 版本差异可能导致个别成员不存在。
- `x` 型成员（隐藏/内部）在目录里存在但调用常失败，优先选文档化的成员。