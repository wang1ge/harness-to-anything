# Excel 项目示例

用 datacamp 那篇「12 个 Excel 项目」当需求清单：每个项目一个目录，结构统一：

```
examples/excel-projects/<编号>-<名字>/
  make_data.py      生成确定性数据集（固定随机种子）
  data/             原始数据 + expected.json（真值）
  recipes/*.json    交给 hta run 的操作序列
  artifacts/        跑出来的成品工作簿
  verify.py         用 openpyxl 读回产物、跟真值比对
```

## 为什么这样组织

- **数据集可重建**：任何人 `python make_data.py` 都得到同一份 100 行数据，避免「我这跑通了」的玄学。
- **recipe 是可执行文档**：一个 JSON 就是一份"怎么用 XLOOKUP/透视表/图表"的说明书，模型直接照抄。
- **verify 不看"调用成功"，只认算出来的值**：公式错一位就会被抓出来，而不是靠肉眼看图。

## 运行方式

```powershell
# 1. 只有第一次需要生成数据
python examples/excel-projects/02-budget/make_data.py

# 2. 用成品命令跑（需要 Excel；权限为 Medium 时最稳）
.\scripts\hta.cmd run examples/excel-projects/02-budget/recipes/02-budget.json -w

# 3. 回读校验
python examples/excel-projects/02-budget/verify.py
```

## 目前状态

| 项目 | 数据集 | recipe | 依赖的新 op | 状态 |
|---|---|---|---|---|
| ② 个人预算跟踪器 | ✅ 100 行 | ✅ | sheet/calc/format/condformat/chart/width/freeze | ✅ 跑通 |
| ① 客户流失分析 | ✅ 100 行 | ✅ | pivot/filter | ✅ 跑通 |
| ⑥ 库存管理仪表板 | ✅ 100 行 | ✅ | 仅公式（XLOOKUP）+ 已有 filter/chart | ✅ 跑通 |
| ④ 销售仪表板 | ✅ 100 行 | ✅ | pivot + chart 的 byColumns + width 的 widths | ✅ 跑通 |
| ⑨ 数据清理 | ✅ 100 行 | ✅ | dedupe（新） | ✅ 跑通 |
| ⑦ 财务报表 | ✅ 100 行 | ✅ | format 的 border（新参数） | ✅ 跑通 |
| ⑧ 员工调查 | ✅ 100 行 | ✅ | 无（condformat 需显式 sheet） | ✅ 跑通 |
| ⑪ 订单跟踪 | ✅ 100 行 | ✅ | 无（freeze 在新表上不稳，未使用） | ✅ 跑通 |
| ③ 运费计算器 | ✅ 100 行 | ✅ | 无 | ✅ 跑通 |
| ⑤ 动态图表 | ✅ 100 周 | ✅ | name（已加，图表用 IF 辅助列） | ✅ 跑通 |
| ⑫ 项目排程 | ✅ 100 行 | ✅ | WORKDAY + 公式甘特（condformat 公式 + calc） | ✅ 跑通（24 op，9/9） |
| ⑩ 发票生成器 | ✅ 100 行 | ✅ | merge（新）+ export_pdf | ✅ 跑通（32 op，11/11） |

## 已补的 Excel op

原有：`open / info / read / write / sort / save / export_pdf`。

新增（项目②驱动）：

- `sheet`：add / rename / delete / select
- `calc`：整本或区域重算，按区域时顺带回读结果
- `format`：粗斜体、字号、字色、填充、数字格式、换行、对齐
- `condformat`：单元格值比较或公式表达式，可清空
- `chart`：column/bar/line/line_markers/pie/doughnut/area 等
- `width`：列宽自适应或指定
- `freeze`：冻结窗格

新增（项目①驱动）：

- `pivot`：建透视表（rows/cols/values + count/sum/average/max/min）
- `filter`：自动筛选（field/criteria/operator），返回可见行数
- `dedupe`（项目⑨驱动）：按列去重（Excel RemoveDuplicates），返回剩余行数

新增（项目④驱动，都是参数不是新 op）：

- `chart` 的 `byColumns`：`SetSourceData(..., xlColumns)`，饼图要它才是 1 系列多扇区
- `width` 的 `widths`：`{"A":22,"B":14}` 逐列设宽
- `pivot` 的布局：`at` 处是「求和项:…」，表头在第 `at+1` 行，数据从 `at+2` 行开始

注意：`write` 写以 `=` 开头的字符串就是写公式（Excel 的 Value2 语义），公式用的是英文函数名 + 逗号，
跟界面语言无关。
