# 文档模板（Word / PPT / Excel）

> 2026-12-14 02:07 起可用。目标：让「按公司模板出纪要/周报/季度回顾」这类任务不用记绝对路径，
> 把模板丢进一个目录，op 里写模板名就行。

## 1. 模板放哪

按优先级：

| 来源 | 路径 | 用途 |
| --- | --- | --- |
| `HTA_TEMPLATES` 环境变量 | 它指向的目录 | 测试、便携、给某个项目指定专属模板 |
| `HTA_HOME` | `<HTA_HOME>\templates` | 仓库里的默认配置就是 `.tools\hta`，所以开发时是 `.tools\hta\templates` |
| 都没有 | `%APPDATA%\hta\templates` | 交互用户直接能写（`%LOCALAPPDATA%` 在沙箱里常被拒，所以没选它） |

```powershell
# 看一眼目录里有什么（顺手把目录建出来）
.\scripts\hta.cmd templates
.\scripts\hta.cmd templates --open     # 开资源管理器
```

各类型认的扩展名（按顺序找，先命中先用）：

| 类型 | 扩展名 |
| --- | --- |
| Word | `.docx` `.dotx` `.doc` `.dot` |
| PowerPoint | `.pptx` `.potx` `.ppt` `.pot` |
| Excel | `.xlsx` `.xltx` `.xls` `.xlt` |

## 2. 怎么用

`word.open` / `ppt.open` / `excel.open` 都多了一个 `template` 参数：模板名（不带扩展名）或模板文件路径。

```json
{"ops":[
  {"op":"word.open","args":{"path":"artifacts/weekly.docx","template":"周报"}},
  {"op":"word.replace","args":{"find":"{{标题}}","replace":"第 50 周"}},
  {"op":"word.save","args":{}},
  {"op":"word.export","args":{"path":"artifacts/weekly.pdf"}}
]}
```

语义：

- `template` 相当于「带模板的 create」——把模板**复制**到 `path` 再打开，模板文件本身永远不动。
- `path` 已存在时：必须显式 `overwrite:true` 才会被模板覆盖；否则报
  `目标已存在：<path>（要用模板覆盖请加 overwrite=true）`（Excel 的提示带引号：`"overwrite": true`）。
- 返回里多两个字段：`opened:"template"` 与 `template:"周报.docx"`，便于断言和排查。
- 模板可以给绝对路径或相对路径，只要文件真的存在——适合把模板放在仓库里跟着走。
- 模板缺失时的报错会带上目录与**现有模板清单**，模型能据此改参数：
  `模板不存在：周报（Word 模板放在 …\templates；现有模板：月报.docx、台账.xlsx）`

## 3. 实测（2026-12-14 02:06，Medium）

`artifacts\tmp\tplprobe\` 里的探针（`probe.ps1` / `probe2.ps1`）：

| 用例 | 结果 |
| --- | --- |
| 建模板：`word.open create` + `write` + `save` | ok，落盘 14 285 字节 |
| 按名字用：`word.open {path:out.docx, template:"月报"}` | `opened:"template"`、`template:"月报.docx"`；`read` 命中 `data_contains` |
| PPT：模板 `季度.pptx`，`ppt.open template` | `opened:"template"`；`read` 读到第 1 页标题文字 |
| Excel：模板 `台账.xlsx`，`excel.open template` | `opened:"template"`；`read A1:B2` 读到 `差旅` |
| 目标已存在、没给 `overwrite` | exit 2，报「目标已存在」 |
| 目标已存在、`overwrite:true` | 从模板重建，`read` 仍是模板正文 |
| 模板不存在 | exit 2，报「模板不存在」+ 目录 + 现有模板清单 |
| `hta templates` | 三类各列出实际文件名 |

单测另钉住：`Templates.Resolve` 按名字/带扩展名都能找到、`Dir` 跟随 `HTA_HOME`、缺模板的异常文案带目录与清单、
三个包的 `open` 都声明 `template` 且适配器里真的调用 `Templates.Resolve(template, "<kind>")`。

## 4. 注意

- 模板目录里的文件按扩展名白名单过滤；`.dotm` / `.potm`（带宏）**不在**白名单里——宏模板会被 Office 拦，
  也不该由自动化默默执行。
- `template` 只管「新建」；想打开一个现成的模板本身（而不是复制一份）就直接 `path` 指过去。
- 模板是二进制复制，不做占位符预替换——占位符照旧走 `word.replace` / `ppt.fill`。