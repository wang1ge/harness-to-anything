# `hta pdf`（2026-12-11）

> 一句话：**纯 LibreOffice 的文档转 PDF**——不碰 Office 进程，不需要 Excel 授权，也不会有「打印机设置」弹框。

## 1. 用法

```bat
hta pdf <输入文件> [--out|-o <输出.pdf>] [--pretty]
```

- 输入可以是 `.xlsx` / `.docx` / `.pptx` / `.ods` 等 LibreOffice 认识的格式。
- 不给 `--out` 时输出到输入文件同目录的 `同名.pdf`（由 `PdfConverter` 决定）。
- 无参数报「用法: hta pdf <文件> [--out 输出.pdf]」。
- 输出目录不存在时先建。

## 2. 输出

```json
{ "ok": true, "pdf": "C:\\work\\report.pdf", "bytes": 30043, "ms": 3312 }
```

失败时 `ok:false` + `error`（通常是找不到 `soffice.exe` 或文件被占用），退出码 2。

## 3. 与 `excel.export_pdf` 的分工

| 场景 | 用哪个 |
| --- | --- |
| 工作簿已打开、要带 Excel 的页面设置/打印区域 | `excel.export_pdf`（engine=excel 或 auto） |
| 只是把文件转 PDF、不想起 Office | `hta pdf` |
| 低完整性会话（沙箱） | `hta pdf`，或 `excel.export_pdf` 的 auto（会自动改走 LibreOffice） |
| 要求字体/分页与 Excel 完全一致 | `excel.export_pdf` 的 `engine:"excel"`（但需要 Medium 与正常打印机环境） |

## 4. LibreOffice 从哪来

按以下顺序找 `soffice.exe`：

1. `HTA_SOFFICE` 指定的路径；
2. 仓库自带的 `.tools\libreoffice\program\soffice.exe`；
3. 系统安装路径（`C:\Program Files\LibreOffice\...`）。

都没找到时报「找不到 soffice（要么装 LibreOffice，要么设 HTA_SOFFICE）」这类错误。

## 5. 坑位

- 转换是**一次一个实例**，并发调用会互相抢 profile，串行跑。
- 大文件（几十 MB 的 PPT）会慢；`ms` 字段是实际耗时，可据此设超时。
- 输入被别的进程独占（Excel 正打开且未保存）时可能转出旧内容，先 `save` 再转。