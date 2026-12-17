# Word / PowerPoint 通路实测（2026-12-09）

在 Medium（普通会话）下用仓库自带示例跑通，产物在 `artifacts/`。

## Word（`examples/word-basic.json`，8 op）

| 步骤 | 结果 |
|---|---|
| `word.open` create+overwrite | 新建 `artifacts/word-demo.docx`（recreated） |
| `word.write` | 写入 40 字 |
| `word.read` | 读回 41 字（含段尾 `\r`） |
| `word.find` 草案 | `found:true` |
| `word.replace` 草案→定稿（all） | `replaced:true` |
| `word.read` | 已变「定稿」 |
| `word.export` PDF | 27979 字节，`file_exists` 通过 |
| `word.save` | `saved:true` |

整批 6.5 s、8 op、failed 0、estTokens 446。python-docx 复核：含「定稿」、不含「草案」。

## PowerPoint（`examples/ppt-basic.json`，9 op）

| 步骤 | 结果 |
|---|---|
| `ppt.open` create+overwrite | 新建 `artifacts/ppt-demo.pptx` |
| `ppt.info` / `ppt.add_slide` ×2 / `ppt.read` | 3 页（默认页 + 2 页） |
| `ppt.fill` slide2 placeholder2 | 正文替换成功 |
| `ppt.export` `out=artifacts/ppt-demo.pdf` | 83441 字节，`file_exists` 通过 |
| `ppt.save` | 保存成功 |

整批 4.3 s、9 op、failed 0、estTokens 648。python-pptx 复核：3 页，标题/正文文本正确。

## 结论

Word / PPT 两条 L0 通路与 Excel 同构：`open → 写入/格式 → 读回 → 导出 → save`，
都能在一条 `hta run` 里完成，且 `expect.file_exists` 对 PDF 生效。

## 微信 UIA 探针（未完成）

`D:\Weixin\Weixin.exe` 已安装且当前未运行。计划：启动 → 等登录窗 → `hta uia tree` 读树。
**启动微信的提权请求被用户拒绝**，因此探针未执行；需要用户明确同意后再做（会弹出微信登录窗口）。
## 2026-12-14：PowerPoint 的文稿归属（与 Word / Excel 对齐）

PPT 以前没有「这份文稿是谁开的」这个概念——`ppt.open` 附着或打开文稿后一直留着，
守护进程里一个请求结束后也不会关，桌面会攒窗口。现在和 `WordAdapter._docOurs`、
`ExcelAdapter._openedBooks` 同构：

| 情况 | `opened` | 请求结束 |
|---|---|---|
| 用户先开着 PowerPoint，我们附着到他/她的文稿 | `attached` | **不关**（`_presOurs = _created` 为假） |
| 用户在运行的实例里，我们 `Open` 自己的文件 | `open` / `recreated` | 关掉这份文稿（`_presOurs = true`），实例留着复用 |
| 我们拉起 PowerPoint 再打开文件 | `open` | 同上；`--keep-open` 时留着 |
| 我们 `create` 新建 | `recreated` | 同上 |

实现：`PptAdapter._presOurs` + `EndOfRun(bool keepOpen)`（守护进程里适配器常驻，
`DisposeAsync` 只在进程退出时跑，所以收尾必须挂 `EndOfRun`）；关之前先
`Com.Set(_pres, "Saved", true)` 并把 `DisplayAlerts` 压到 1，否则 PowerPoint 会弹
「是否保存对此文件所做的更改?」把请求卡死（Word 踩过同样的坑）。

实测（Medium，`artifacts\tmp\pptprobe\probe5.ps1`）：

- 用户双击打开 `Documents\hta-ppt-user.pptx` → `ppt.open` 同路径两次都 `attached`，文稿一直在；
- 我们自己打开 `Documents\hta-ppt-ours.pptx` + `add_slide` → 两次都是 `opened:"open"`（说明上一次收尾真的关了），
  中间产物不落盘；
- `--keep-open` 打开 `keep.pptx` 后再开 → `attached`，说明实例与文稿都留着。

已知限制：如果用户那份文件被 PowerPoint 用**受保护的视图**打开（窗口标题带「受保护的视图」），
它的 `Presentations.Count` 是 0，此时 `ppt.open` 会报 `COM 调用失败 (0x80004005)：PowerPoint could not open the file.`
——这是 PowerPoint 自己锁住了文件，点「启用编辑」后再跑即可；`hta ppt.open` 直接打开文件不走受保护视图。

## 2026-12-14：`ppt.save` 的 `path` 一直是摆设（已修）

`src\Hta.Ppt\pack.json` 从第一版就写着 `save` 有 `"path": "另存路径；缺省保存原文件"`、`"paths": ["path"]`，
但 `PptAdapter.Save()` 从 `6ac9e6c` 起就没接收过 `args`，分派处是 `"save" => Save()`：**传了 `path` 也静默存回原文件**
（返回 `{"saved":true}` 让人以为成功）。基准 60/71/96 三条（另存副本 / 另存+导出 / 先存再另存）因此一直是红的，
12-13 那两轮 137/137 是旧产物残留，不是真过。

修法与 Word 对齐（`WordAdapter.Save(Args args)` 的写法）：

- 分派改成 `"save" => Save(args)`；
- 有 `path` 时 `Path.GetFullPath` →（目录不在就建）→ `Call(pres, "SaveAs", 2, full, 24)`，
  返回 `{pres, path=full, saved:true}`、diff「另存为 X」；
- 没有 `path` 才 `Call(pres, "Save", 0)`。

两个坑：

1. **第二参必须是 24（`ppSaveAsOpenXMLPresentation`）**。先写成 32，PowerPoint 把它当 `ppSaveAsPDF`，
   存出一个内容其实是 PDF、名字叫 `xxx.pptx` 的文件（实际落地成 `xxx.pptx.pdf`），`file_exists` 依然不过。
   `export` 那段里的 32 是对的——那里要的就是 PDF。
2. **`SaveAs` 会改变当前绑定的文件**：之后 `ppt.info` 的 `path` 指向副本（task 96 的验收就是这条）。
   想「留一份副本、继续编辑原件」要用 `SaveCopyAs`，当前语义不提供。

实测（Medium，`artifacts\tmp\ppt-probe.json`）：`open create` → `add_slide` → `save{path:...\ppt-probe-copy.pptx}`
→ 副本 33 722 字节落地、`info.path` 换成副本；基准 `bench.ps1 -Only 60,71,96` **3/3 PASS**。
单测在「附着到用户实例时，只关本次打开的工作簿/文档」里加了四条源码断言（分派传 args、`Save(Args)`、24 而不是 32、diff 写新文件名）。
