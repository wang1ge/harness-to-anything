# `hta doctor`（2026-12-11）

> 一句话：**一条命令把「为什么跑不起来」摊开**——完整性级别、Office/LibreOffice 版本、已装包、队列、审计，全列出来。

## 1. 用法

```bat
hta doctor [--pretty]
```

无参数。只读体检，不启动 Office、不改任何状态（会顺带看一眼 `serve` 是否在跑）。

## 2. 输出

```json
{
  "ok": false,
  "facts": [
    "integrity=Low（沙箱/受限）",
    "serve=没在跑（现在只能进程内执行）",
    "excel=C:\\Program Files\\Microsoft Office\\Root\\Office16\\EXCEL.EXE",
    "excel.version=16.0.20326.20232",
    "xlintl.version=16.0.20326.20022",
    "excel.processes=0",
    "soffice=…\\.tools\\libreoffice\\program\\soffice.exe",
    "htaHome=…\\.tools\\hta",
    "audit=663 条",
    "packs.dir=…\\.tools\\hta\\apps",
    "packs=5",
    "pack.excel=Excel（L0）isolation=process sandbox=normal 21 op …",
    "queue.pending=0"
  ],
  "problems": [ "…" ]
}
```

| facts 行 | 看什么 |
| --- | --- |
| `integrity=` | `Low（沙箱/受限）` 意味着 Office 无法被正常驱动；`Medium`/`High` 才正常 |
| `serve=` | 守护进程在不在（决定能不能 `--via-pipe`/`--via-http`） |
| `excel=` / `excel.version=` / `xlintl.version=` | 可执行文件与版本；两者版本不一致时 problems 会点出来 |
| `excel.processes=` | 现在残留几个 Excel 进程（有残留常导致「内存或磁盘空间不足」） |
| `soffice=` | LibreOffice 的 `soffice.exe`，`pdf` 与低完整性导出靠它 |
| `htaHome=` / `packs.dir=` / `packs=` | 状态根、包目录、装了几个包 |
| `pack.<id>=…` | 每个包的层级、隔离方式、op 数、能力、授权 |
| `queue.pending=` | 排队中的请求（非 0 说明有任务卡住） |

`problems` 里目前会出现的问题：

- 当前进程是低完整性 → 提示用 `scripts\hta.cmd`（会复制到 `%LOCALAPPDATA%\hta\bin` 再跑，副本是 Medium）；
- Office 模块版本不一致（如 `EXCEL.EXE` 与 `XLINTL32.COMMON.DLL` 差一个小版本）→ 会让 Excel 启动慢到几十秒并每次跑完崩溃；
- 找不到 Excel / 找不到 LibreOffice；
- 队列里有积压。

**有 problems 时返回退出码 2**，`ok:false`；干净时返回 0。

## 3. 典型排查顺序

1. `hta doctor` → 看 `integrity`；是 Low 就改用 `scripts\hta.cmd`（或普通 PowerShell）。
2. `packs=` 与 `pack.excel=…N op` → 对不对得上刚构建的包（装了不等于生效）。
3. `excel.processes=` 非 0 → 先清理残留 `EXCEL.EXE`。
4. `soffice=` 空 → `pdf` 与低完整性下的 `export_pdf` 会失败。
5. `serve=没在跑` → 想用管道/HTTP 就先 `hta serve`。

## 4. 坑位

- 低完整性下 `excel=`/`soffice=` 探测可能拿到空值或受限结果（注册表/进程枚举被拒），这时看 `integrity` 那行就够判断了。
- `audit=N 条` 是文件行数，不是有效记录数（可能有写坏的半行）。
- `doctor` 不会告诉你基准会不会过；那是 `scripts\bench.ps1` 的事。