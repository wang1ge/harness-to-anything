# 监听 Excel 启动过程（watch-excel-start）

> 目的：搞清楚「双击 Excel / xlsx 之后，那几十秒到底花在哪」，并能对比
> 「harness 的 PowerShell 里拉起 Excel」和「用户自己双击」两条路径的差别。

脚本：`scripts/watch-excel-start.ps1`（UTF-8 with BOM，PowerShell 5.1）
包装：`scripts/watch-excel-start.cmd`（ASCII-only，避免 cmd 按 GBK 误读中文）

脚本只做观察：唯一的 COM 动作是 `Marshal.GetActiveObject('Excel.Application')`
读一下 ROT 是否已登记，拿到后立刻 `ReleaseComObject`，不碰工作簿内容。

## 怎么跑

**测冷启动，必须先关掉所有 Excel 进程。**

```bat
rem 1) 先启动监听（最多等 60 秒新进程），然后去双击 xlsx
scripts\watch-excel-start.cmd

rem 2) 或者让脚本自己拉起 Excel（测的是「从 PowerShell 打开」这条路径）
scripts\watch-excel-start.cmd -Launch artifacts\demo.xlsx

rem 3) 自检（不碰 Excel）
scripts\watch-excel-start.cmd -SelfTest
```

参数：`-TimeoutSec`（总观察时长，默认 300）、`-WaitSec`（等新进程，默认 60）、
`-PollMs`（100）、`-ModuleMs`（500）、`-SettleSec`（就绪后再观察几秒，默认 8）、
`-OutDir`（默认 `artifacts`）。

退出码：`0` 观察完成、`2` 没等到新 Excel 进程、`1` 自检失败。

## 记录了什么

| 事件 kind | 内容 |
|---|---|
| `process` | pid、父进程名、完整命令行、完整性级别、会话、创建时间 |
| `window` / `window-change` | 每个顶层窗口的首次出现、class、标题、可见性、尺寸 |
| `window-text` | 对对话框/可见窗口递归读子控件文字（最多 4 层） |
| `module` | 每个 DLL 首次装载时间（用来找「空档」） |
| `sample` | 每秒 CPU 累计、工作集、线程数、句柄数、是否 Responding |
| `tcp` | 新出现的 TCP 连接（看是否在等网络） |
| `rot` | Excel 是否已在 ROT 登记（COM 能否附着） |
| `title` | XLMAIN 标题变成「文件名 - Excel」的时刻 |
| `exit` | 进程退出 |

输出：`artifacts/excel-start-<时间戳>.jsonl`（逐事件）+ 同名 `.log`（控制台时间线）。

## 怎么读这份时间线

时间轴以「进程创建时间」为 0 点（`Process.StartTime`，不是脚本发现它的时刻），
所以即使脚本晚 0.3 秒发现进程，时间也是准的。

正常的冷启动大致是：进程出现 → 0.5s 内 XLMAIN 窗口（看不见）→ **模块装载** →
出 splash → 出主界面 → 加载完 UI → ROT 登记 → 标题变成文件名。

判读要点：

- `module` 事件密集说明在真正加载代码；**长时间没有 module、CPU 也不涨**，
  说明在等外部东西（磁盘/杀毒/许可/网络/激活），不是「Excel 很重」。
- `sample.responding=false` 说明主线程卡住（可能是模态对话框）。
- splash 出现的时间点 ≈ 用户感知的「开始有反应」。
- ROT 登记时间点 ≈ COM 可以开始干活的时刻；标题出现 ≈ 真正打开完成。

## 本机已测到的现象（2026-12-08，低完整性 shell）

三次实测（`-Launch artifacts\demo.xlsx`），时间单位秒：

| 阶段 | 第 1 次 | 第 2 次 | 第 3 次 |
|---|---|---|---|
| 进程出现 | 0.2 | 0.1 | 0.1 |
| XLMAIN 窗口（不可见） | 0.6 | 0.6 | 0.6 |
| 模块装载空档开始 | 5.7 | 5.6 | 5.6 |
| 空档结束 / splash 出现 | 61.3 | 60.7 | 61.3 |
| 主窗口可见 | 61.6 | 60.9 | 62.2 |
| ROT 登记 | 83.8 | 未登记 | 未登记 |
| 工作簿标题 | 未出现 | 未出现 | 未出现 |
| 空档长度 | 55.6 | 55.0 | 55.7 |
| 空档期间 CPU 增量 | +1438 ms | +859 ms | +797 ms |

结论：

1. **慢的不是渲染、也不是我们的代码**：5.6s 之后有约 55 秒完全没有模块装载、
   CPU 几乎不动，然后就突然出 splash。这是「在等某个外部条件」的形状。
2. 本机 Excel 版本不一致（`EXCEL.EXE` 16.0.20326.20232 vs
   `XLINTL32.COMMON.DLL` 16.0.20326.20022，见 `docs/env-issues.md`）。
   **但后面的 Medium 对照实验推翻了「版本不一致导致慢启动」的猜测**：
   同一台机器、同一个文件，Medium 下 1.7 秒就出 splash。版本不一致仍然会让
   `mso20win32client.dll` 在跑完后崩，这是另一件事。
3. 第 2、3 次 ROT 始终没登记、工作簿标题始终没出现，说明 Excel 卡在了更后面
   （界面出来了但工作簿没真正打开）；第 1 次 83.8s 才登记。
4. 我们这边的 shell 是 **Low 完整性**（沙箱），Excel 是从这个 shell 拉起的，
   也继承 Low。用户正常双击时 Excel 是 Medium，这条差异本身就可能改变行为
   （某些路径/许可/加载项在低完整性下表现不同）。

## 关键对照：同一命令，Medium 只要 1.7 秒

用户在**自己的普通 PowerShell 窗口**（Medium 完整性）里跑了同一条命令
（`scripts\watch-excel-start.cmd -Launch artifacts\demo.xlsx`，2026-12-08 17:16）：

| 指标 | Low 完整性（受限会话，3 次） | Medium 完整性（用户桌面，1 次） |
|---|---|---|
| 首个可见窗口 / splash | 60.9 / 60.7 / 61.3 s | **1.7 s** |
| XLMAIN 可见 | 61.6 / 60.9 / 62.2 s | 1.7 s |
| 工作簿标题 | 始终未出现 | **3.9 s**（"demo.xlsx - 受保护的视图 - Excel"） |
| ROT 可附着 | 83.8 s / 未登记 / 未登记 | 11.3 s |
| 最长模块空档 | 55.6 / 55.0 / 55.7 s | **2.0 s**（7.8→9.9 s，是 ROT 之前加载项那一段） |
| 模块总数 | 169 / 170 | **284** |

**结论：那 55 秒的死等是「Excel 以 Low 完整性运行」造成的，不是 Excel 版本、
不是磁盘缓存、也不是我们的代码。** 证据：我们三次连续运行缓存早就热了，仍然是
55 秒；用户同一台机器、同一个文件、同一分钟里跑，只要 1.7 秒；而且 Medium 下
Excel 装载了 284 个模块（加载项全都起来了），Low 下只到 169–170 个就停住了。

产品含义：**HTA 必须让被操纵的应用以用户身份（Medium）运行，不能继承 harness
沙箱的低完整性。** 在沙箱里跑 `hta run` 测出来的启动耗时不能代表真实用户体验；
`hta serve` 应当由用户在普通窗口/开机自启里运行，harness 通过管道连它。

## 建议的对比方法

同一台机器、同一个文件，跑两遍，然后对比两份 JSONL：

1. **A（沙箱内）**：`scripts\watch-excel-start.cmd -Launch artifacts\demo.xlsx`
2. **B（用户正常操作）**：先关掉所有 Excel；在一个普通 PowerShell 窗口里跑
   `scripts\watch-excel-start.cmd`；看到「现在去双击」后，用桌面双击 xlsx。

对比 A/B 的 `module` 空档长度、splash 时间、ROT 时间、完整性和父进程。

## 已知限制

- 低完整性 shell 下拿不到 WMI（`Get-CimInstance Win32_Process` 返回空），
  父进程/命令行改走 `NtQueryInformationProcess`（class 0 / 60），已验证可用。
- 对话框文字读不全：`NUIDialog` 的内部控件常常没有 `WM_GETTEXT` 文本，
  只能看到 class 和顶层标题。
- 脚本自身是 PowerShell，启动约 0.1–0.2 秒；以进程创建时间为 0 点已抵消。
- `GetActiveObject` 每 500ms 探一次；Excel 忙时可能短暂阻塞，属于正常现象。
- 本机沙箱内的会话里没有 `explorer.exe`，所以「通过 shell 让 Excel 以 Medium
  启动」这条路在当前会话里走不通，只能由用户在自己的窗口里验证。
- Medium 那次打开了**受保护的视图**（文件没有 MOTW，`Get-Item -Stream *` 只有
  `:$DATA`）。这不是启动慢的原因，但会影响「能不能写」，需要在用户窗口里确认
  该状态下 HTA 的写操作是否仍然成功。