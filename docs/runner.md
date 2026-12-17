# 常驻执行器 HtaRunnerFx：在低完整性会话里借普通权限干活

## 1. 为什么要有它

如果构建产物带着 **Low 完整性**标签（例如在受限会话里构建），会有这些限制：

- Photoshop / Excel / Word / PowerPoint 的 COM 起不来（`0x80080005 CO_E_SERVER_EXEC_FAILURE`）；
- 浏览器带 `--remote-debugging-port` 也起不来（crashpad/mojo 要 `OpenProcess`）；
- `schtasks`、`explorer.exe` 这类外壳/计划任务也被挡（`0xC0000142`、「系统找不到指定的路径」）。

而用资源管理器或外壳启动 `.ps1` / `.cmd`，每次都会弹「**打开文件 - 安全警告**」，让人点一下才能跑。

**解法**：手动启动一次常驻的 `HtaRunnerFx.exe`（普通用户 Medium 完整性），之后所有需要普通权限的命令都写成队列文件交给它，结果写回文件。这样既不换会话，也不再弹任何窗口。

它不是 `hta` 的一部分，也不联网：只是本机的一个「代为执行」小进程。

## 2. 组成

| 路径 | 作用 |
|---|---|
| `src\Hta.Runner.Fx\Program.cs` | 执行器源码（211 行，C# 5 语法，只用 .NET Framework） |
| `scripts\build-runner.ps1` | 用系统 `csc.exe` 编出 `artifacts\runner\HtaRunnerFx.exe`（不依赖 .NET SDK） |
| `artifacts\runner\HtaRunnerFx.exe` | 产物（被 `.gitignore` 忽略） |
| `scripts\submit-job.ps1` | 提交任务并等结果的客户端（PS 5.1 脚本，带 UTF-8 BOM） |
| `artifacts\queue\` | 运行时队列目录（被 `.gitignore` 忽略） |

## 3. 目录与心跳

```
artifacts\queue\
  in\      <- 提交的任务（<id>.job）；执行器扫到就执行，跑完移到 done\
  out\     <- 结果（<id>.result.json）
  done\    <- 已执行的 job 原文（排查用）
  runner.log          <- 执行器日志（启动、每个任务的起止与耗时）
  runner.heartbeat    <- 每 300 ms 写一次当前时间，用来判断执行器是否活着
  stop.job            <- 出现即退出（内容无所谓）
```

## 4. 任务格式（`in\<id>.job`）

`key=value` 文本，一行一个，`#` 开头是注释。**文件按 UTF-8 写**（`submit-job.ps1` 用 UTF-8 无 BOM），不要用 ASCII 写——中文路径和备注会变成 `?`，执行器读到的就是错的。

| 键 | 必填 | 说明 |
|---|---|---|
| `file` | 是 | 要跑的程序或脚本（绝对路径；含空格时整行会被 `Trim('"')`，建议直接写引号内内容） |
| `kind` | 否 | `exe`（默认）或 `powershell` |
| `args` | 否 | 传给程序的参数；`powershell` 模式下追加在 `-File "<file>"` 之后 |
| `cwd` | 否 | 工作目录，默认仓库根 |
| `timeoutSec` | 否 | 超时秒数，默认 1800；超时用 `taskkill /T /F` 杀整棵进程树，`status` 记 `timeout` |
| `note` | 否 | 备注，原样写进结果，方便事后辨认 |

`kind=powershell` 实际执行的是：

```
powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File "<file>" <args>
```

执行器给子进程注入两个环境变量（省得客户端每次自己设）：

- `HTA_HOME = <仓库>\.tools\hta`
- `HTA_APPS = <仓库>\artifacts\apps`

这也是为什么 Photoshop 等能力包要放在 `artifacts\apps\ps\`：队列里的命令默认只认这份包目录。

## 5. 结果（`out\<id>.result.json`）

```json
{
  "id": "fireball-v18",
  "status": "ok",                 // ok | failed(退出码非 0) | timeout | error(起不来)
  "exitCode": 0,
  "startedAt": "2026-12-13T01:28:07.2656645+08:00",
  "endedAt": "2026-12-13T01:28:52.1+08:00",
  "ms": 44834,
  "stdout": "…（尾部，最多 40 000 字符）",
  "stderr": "",
  "file": "C:\\…\\scripts\\run-ps-case.ps1",
  "kind": "powershell",
  "note": "fireball v18",
  "runnerPid": 12208
}
```

stdout/stderr 只保留**尾部 40 000 字符**；更大的输出请让脚本自己写文件。

## 6. 启动（手动，一次）

```powershell
# 1) 编出 exe（改了 Program.cs 才需要）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\build-runner.ps1

# 2) 在普通（Medium）PowerShell 控制台里给它打标签并启动
icacls "<repo>\artifacts\runner\HtaRunnerFx.exe" /setintegritylevel Medium
Start-Process "<repo>\artifacts\runner\HtaRunnerFx.exe"
```

要点：

- **完整性标签是继承的**：从 Low 会话编译出来的 exe 带 Low 标签，哪怕从 Medium 控制台启动也仍是 Low，`hta` 会报「当前进程是低完整性」。所以必须 `icacls /setintegritylevel Medium`。
- **首次启动**：从资源管理器双击 exe 时可能弹 SmartScreen（「Windows 已保护你的电脑」）→ 点「更多信息 → 仍要运行」一次；从普通 PowerShell 里 `Start-Process` 启动不会弹。**重编 exe 会换哈希**，双击时可能再弹一次，所以不改代码就别重编。
- 验证活着：`artifacts\queue\runner.heartbeat` 的修改时间在 8 秒内。

## 7. 提交任务

```powershell
# 跑一个 exe
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -File "C:\Windows\System32\notepad.exe" -Id note-1 -TimeoutSec 120 -Note "试试执行器"

# 跑一个 ps1（PS 案例就是这条链）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -Kind powershell `
  -File "<repo>\scripts\run-ps-case.ps1" `
  -Args '-Case fireball -KeepOpen' -Id fireball-v18 -TimeoutSec 900
```

退出码：`0` 结果 `status=ok`；`1` 任务失败（结果照常打印）；`3` 等超时还没出结果（结果文件稍后仍会出现）。
不要直接 `& .\scripts\submit-job.ps1`——Low 会话的执行策略会拦它，走上面的 `powershell -File` 形式。

## 7.1 自检（`scripts\runner-selfcheck.ps1`）

`verify-all.ps1` 每次会调它；也可以单独跑：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\runner-selfcheck.ps1
```

它做三件事，退出码：

| 退出码 | 含义 |
|---|---|
| 0 | 执行器活着，且提交一个 `cmd /c echo hta-runner-ok` 任务能拿回 `status: ok` 与回声 |
| 2 | 没有心跳、心跳超 10 秒且找不到 `HtaRunnerFx` 进程——按 §6 把执行器起起来 |
| 3 | 任务提交了但没跑通/输出不对（看打印出来的 `submit-job.ps1` 输出） |

**嵌套运行**：执行器是单线程的，它在跑一个任务时不会更新心跳，也不会接新任务。所以当自检是被执行器派生的任务（例如 `verify-all.ps1` 本身是提交给执行器的）时，它会顺着父进程链找到 `HtaRunnerFx`，只核心跳/进程就跳过整圈往返——否则它会提交一个新任务然后等到超时。在普通 Medium 控制台里跑 `verify-all.ps1` 才会真正做完整自检。

## 7.2 工位预检（`scripts\runner-preflight.ps1`）

自检回答「执行器活着吗」，预检回答「**这台机器现在能不能跑**」：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\runner-preflight.ps1
powershell ... -File scripts\runner-preflight.ps1 -Deep   # 额外真连一次 Word/Excel/PPT COM（慢 3 秒）
```

它逐项打印 `[ok]/[info]/[warn]/[fail]`，退出码 `0` 可跑、`2` 环境不满足（Low 完整性 / 锁屏 / 执行器不在）、`3` 是 `-Deep` 时 COM 探测失败。检查项：

| 项 | 判定 | 为什么 |
|---|---|---|
| 完整性 | `whoami /groups` 里要有 `S-1-16-8192`（Medium）及以上 | Low 下 hta 直接拒跑，剪贴板和前台激活也会被拦 |
| 执行器 | 心跳 ≤10 秒，或心跳停更但 `HtaRunnerFx` 进程在 | 单线程执行器跑任务时不更新心跳 |
| 锁屏 | 前台进程不是 `LockApp`/`LogonUI`/`Winlogon` | 锁屏后默认桌面切到 Winlogon：`OpenClipboard` 一律拒绝、`SetForegroundWindow` 失效——2026-12-13 凌晨 6 条基准就挂在这 |
| Office / PS | 只提示是否在跑 | 冷启动会让基准慢几秒，不影响正确性 |
| 磁盘 | `artifacts` 所在盘 ≥1 GB | 下载/导出产物可能很大 |

`verify-all.ps1` 在基准之前调它；失败会直接把整圈判红，并提示按哪条处理，而不是让 6 条任务各报一个看不懂的错。

## 8. 已知的坑

- **Low 里看不到 Medium 进程**：`Get-Process HtaRunnerFx` 永远是空，别用它判断死活，看心跳。
- **别把执行器当常驻服务**：它没有自己拉起/自启、没有崩溃重启；机器重启或 `stop.job` 之后就没了，得再手动起一次。
- **一个队列只能有一个执行器**：两个同时跑会抢同一个 job（其中一个会因文件已移走而报异常，任务可能被执行两次）。要多并发就开不同的 `--root`。
- **stdout 截断**：见 §5；PS/Office 这类长流程请让脚本把结果写文件，只让 stdout 打印一行摘要。
- **参数里的引号**：`args` 原样拼进命令行，复杂参数（含空格、内嵌引号）自己包好引号。
- **PS 任务一定带 `--keep-open`**：否则 `hta` 收尾会把 Photoshop Quit 掉。

## 9. 安全边界

执行器以**当前用户的普通完整性**执行任意命令：能往 `artifacts\queue\in\` 写文件的人就能提交任务，它不校验来源、不设 token、不做授权分档。

因此：

- 只在本机开发目录里用，不要把仓库（或 `artifacts\queue`）放到共享盘/公网可写的位置；
- 需要真正的隔离与授权，用 `hta` 自己的沙箱/授权体系（`--allow-write`、`pack install --user-isolation`、strict 档），别拿执行器当安全边界；
- 任务文件里不要写密码等敏感信息（它会原样留在 `done\` 和结果里）。

## 10. 相关

- `scripts\submit-job.ps1`、`scripts\build-runner.ps1`（上面已述）
- `docs\commands\README.md` §7：`%HTA_HOME%\bin` 与完整性标签的来历
- `docs\app-packs.md` §4.14：Photoshop 包（目前最依赖执行器的场景）
- `scripts\run-ps-case.ps1`：把 `examples\ps-cases\jsx\<case>.jsx` 渲染成 PSD/PNG 的入口


### 7.2 哪些任务要求"工位是活的"

执行器自己不碰桌面，但被它拉起的任务可能要用**交互桌面**：clipboard.* 要独占剪贴板，uia.keys/uia.type
要先把目标窗口切到前台。**工作站锁屏（前台变成 LockApp）时这两类必失败**：剪贴板 OpenClipboard 返回
Win32 错误 5，UIA 报「目标窗口切不到前台」。这是环境限制，不是适配器坏了——解锁后重跑即可。