# 会话探针：把隔离账户的进程放进交互会话（结论：GUI 仍不可用）

> 状态：**已做完，结论为否定**（2026-12-10）。
> 目的：回答「用户隔离能不能驱动 Office」。答案：**不能**——控制台进程可以，GUI 进程在 `0xC0000142` 上死掉。

## 1. 为什么要做这一步

`docs/user-isolation.md` §3 记了一条限制：「隔离进程在 session 0 启动，`winsta0\default` 会 `0xC0000142`，所以 GUI 不可用」。但这条限制的原因可能是**位置**（session 0 没有交互桌面），而不是**账户**。如果只是位置问题，把隔离进程塞进用户的交互会话（session 1）就能救回来，Office 也就能隔离了。

于是做了这个探针：SYSTEM 守护进程（session 0）→ 复制自己的令牌改成 session 1 → SYSTEM 助手 → 在 session 1 里给隔离账户补窗口站/桌面 DACL → 以隔离账户起目标程序。

## 2. 链路与实测结果

| 环节 | 做法 | 结果 |
| --- | --- | --- |
| 进会话 | `DuplicateTokenEx(自身)` + `SetTokenInformation(TokenSessionId=1)` + `CreateProcessAsUser(lpDesktop="winsta0\\default")` | 成功，助手 `pid` 在 session 1 |
| 补权限 | 用会话 1 的 `OpenWindowStationW("winsta0")` / `OpenDesktopW("Default")` → `GetSecurityInfo` + `SetEntriesInAcl` + `SetSecurityInfo`（`SE_WINDOW_OBJECT = 7`） | `窗口站 已授权；桌面 已授权` |
| 令牌 | `LogonUserW(隔离账户, LOGON32_LOGON_INTERACTIVE)` | 成功（不用密码进交互会话做不到，`CreateProcessWithLogonW` 在普通权限下 `Win32 5`，见 `user-isolation-probe.md`） |
| 用户配置 | `LoadUserProfileW(PI_NOUI)` | `用户配置=已加载（hta_clip_a78c）`，`C:\Users\hta_clip_a78c` 随之生成 |
| 控制台程序 | `cmd.exe /c <批处理>`（批处理里 `whoami /user` + 写文件） | **成功**：证据文件写出 `whoami` 与 `ok` |
| GUI 程序 | `notepad.exe`、`charmap.exe` | **失败**：`exit=0xC0000142`（STATUS_DLL_INIT_FAILED），2.5 秒内退出，可见窗口 0 |
| GUI 换个父进程 | `cmd /c start "" charmap.exe`（让 cmd 当父进程） | 同样失败，进程起来就没了 |
| 去掉 `CREATE_NO_WINDOW` | 只保留 `CREATE_UNICODE_ENVIRONMENT` | 仍然 `0xC0000142`（排除了这个标志） |

`0xC0000142` 不是「启动失败」而是「进程起来了，DLL 初始化阶段（user32/win32k 连接）失败」，所以进程能拿到 PID，随后立刻退出，也不会产生 WER 事件（Application 日志里没有任何 Error）。

## 3. 结论

1. **令牌、会话、桌面 DACL 三件事都对了**：同样的通道下 `cmd.exe` 能跑、能写文件，说明 `CreateProcessAsUser` + session 1 + `winsta0\default` 这套本身是通的。
2. **GUI 进程还需要更多东西**：最可能的解释是隔离账户缺少「交互登录会话」为它准备的会话级对象（典型嫌疑是 `\Sessions\1\BaseNamedObjects` 这类按登录 SID 授权的对象）——进程能创建，user32 初始化时连不上就 `0xC0000142`。这一点没有继续验证（要上内核对象/`NtOpenDirectoryObject` 级别的探针，性价比低）。
3. 真正能给出 GUI 桌面的办法是给隔离账户一个**真的交互登录会话**：RDP loopback 登录（本机连本机开新会话，带自己的 `winlogon` 和桌面）。代价：要开远程桌面、占用一个会话、剪贴板/UIA 全部跨会话（现有 `clipboard`、`uia` 包直接失效）、Office 首次运行要过登录向导。**不建议做**。
4. 所以「用户隔离」的适用面维持原判：**文件/CLI 类能力**（`fs`、`net`、命令行工具），**不覆盖 Office**。要挡 Office 包读用户文件，继续用资源级授权 `grants.fs`（不需要管理员）。

## 4. 代码与复现

探针代码留在仓库里（默认构建不启用，只有 `--session-probe` / `--grant-and-launch` 两个隐藏命令会走）：

- `src/Hta.Core/SessionProbe.cs`：`LaunchInSession`（SYSTEM 侧）、`GrantAndLaunch`（会话内助手侧）、`GrantStationAndDesktop`、`LogonToken`、`CreateAsToken`、`WindowTitles`；
- `src/Hta.Core/IsolatedWorker.cs`：`IsolatedRunner.ProbeSession`；
- `src/Hta.Cli/Program.cs`：`--session-probe` / `--grant-and-launch`。

```powershell
# 管理员窗口部署一次（复制构建、重建任务）
.\scripts\provision-user.cmd

# 在普通桌面窗口里跑（队列目录需要写权限）
.\scripts\hta.cmd --session-probe clipboard --exe "C:\Windows\System32\notepad.exe"
.\scripts\hta.cmd --session-probe clipboard --exe "C:\Windows\System32\cmd.exe" --args "/c C:\ProgramData\hta\evidence\gui.cmd"
```

## 5. 踩过的坑（省下下一次的时间）

| 现象 | 原因 | 修法 |
| --- | --- | --- |
| 读窗口站 DACL `Win32 87` | `GetSecurityInfo` 的对象类型传了 0 | `SE_WINDOW_OBJECT = 7` |
| `设置隔离用户令牌会话失败：Win32 0` | 助手本来就在会话 1，还去 `SetTokenInformation` | 先 `ProcessIdToSessionId` 比对，不同才改 |
| `创建进程失败：Win32 2` | `CreateProcessAsUser` 不查 PATH | 先 `ResolveExe` 补全路径 |
| `创建进程失败：Win32 1314` | 普通管理员令牌**不持有** `SeAssignPrimaryTokenPrivilege`（只有 SYSTEM 类账户有），不是「没启用」 | 必须由 SYSTEM 拉起，`AdjustTokenPrivileges` 帮不上 |
| `exit=-1` 看不出所以然 | `Process.GetProcessById(...).ExitCode` 对已退出/跨会话进程拿不到 | 留着 `CreateProcessAsUser` 返回的 `hProcess`，`WaitForSingleObject` + `GetExitCodeProcess` |
| `MSB3021/MSB3027` 文件被占用 | 旧 `hta.exe` 还挂着，跨完整性看不到 | 先 `Rename-Item` 再 build，残留 `.locked` 无害 |
| `dotnet build` 报「生成失败，0 个错误」 | 沙箱里 MSBuild 子节点通信失败 | 加 `-m:1 -nodeReuse:false` |