# 用户隔离（每包一个本地账户）——可选高级模式

> 状态：**安装 + 自检 + 队列工作进程都已实现并实测**（2026-12-10）。
> 定位：默认安装不需要管理员；这个模式是**可选项**，安装时显式加 `--user-isolation`，接受一次 UAC。
>
> **遗留项已关账（2026-12-15）**：曾计划把隔离侧从「每 op 一个进程」改成常驻 worker 以复用应用状态（J 项），**不做**。理由是隔离账户的进程必须在 SYSTEM 守护下创建，而实测这些进程放在 session 0 时连 `winsta0\default` 都进不去（`0xC0000142`，见 [user-isolation-session.md](user-isolation-session.md)），搬进交互会话 1 也救不回；也就是说隔离档里没有可复用的 GUI 会话，常驻 worker 只能复用「无 GUI 的 COM 无头调用」，收益抵不上改造面。隔离档继续按每 op 一进程、无跨 op 状态运行，需要多步状态的场景走默认可视档。

## 1. 为什么需要它

`isolation=process`（每包一个工作进程 + Job Object）解决的是「崩溃不互相拖累、内存/进程数可控」，但它挡不住包读用户的文件、也挡不住包联网。`strict` 只解决了「令牌去特权 + 低完整性」。

要做到文件级隔离，只能让工作进程跑在**另一个本地账户**下，用 NTFS ACL 把两边隔开。问题在于：普通用户令牌**没有能力**给另一个用户创建进程（见 `docs/user-isolation-probe.md` 的实测：`CreateProcessWithLogonW` → `Win32 5`、`CreateProcessAsUser` → `Win32 3`）。

所以架构上必须有一个**以 SYSTEM 身份常驻的守护进程**，由它持有跨用户创建进程的特权：

```
hta（用户 MK，普通权限）
  │  ①  文件队列：C:\ProgramData\hta\queue\<token>.req.json（宿主写）
  ▼
HTAWorker-<app>（计划任务，SYSTEM，开机启动，常驻轮询）
  │  ②  LogonUser(隔离账户) → DuplicateTokenEx → CreateProcessAsUser
  ▼
hta --app-once --request … --reply …（隔离账户 hta_<app>_<hash>）
  │  ③  执行一个 op，把 {ok, data} 写成 <token>.res.json
  ▲
  └── 宿主轮询应答文件（40 ms 间隔）
```

## 2. 已实现（2026-12-10）

| 能力 | 位置 |
| --- | --- |
| 账户记录、账户名派生、提权安装、自检、日志 | `src/Hta.Core/UserIsolation.cs` |
| 队列协议（宿主侧 `IsolatedRunner` + `IsolatedFileAdapter`） | `src/Hta.Core/IsolatedWorker.cs` |
| `hta --provision-user <appId> [--apps <目录>]` | `src/Hta.Cli/Program.cs` |
| `hta --worker-daemon <appId> [--apps <目录>]`（自检后常驻服务队列） | 同上 |
| `hta --app-once --request <req> --reply <res> --apps <目录>` | 同上 |
| `hta pack install <包> --user-isolation` | 装完后用 `runas` 拉起 `--provision-user`，等它跑完再核对记录，再按 `grants.fs` 补目录授权 |
| `isolation: "user"` 清单字段 | `AppManifest.Isolation` → `BuildRegistry` 选 `IsolatedFileAdapter` |

### 安装时发生了什么

1. `New-LocalUser hta_<app>_<hash>`（24 位随机密码，`PasswordNeverExpires`），加入 `Users`；
2. 应用包复制到 `C:\ProgramData\hta\apps` 并对 `Users` 授读执行（隔离账户读不到 `%USERPROFILE%` 下的仓库）；
3. 账户记录写 `C:\ProgramData\hta\users\<app>.json`（明文密码，**只给 SYSTEM 与 Administrators**：`icacls /inheritance:r`）；
4. 证据/队列目录 `C:\ProgramData\hta\evidence`、`queue` 对 `Users` 授写；
5. 注册计划任务 `HTAWorker-<app>`：`/SC ONSTART /RU SYSTEM /RL HIGHEST`，动作为 `hta.exe --worker-daemon <app> --apps C:\ProgramData\hta\apps`；先 `/End` 结束旧实例再 `/Run`；
6. 自检：守护进程登录隔离账户 → `CreateProcessAsUser` 起 `cmd /c whoami /user > evidence\<app>-whoami.txt`；
7. 安装程序轮询到证据**非空**（最多 30 秒），打印 `whoami` 结果；
8. 回到普通权限后，按包的 `grants.fs` 逐目录 `icacls /grant <隔离账户>:(OI)(CI)M`——调用者通常是这些目录的所有者，不需要再次提权；授权成功的路径记进账户记录的 `GrantedFs`，卸载时照它收回。目录还不存在就跳过并提示重跑安装（包第一次运行时可能自己建）。

### 跑一个 op 时发生了什么

1. 宿主 `IsolatedRunner.Run` 写 `queue\<app>-<guid>.req.json`；
2. 守护进程 60 ms 轮询到请求，以隔离账户起 `hta --app-once`；
3. 子进程加载应用包、执行 op，写 `queue\<app>-<guid>.res.json`；
4. 宿主读到应答，删掉请求/应答文件，返回 `data` 或抛 `OpException`。

### 已验证（实测数字）

- 提权安装后账户存在、记录文件 ACL 正确、计划任务已注册、自检 SID 为 `desktop-78k7rlm\hta_clip_a78c`；
- `clipboard.write` + `clipboard.read` 两个 op 经队列执行：**2 op / 452 ms / failed 0**，单 op 约 190–260 ms；
- 隔离账户写剪贴板**不影响**当前用户剪贴板（两边在不同会话，天然隔离）；
- 旧实例占着计划任务时 `/Run` 不会起新实例 → 安装流程已改为先 `/End`。

## 3. 已知限制（诚实版）

1. **每个 op 一个进程**：省事、无状态；代价是一次 op 约 200–260 ms，且**跨 op 的进程内状态不保留**（剪贴板这类「谁写谁持有」的语义会失效：写完进程退出，内容就没了）。
2. **没有交互桌面**：隔离进程在 session 0 启动，`winsta0\default` 会 `0xC0000142`，所以**GUI 应用（Office、UIA 类）在用户隔离模式下不可用**。把进程搬进会话 1 也救不回来——已验证（`docs/user-isolation-session.md`）：`cmd.exe` 这类控制台进程没问题，`notepad.exe`/`charmap.exe` 仍然 `0xC0000142`。目前适合纯文件/CLI 类能力。
3. **密码明文**落在 `ProgramData\hta\users\<app>.json`，靠 ACL 保护（能读它的人本来也能改计划任务）。
4. **文件授权已接**：`pack install --user-isolation` 会按 `grants.fs` 自动 `icacls /grant <隔离账户>:(OI)(CI)M`。但如果目录在安装时还不存在、或清单里没写 `grants.fs`，隔离进程仍然读不到——前者重跑安装，后者在清单里补授权。
5. **卸载**：`hta pack remove <id> --purge-user` 一次清掉任务、目录授权、账户记录、证据与遗留配置目录；也可继续用整机清理脚本（见 §5）。

## 4. 什么时候不该开

- 需要驱动 Office / 任何 GUI 应用：用默认的进程隔离 + strict + 能力/资源授权；
- 需要常驻状态的包（剪贴板、浏览器 CDP 长连接）；
- 只是想防住「包读我的文档」：先看 `grants.fs` 资源级授权能不能满足，它不需要管理员。

## 5. 清理

**只清一个包**（推荐；会先删包目录，再弹一次 UAC 清隔离设施）：

```powershell
.\scripts\hta.cmd pack remove clipboard --yes --purge-user
```

它做的顺序（`UserIsolation.Purge`，可重复跑）：

1. `schtasks /End` + `/Delete /TN HTAWorker-<id>`（不存在就当已清理）；
2. 按账户记录的 `GrantedFs` 逐目录 `icacls /remove:g <隔离账户>`——**先收授权再删账户**，账户没了就凑不齐 SID；
3. 删 `C:\ProgramData\hta\users\<id>.json` 与证据文件（`<id>-whoami.txt`、`<id>-session-probe.txt`）；
4. `Remove-LocalUser hta_<id>_<hash>`（先查在不在，不在也算成功）；
5. 清 `C:\Users\hta_*`：`takeown` + `icacls` 后 `rd /s /q`，删不掉会明说（重启后再跑一次）。

`C:\ProgramData\hta\apps` 是多个包共享的部署副本，purge 不动它。

**整机清理**（所有隔离包、所有 `hta_*` 账户与整个 `C:\ProgramData\hta`）：

```powershell
# 需要管理员（会自己弹 UAC）：删计划任务、删 hta_* 账户、删 C:\ProgramData\hta、删遗留的用户配置目录
powershell -ExecutionPolicy Bypass -File .\scripts\cleanup-user-isolation.ps1
```

手工等价步骤（脚本做的就是这些）：

```powershell
schtasks /End /TN "HTAWorker-clipboard"
schtasks /Delete /TN "HTAWorker-clipboard" /F
icacls "C:\work" /remove:g "hta_clip_a78c"
Remove-LocalUser -Name "hta_clip_a78c"
Remove-Item C:\ProgramData\hta -Recurse -Force
```

注意：`LoadUserProfile` 生成的 `C:\Users\hta_*` 里会挂着一个已加载的注册表配置单元，直接删目录会失败（`NTUSER.DAT` 被占用）。要先 `reg unload HKU\<SID>`、删 `HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\<SID>`，再删目录 —— 脚本里都做了。

## 6. 复现（本机）

```powershell
# 1) 管理员窗口，复制最新构建并把 clipboard 包打成 isolation=user 后安装
.\scripts\provision-user.cmd

# 2) 普通窗口：宿主走队列
.\scripts\hta.cmd run .tools\iso-queue-test.json -w
```

`daemon.log`、`once.log` 在 `C:\ProgramData\hta\evidence\`，安装失败时会自动打印日志尾部。