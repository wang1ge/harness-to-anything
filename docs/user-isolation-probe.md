# 独立用户隔离可行性探针（2026-12-10）

目标：在投入「每包一个独立本地用户」之前，先回答三个问题：

1. 能不能在这台机器上建隔离账户并让它跑起来？
2. 跨用户启动的子进程能不能正常初始化（尤其是 Excel）？
3. 隔离用户能不能读到 `MK` 的文件？

结论先说：**前两个问题在「普通用户、不弹 UAC」的前提下都是否定的。** 要让「独立用户」真正落地，必须接受一次管理员授权（装服务或建计划任务），这与「下载一个包就能跑」的产品目标冲突，需要产品决策。

## 1. 账户与凭据

- `whoami /groups`：`BUILTIN\Administrators` 是 **Group used for deny only**，当前 shell 是标准用户令牌（UAC 未提升）。
- 用一次管理员授权（`scripts/probe-user-elevated.ps1`）建了 `hta_probe2`：随机 24 位密码、加入 Users、授 `SeBatchLogonRight`、机器级 DPAPI 保存凭据到 `C:\ProgramData\hta-probe\cred.bin`，同时把密码明文写进 `pwd.txt`（**仅探针用**，真实实现应只保留 DPAPI）。
- 凭据可用性：`LogonUserW(hta_probe2, ".", pwd, LOGON32_LOGON_INTERACTIVE)` 返回 **True**（`err=0`，token 非零）⇒ 账户、密码、登录权限都没问题。

## 2. 跨用户启动进程：系统拒绝

在同一个进程里（普通用户令牌、Medium 完整性）实测：

| 调用 | 参数 | 结果 |
| --- | --- | --- |
| `CreateProcessWithLogonW` | `flags=LOGON_WITH_PROFILE`，`cmd /c whoami` | **False，Win32 5（拒绝访问）** |
| `CreateProcessWithLogonW` | `flags=0` | **False，Win32 5** |
| `CreateProcessAsUserW` | 用 `LogonUser` 得到的令牌 | **False，Win32 3（找不到路径）/ 权限不足** |
| `Start-Process -Credential` | — | **Access is denied** |
| `schtasks /Create /RU hta_probe2 /RP … /IT` | — | **ERROR: The system cannot find the file specified**（账户 profile 未就绪） |

同一进程里起自己（`whoami.exe`）正常返回 `desktop-78k7rlm\mk`，说明不是探针程序本身的问题。

原因：从 Vista 起，用非提升的普通用户令牌给**另一个用户**创建进程需要 `SeAssignPrimaryTokenPrivilege` / `SeIncreaseQuotaPrivilege`（`CreateProcessAsUser`），或依赖 `seclogon` 服务代为创建（`CreateProcessWithLogonW`，本机服务 Running 仍返回 5）。当前令牌 `whoami /priv` 只有 `SeChangeNotifyPrivilege`，两者都没有。

## 3. Excel 与低完整性

另一处独立结论（`docs/appcontainer-probe.md`）：Excel 在 Low 完整性下初始化不完成（无工作簿窗口），Low 工作进程里 `excel.open` 120 秒不返回，同一组 op 在 Medium 下 13.8 秒成功。独立用户若以标准用户登录到同一桌面，Excel 理论上可用，但**先要能起进程**——也就是回到第 2 节的门槛。

## 4. 对方案的影响

| 方案 | 是否需要管理员 | 隔离强度 | 备注 |
| --- | --- | --- | --- |
| 进程 + Job + `strict`（已实现） | 否 | 中：去特权、低完整性、崩溃回收 | 不能跨用户、不能限制网络 |
| 独立本地用户（本探针） | **是**，一次 | 高：文件 ACL + 独立 profile + 独立注册表 | 需装服务/计划任务代启动，凭据保管是新风险 |
| AppContainer（`docs/appcontainer-probe.md`） | **是**，一次 | 高 | Office 官方不支持在容器内运行 |

**建议**：把「独立用户」作为**可选高级模式**（安装时显式要求管理员，装一个 SYSTEM 计划任务，平时以该用户跑工作进程），默认仍是现在的「进程隔离 + 能力授权 + `strict`」。不要为了隔离把默认安装变成需要 UAC。

## 5. 复现与清理

- 建账户：以管理员身份运行 `powershell -ExecutionPolicy Bypass -File scripts\probe-user-elevated.ps1`。
- 探针程序：`<repo>\.tools\UserProbe`（`dotnet build -c Release` 后用 `run-probe3.lnk` 在非沙箱进程里跑），结果写 `.tools\UserProbe\diag.txt`。
- 现场残留：账户 `hta_probe1`/`hta_probe2`、`C:\ProgramData\hta-probe\`（含明文 `pwd.txt`）。清理需要管理员：
  `net user hta_probe2 /delete`、`Remove-Item C:\ProgramData\hta-probe -Recurse -Force`。