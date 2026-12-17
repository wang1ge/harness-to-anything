# `hta install` / `hta uninstall` —— 装本体

```powershell
hta install                       # 从发布目录装到 %LOCALAPPDATA%\hta\app，并加进用户 PATH
hta install --source D:\pkg\hta-0.9.0-win-x64 --no-path
hta install --verify              # 核对：缺了哪些、被改过哪些、版本与安装时间
hta uninstall                     # 删本体与 PATH 项，状态（apps/keys/audit…）留着
hta uninstall --purge             # 连状态一起删
```

安装位置固定是 `%LOCALAPPDATA%\hta\app`，**不跟 `HTA_HOME` 走**：状态可以搬，程序本身不该跟着状态目录漂。
`bin\` 是另一回事——那是 `scripts\hta.cmd` 每次从 Debug 构建复制出来的开发副本（为了绕开 Low 完整性标签），两者互不干扰。
例外是 `HTA_INSTALL_DIR`——便携安装或测试时整体挪走（PATH 那一步仍然写"你给的目录"）。

## 先有发布目录

```powershell
.\scripts\publish.ps1                  # 框架依赖：目标机要有 .NET 10 Desktop Runtime
.\scripts\publish.ps1 -SelfContained   # 自带运行时：会去 NuGet 拿 runtime pack（离线会失败）
```

产物是 `artifacts\dist\hta-<版本>-win-x64\`（版本取 `src\Hta.Cli\Hta.Cli.csproj` 的 `<Version>`）。
里面是 CLI 的 5 个文件加 `apps\<id>\` 下 7 个应用包（`publish.ps1` 会先跑 `pack.ps1 -Release -NoSign`
把包打出来；包不签名，随 CLI 一起分发）。
它是个目录、不是安装包：拷到别的机器上，在那边跑一次 `hta install --source <那个目录>` 就行。

## 装了什么

清单 `%LOCALAPPDATA%\hta\install.json`：

```json
{
  "Schema": 1,
  "Version": "0.9.0",
  "InstalledAt": "2026-12-14T12:54:44.9512049+08:00",
  "Source": "C:\\...\\artifacts\\dist\\hta-0.9.0-win-x64",
  "BinDir": "C:\\Users\\me\\AppData\\Local\\hta\\bin",
  "Files": [ { "Path": "hta.dll", "Size": 12345, "Sha256": "…" } ]
}
```

重装/升级时**同大小同哈希的文件跳过**（`未变 N`），只写变了的——少写字节，也少踩"exe 正被占用"。
有文件复制不进去时整条命令失败并点名是哪几个，提示先关掉在跑的 `hta` / Office 窗口。

## 应用包也跟着装

CLI 只占 `app\` 这 5 个文件；应用包是另一摊：发布目录里的 `apps\<id>\`（每个目录带一份 `hta.app.json`）
会被整体复制到**状态目录**下的 `apps\`（默认 `%LOCALAPPDATA%\hta\apps`，`HTA_APPS` 可改）：

```
%LOCALAPPDATA%\hta\
  app\                      ← CLI（hta.exe 等 5 个）
  apps\excel\word\ppt\uia\clipboard\browser\ps\
  install.json              ← 只记 app\ 下那些文件
```

- 源里有、目标里没有的包 → 装上；源里没有、目标里有的旧包 → **删掉**（发布目录就是"这一版该有的样子"）。
- 包不进 `install.json`：它们按目录管，看当前装了哪些用 `hta pack list`，单个装卸用 `hta pack install/remove`。
- 应用包损坏或被换过不会被 `install --verify` 查出来——`--verify` 只核 CLI；要核包就 `hta pack remove <id>`
  再重装一次。

## PATH

默认把 `%LOCALAPPDATA%\hta\app` 追加到**用户** PATH（不动系统 PATH，不需要管理员）；已经在里面就不重复加。
`--no-path` 跳过。
写完后会广播一次 `WM_SETTINGCHANGE`，让 Explorer / 开始菜单新拉起的程序拿到新环境。

**已经开着的终端看不到**——包括 Windows Terminal 里"新开一个标签页"（标签页继承终端主进程启动时的环境）。
要整个退出终端再开；不想重开就在当前窗口临时补一下：

```powershell
$env:Path = [Environment]::GetEnvironmentVariable('Path','User') + ';' + [Environment]::GetEnvironmentVariable('Path','Machine')
```

`hta uninstall` 会把它删掉；`hta install --verify` 会告诉你现在在不在 PATH 里。

## 升级与回滚

- 升级 = 拿新版本再跑一次 `hta install --source <新目录>`；旧文件被覆盖，清单换成新的。
- 回滚 = 用旧发布目录再 `install` 一次。
- `hta install --verify` 退出码 0 = 全部对得上，2 = 有缺失或被改过（逐条列出来）。

## 卸载

不带 `--purge`：删 `app\` 与 `install.json`，**状态留着**（`apps\`、`keys\`、`token`、`audit.log`、`policy.json`、`clients.json`）。
带 `--purge`：连 `%LOCALAPPDATA%\hta` 整个删掉。命令会先把要删的范围打印出来——这些删了 `hta` 就得重新配。

## MSI 安装包（另一种装法）

不想先解压再敲命令的话，可以打一个 MSI 出来，双击就装：

```powershell
python scripts\build-msi.py --source artifacts\dist\hta-0.9.0-win-x64 --out artifacts\dist\hta-0.9.0.msi
msiexec /i artifacts\dist\hta-0.9.0.msi /qn     # 静默装；不加 /qn 就是向导
msiexec /x artifacts\dist\hta-0.9.0.msi /qn     # 卸载
```

它做五件事：把 CLI 铺到**同一个** `%LOCALAPPDATA%\hta\app`（和 `hta install` 完全一致）、把发布目录里的
7 个应用包铺到 `%LOCALAPPDATA%\hta\apps\<id>\`、把 app 目录追加进当前用户 PATH、在开始菜单建「HTA」快捷方式、
写「应用和功能」里的卸载项。

两点要说清：

- **用户级安装**：不弹 UAC、不需要管理员。想装到 `Program Files` 走机器级（`ALLUSERS=1`）在非提权下是 MSI 1603，本包不做。
- **管理员账户下卸载项会落在 `HKLM\…\Uninstall`**：这是 `ALLUSERS=2 + MSIINSTALLPERUSER=1` 在"能提权的账户"上的默认判定，文件仍在当前用户目录，单机单用户无影响。

PATH 的写法有个坑：Environment 表 `Attributes=1` 配上字面值**是覆盖**，不是追加；要追加必须写成 `[~];[AppDir]`（`[~]` 由 MSI 展开成原值）。这个包已经这么写了，卸载后原 PATH 精确还原。

版本升级不走 MSI 覆盖安装，走 `hta upgrade`（见 [`upgrade.md`](upgrade.md)）。

## 这套东西不是什么

- **不是防篡改**：清单和程序都在同一用户下，能改。它回答的是"现在磁盘上这套还是当初装的那套吗"，不是"有没有人恶意改过"。

## 实现位置

- 清单与复制逻辑：`src\Hta.Core\Distribution.cs`（`InstallManifest` / `Distribution`）；
- 命令：`src\Hta.Cli\Program.cs` 的 `CmdInstall` / `CmdUninstall`；
- 发布脚本：`scripts\publish.ps1`；
- 用例：`tests\Hta.Tests\Program.cs`「安装清单：往返、篡改与缺失都能查出来，PATH 增删不重复」。
