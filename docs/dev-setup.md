# 构建与测试

Windows 10/11 x64，PowerShell 5.1 或 7 都可以。下面所有命令都在仓库根目录执行。

## 0. 最短路径

```powershell
git clone https://github.com/wang1ge/harness-to-anything.git
cd hta

# 把 .NET 10 SDK 装进 .tools\dotnet（PATH 上已有 10.x 就跳过），然后构建 + 跑全部测试
.\scripts\bootstrap.ps1 -Test

# 跑一个任务
.\scripts\hta.cmd warm                                   # 预热 Excel（第一次冷启动要几十秒）
.\scripts\hta.cmd run examples\excel-basic.json -w        # -w = 允许写文件
```

如果你的窗口不允许跑脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\bootstrap.ps1 -Test
```

> **为什么总是 `hta.cmd` 而不是 `bin\...\hta.exe`**：`hta.cmd` 先把构建产物复制到
> `%LOCALAPPDATA%\hta\bin` 再运行。直接从构建目录运行有时会带着低完整性标签，Excel 会
> 报 `0x800A03EC`、读写文档失败。细节见 [env-issues.md](env-issues.md)。

## 1. 依赖

| 组件 | 何时需要 | 说明 |
| --- | --- | --- |
| .NET 10 SDK | 构建、测试 | `bootstrap.ps1` 会调用 `scripts/install_dotnet.py` 装进 `.tools\dotnet`；也可以自己装到 PATH |
| Microsoft Office（桌面版） | Excel / Word / PowerPoint 包 | COM 自动化，Office 365 或 2019+ 均可 |
| Adobe Photoshop | Photoshop 包 | COM（`Photoshop.Application`） |
| Edge / Chrome | 浏览器包 | 通过 CDP 驱动；不用装 WebDriver |
| Python 3.9–3.12 | 只做 MSI 安装包时需要 | `scripts/build-msi.py` 用标准库 `msilib`，3.13 起移除 |
| LibreOffice | 可选 | Office 不可用时的 PDF 转换降级路径（`scripts/install_libreoffice.py`） |

不需要 Node、不需要浏览器扩展、不需要 WebDriver、不需要管理员权限。

## 2. 构建

```powershell
.\scripts\build.ps1            # Debug 构建
.\scripts\build.ps1 -Test      # 构建 + 跑测试
.\scripts\build.ps1 -Configuration Release
```

脚本替你设好了这些环境变量，手写 `dotnet build` 时也要设：

```powershell
$env:DOTNET_ROOT      = "$PWD\.tools\dotnet"      # 或 PATH 上的 SDK 目录
$env:DOTNET_CLI_HOME  = "$PWD\.tools\dotnet-home"
$env:NUGET_PACKAGES   = "$PWD\.tools\nuget"
$env:TMP = $env:TEMP = "$PWD\.tools\tmps"
```

- `DOTNET_CLI_HOME` 不指到仓库里，`dotnet` 首次运行会写 `%USERPROFILE%\.dotnet\*.toolpath.sentinel`，
  在受限账户下会报 `Access to the path ... is denied`。
- `TMP` 指向不可写的目录时，MSBuild 报 `MSB1025`。
- `dotnet build` 默认起 MSBuild 子节点，某些受限会话里会**没有任何错误文本地失败**；
  `build.ps1` 用 `-m:1 -nodeReuse:false` 单进程构建绕开。

## 3. 测试

```powershell
.\scripts\test.ps1                 # 全部套件
.\scripts\test.ps1 excel           # 只跑一个套件
.\scripts\test.ps1 --list          # 列出套件
```

测试是仓库自带的断言式测试程序（不依赖 xunit 等外部包），覆盖协议、权限、每个适配器的
op 形状、包参数、CLI 行为、基准任务格式等。**改动后必须全绿**，退出码非 0 即失败。

## 4. 应用包

```powershell
.\scripts\pack.ps1
```

构建 7 个应用包，输出：

- `apps\<id>\`：可被 `HTA_APPS` 直接加载的目录形态
- `artifacts\packs\<id>-<version>.htapkg`：可分发的 zip 形态

打包时会自动生成开发签名密钥（`%LOCALAPPDATA%\hta\keys\dev.pk8`）。安装包用
`hta pack install <file> --allow-unsigned`（自签名包）或先 `hta pack trust <pub>`。

## 5. 基准与验收

```powershell
.\scripts\bench.ps1                          # 138 条主基准（约 5 分钟）
.\scripts\bench.ps1 -Only 27,35,39           # 只跑指定编号
.\scripts\bench.ps1 -Dir examples\bench-excel -Out artifacts\bench-excel

.\scripts\verify-all.ps1                     # 完整验收门：构建→测试→打包→自检→环境预检→基准
```

`bench.ps1` 会把逐条结果写到 `artifacts\bench\latest.json`（含每题耗时与 token 估计），
并生成 `summary.md`。基准任务里的 `pre`/`post` 脚本负责准备和清理真实文档、浏览器 profile、
Photoshop 文档。

> 基准会打开真实应用、写真实文件（在 `artifacts\` 下），请在交互桌面上跑，别在无人值守的
> 服务会话里跑——Office / Photoshop 遇到对话框会挂住。

## 6. 评测与报告

```powershell
.\scripts\eval-uia.ps1            # 裸 UIA 基线（控件树驱动）
python .\scripts\eval-report.py   # 汇总三基线，重新生成 docs\eval-cost-success.svg
```

三基线的口径与结果见 [eval-three-baselines.md](eval-three-baselines.md)。

## 7. 打包分发

```powershell
.\scripts\publish.ps1                                # → artifacts\dist\hta-<版本>-win-x64
python .\scripts\build-msi.py --source artifacts\dist\hta-<版本>-win-x64 --out artifacts\dist\hta.msi
```

- `publish.ps1` 产出框架依赖的单目录版本（目标机需装 .NET 10 Desktop Runtime；要自带运行时用
  `-SelfContained`，Release 用的是这个）。它先跑 `pack.ps1 -Release -NoSign` 把 7 个应用包打出来，
  再和 CLI 一起放进 `apps\<id>\`——所以发布目录拷到别的机器上就能直接干活，不用另外下包。
- `build-msi.py` 生成用户级 MSI：CLI 装到 `%LOCALAPPDATA%\hta\app`、7 个包装到 `\apps`、追加用户
  PATH、创建开始菜单项、登记卸载项。需要 Python ≤ 3.12。
- 发布流程由 `.github/workflows/release.yml` 完成：打 `v*` 标签 → 测试 → publish（自包含）→ zip + MSI +
  SHA256SUMS → 用 `msiexec /a` 摊开 MSI 数一遍 7 个包 → 草稿 Release。终端用户的安装说明见
  [install-from-release.md](install-from-release.md)。

## 8. 常见问题

**`hta doctor` 显示 `integrity=Low`，Excel 报 `0x800A03EC` / 文档写不进去**
构建产物带了低完整性标签。用 `scripts\hta.cmd` 运行（它复制到 `%LOCALAPPDATA%\hta\bin`），
或手动复制到用户目录后运行：

```powershell
Copy-Item src\Hta.Cli\bin\Debug\net10.0-windows\* "$env:LOCALAPPDATA\hta\bin" -Recurse -Force
& "$env:LOCALAPPDATA\hta\bin\hta.exe" doctor
```

**UIA 任务返回空树 / 「进程没在运行」**
`uia` 只能看到交互桌面里的窗口。在服务会话（session 0）、非交互会话、或完整性低于目标进程的
进程里，`uia.tree` 会返回空树或 `Access denied`。用普通桌面窗口跑，并确认 `integrity` 不低于目标应用。

**Excel 冷启动 60 秒，之后每次 run 都慢**
先 `hta warm` 或 `hta serve` 常驻一个实例。如果每次 run 完 Excel 立刻崩，检查是否
Office 模块版本不一致（见 [env-issues.md](env-issues.md) 第 2 节），跑一次联机修复。

**Excel/Word 弹出「文档恢复」对话框，任务全挂**
这些模态对话框会让 COM 调用阻塞到超时。基准脚本的 `Reset-OfficeRecovery` 会清掉恢复目录；
手工处理：关掉对话框，或清理 `%APPDATA%\Microsoft\Excel\` 下的恢复文件。

**PowerShell 报「无法加载文件 … 未对文件进行数字签名」**
`Unblock-File .\scripts\*.ps1`，或临时 `Set-ExecutionPolicy -Scope Process Bypass`。

**`.cmd` 脚本报奇怪的命令**
`.cmd` 必须是 CRLF 换行 + 纯 ASCII（cmd.exe 不认 LF，GBK 代码页下中文注释会被当成命令）。

**打包时 `hta pack sign` 失败**
签名需要能写 `%LOCALAPPDATA%\hta\keys`；如果 `HTA_HOME` 指到了别处，确认该目录可写。
