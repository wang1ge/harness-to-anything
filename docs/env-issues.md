# Windows 环境坑位手册

这份文档记录开发与实测中遇到的、**不属于 hta 代码本身**的 Windows/Office/权限问题。
遇到「明明代码没问题却跑不通」时先来这里对号入座。

## 1. 安全软件拦截 TLS —— 下载与 COM 预热莫名失败

现象：`curl.exe -sI https://dot.net` 卡住或报 TLS 错误；`dotnet restore`、`hta upgrade` 下载失败，
错误文本常见「基础连接已经关闭」「`SEC_E_NO_CREDENTIALS`」，但 TCP 层是通的。

成因：火绒等安全软件的 HTTPS/加密流量扫描会拦截 schannel 证书链。受限令牌（低完整性、
服务账户）拿不到当前用户的加密密钥，表现更明显。

处理：

1. 临时退出安全软件，重试 `curl.exe -sI https://dot.net`，返回 `200/301` 即恢复。
2. 长期方案是在安全软件里把 `dotnet.exe`、`hta.exe`、`msiexec.exe` 加入白名单，或关闭「加密流量扫描」。

## 2. Office 模块版本不一致 —— Excel 每次跑完就崩

现象：

- Windows 事件日志 `OFFICE_MODULE_VERSION_MISMATCH`，崩溃模块 `mso20win32client.dll`，异常码 `0x1e2e3511`。
- 冷启动 60 秒；`hta run` 结束约 1 秒后 Excel 崩；`Workbooks.Add()` 秒失败 `0x800A03EC`；
  下次请求只能重新冷启动 —— 于是每次 run 都是 70 多秒。

判断：对比 Office 目录里各模块版本，若 `XLINTL32.COMMON.DLL` 与 `EXCEL.EXE`、`mso.dll`、`OART.DLL`
不一致，就是更新下载到一半失败留下的半新半旧模块。

修复（需要管理员）：

```powershell
& "C:\Program Files\Common Files\microsoft shared\ClickToRun\OfficeC2RClient.exe" /update user
```

或 控制面板 → Microsoft Office → 更改 → **联机修复**。

## 3. 进程完整性标签 —— 「Excel 打不开 / 文档写不进去」的头号原因

Windows 会给**镜像文件**打完整性标签，启动进程时用**文件自己的标签**，不是父进程的。
构建产物如果带 `Low` 标签，`hta` 起来的 Excel/Word 也是 Low，写不了自己的临时目录，
于是 60 秒出 splash、弹「内存或磁盘空间不足」、`Workbooks.Add` 报 `0x800A03EC`。

自查：

```powershell
icacls src\Hta.Cli\bin\Debug\net10.0-windows\hta.exe
# 看到 "Mandatory Label\Low Mandatory Level" 就是它
```

```powershell
.\scripts\hta.cmd doctor     # 输出里有 integrity=Low / Medium
```

处理：

```powershell
# 1) 用仓库脚本，它会把产物复制到 %LOCALAPPDATA%\hta\bin 再运行（副本继承当前用户的 Medium）
.\scripts\hta.cmd run examples\excel-basic.json -w

# 2) 或者手动修标签（需要高于目标标签的权限）
icacls .\bin\...\hta.exe /setintegritylevel Medium
```

程序被复制到别处后，`AppContext.BaseDirectory` 不再位于仓库里，靠「从程序目录往上找 `.tools`」
的定位会失效（`hta doctor` 报 `soffice=(没找到)`）。`hta` 会先读 `HTA_REPO`，再读 `HTA_HOME`
反推仓库根，加新逻辑时也走这两个变量，别假设当前目录。

## 4. UIPI —— 低完整性进程驱动不了高完整性应用

现象：用户在桌面正常打开微信/EDA 工具，`hta run` 的 `uia.tree process=Weixin` 却报
「进程没在运行（先把它打开）」。

三个独立原因，要分开查：

1. **进程名不对**：微信 4.x 主进程是 `Weixin.exe`，托盘/多开器还有 `WeChatAppEx.exe`；
   用 `title=*微信*` 或根窗口枚举更稳。
2. **进程枚举被拦**：低完整性进程 `Process.GetProcessesByName` 可能返回空，只能按 `title`/`hwnd` 选。
3. **UIPI**：即使拿到 pid，低完整性进程对更高完整性进程的 `OpenProcess` 与 UIA 调用都会被拒绝。

处理：让 `hta` 的完整性不低于目标应用 —— 用 `hta.cmd`（复制到用户目录）或对 exe 提标签。
hta 自己拉起的应用（Excel、受控浏览器 profile）与 hta 同完整性，不受这条限制。

## 5. UIA 在非交互会话里读不到窗口

`uia` 依赖交互桌面。服务会话（session 0）、计划任务、远程断开后的会话里，`uia.tree` 只会返回
空树（`Get-Process explorer` 也没有、`MainWindowTitle` 全空）。

所以：

- 基准与 UIA 验收要在真实登录的桌面里跑。
- 计划任务自启 `hta serve` 时，若要操作 Office，必须让任务在用户登录会话里运行
  （`schtasks /SC ONLOGON` 即可，不要用「不管用户是否登录都运行」）。

## 6. Photoshop 的模态对话框会卡死 COM

Photoshop 在文档有改动时收到 `Quit` 会弹「要在退出之前存储对 … 的更改吗？」
这个模态框会让**后续所有 COM 调用阻塞到超时**，并且 `GetActiveObject`/`DoJavaScript` 也不返回。

对策（hta 已内置）：

- 退出前先关文档、不保存：`app.documents[i].close(SaveOptions.DONOTSAVECHANGES)`；
- 批跑脚本开工前按进程名清掉残留的 `Photoshop.exe`，不要对卡在对话框上的实例发 COM 请求。

Office 的「文档恢复」对话框同理：它会拦住 Word/Excel 的 COM。基准脚本的 `Reset-OfficeRecovery`
会清恢复目录；手工处理就是关掉对话框。

## 7. 受限环境里的路径与临时目录

- **`%TEMP%` 不可写**：MSBuild 会报 `MSB1025` / `Access to the path ... is denied`。
  `scripts/build.ps1` 会把 `TMP`/`TEMP` 指到 `.tools\tmps`。
- **`%LOCALAPPDATA%` 不可写**：`HTA_HOME` 可以整体挪走（默认 `%LOCALAPPDATA%\hta`），
  例如 `$env:HTA_HOME = "$PWD\.tools\hta"`。安装目录、审计日志、密钥、锁都在它下面。
- **注册表写入被拒**：改 Office 加载项的 `LoadBehavior` 需要用户手动做，hta 不代劳。

## 8. 命名管道与 `--via-pipe`

`hta run --via-pipe` 走 `\\.\pipe\hta-*`。以下情况会连不上：

- 客户端与服务端不在同一会话（session 0 vs 会话 1）；
- 安全软件拦命名管道；
- 服务端以更高权限运行而客户端较低（或反之，取决于安全描述符）。

直连（每次请求新起一个进程）没有这些问题，排查时先用它。

## 9. 屏幕分辨率与 DPI

UIA 坐标是屏幕物理像素，`hta` 会做 Per-Monitor-V2 感知；跨不同 DPI 的多显示器场景下，
`uia.click` 的坐标以目标窗口所在显示器为准。截图类工具（含第三方截图脚本）若没开 DPI 感知，
坐标会偏 25%/50%，先确认截图工具的 DPI 模式。