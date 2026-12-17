# 从 Release 安装 hta

面向「不想从源码构建、只想装上一套能用」的人。整个过程不需要管理员权限，也不需要先装 .NET——
发布包是自带运行时的（`publish.ps1 -SelfContained`）。

## 需要什么

- Windows 10 / 11，x64。
- 想驱动 Office：装好的桌面版 Office（Word/Excel/PowerPoint 要能自己打开）。
- 想驱动浏览器：Edge 或 Chrome；想驱动 Photoshop：装好的 Photoshop。

应用包（7 个）随发布包一起给，不用单独下。只想要其中几个时，也可以事后用
`hta pack remove <id>` 删掉用不上的。

## 两种发布文件

| 文件 | 适合谁 | 怎么用 |
| --- | --- | --- |
| `hta-<版本>.msi` | 普通用户 | 双击装，进开始菜单，写用户 PATH，带卸载项 |
| `hta-<版本>-win-x64.zip` | 免安装 / 公司策略禁止装 MSI | 解压到任意目录，直接跑里面的 `hta.exe` |

两个包内容一样：CLI 的 5 个文件 + `apps\<id>\` 下 7 个应用包。Release 页同时给
`SHA256SUMS.txt`，下载后建议对一次哈希：

```powershell
Get-FileHash .\hta-0.9.0.msi -Algorithm SHA256
```

## 方式一：MSI（推荐）

1. 在 Releases 页下载 `hta-<版本>.msi`。
2. 双击，下一步到底。没签名（0.9.0 预览版），SmartScreen 会拦一次：
   「Windows 已保护你的电脑」→「更多信息」→「仍要运行」。
3. **新开一个终端**再敲命令（PATH 是给新进程的，已开着的终端看不到）。
4. 验证：

   ```powershell
   hta --version
   hta apps          # 应该列出 7 个应用包
   hta doctor        # 体检：Office 版本、LibreOffice、守护进程
   ```

静默安装（脚本/批量部署）：

```powershell
msiexec /i .\hta-0.9.0.msi /qn
```

装到哪：

| 路径 | 内容 |
| --- | --- |
| `%LOCALAPPDATA%\hta\app` | `hta.exe` 与 5 个 CLI 文件（就是 PATH 里那一项） |
| `%LOCALAPPDATA%\hta\apps\<id>` | 7 个应用包：`browser` `clipboard` `excel` `ppt` `ps` `uia` `word` |
| `%LOCALAPPDATA%\hta\install.json` | 安装清单（版本、时间、每个文件的哈希） |
| `%LOCALAPPDATA%\hta\keys` `audit.log` `policy.json` `clients.json` | 状态：信任的签名公钥、审计、策略、调用方身份 |

状态目录可以整体挪走（设 `HTA_HOME`），程序目录固定不跟它走。

卸载：设置 → 应用 → 「HTA」→ 卸载；或者

```powershell
msiexec /x .\hta-0.9.0.msi /qn
```

卸载**只删程序**，`%LOCALAPPDATA%\hta` 下的状态（apps/keys/audit）留着，重装后接着用。
想连状态一起清掉：

```powershell
hta uninstall --purge
```

（这条会先打印将要删的路径，确认后才动手。）

## 方式二：zip（免安装）

```powershell
Expand-Archive .\hta-0.9.0-win-x64.zip -DestinationPath C:\tools\hta
C:\tools\hta\hta.exe --version
```

（zip 的根就是 CLI 那 5 个文件加 `apps\`，解压出来直接跑。）

不想写全路径，就把这个目录加进 PATH，或者让 hta 自己装一份（会复制到 `%LOCALAPPDATA%\hta\app`
并加用户 PATH，和 MSI 装出来的一样）：

```powershell
cd C:\tools\hta
.\hta.exe install --source .          # 不想动 PATH 就加 --no-path
```

`hta install --source .` 会把同目录的 `apps\` 一起装到 `%LOCALAPPDATA%\hta\apps`，
清单 `install.json` 里只记 CLI 那 5 个文件（包按目录管，`hta pack list` 看）。
装完用 `hta install --verify` 核对：退出码 0 = 全部对得上，2 = 有缺失或被改过（会逐条列出来）。

## 升级

**MSI 装的就再走一次 MSI**，但先卸旧的：

```powershell
msiexec /x .\hta-0.8.0.msi /qn
msiexec /i .\hta-0.9.0.msi /qn
```

同一路径、同一套组件，状态目录不受影响。不要两个版本叠装——每个版本是独立的
ProductCode，叠装会在「应用和功能」里留两条，文件也是谁后装谁覆盖。

**zip 装的**解压新版覆盖旧目录即可；想换安装位置就重新 `hta install --source <新目录>`。

`hta upgrade --check --from <发布目录|URL>` 是给「有签名的发布源」准备的（源里要有
`release.json`，生产环境还要 `release.json.sig`）；Releases 页上这两个文件没有签名，
所以从 GitHub Release 直接 `hta upgrade` 会被拒绝——用上面的安装包重装更省事。

## 装完先跑一条任务

```powershell
# 看某类应用有哪些 op、参数、示例
hta apps --ops
hta help excel.write

# 跑一个最小写操作（-w = 允许修改类 op，默认只读；stdin 里给的是 op 数组）
'[{"op":"excel.open","args":{"path":"%USERPROFILE%\\Desktop\\demo.xlsx","create":true}}]' | hta run - -w
```

仓库里的 `examples\` 有 200+ 条现成任务，从 `examples\excel-basic.json` 开始读最省事。
没装 Office 也想先看效果，可以用 `uia` 包驱动记事本：`examples\uia-basic.json`。

## 装不上怎么办

| 现象 | 原因与处理 |
| --- | --- |
| SmartScreen 拦下 MSI | 未签名。更多信息 → 仍要运行；或右键「属性」→ 勾「解除锁定」 |
| `hta` 不是内部或外部命令 | PATH 还没生效：整个退出终端再开（Windows Terminal 新标签页也继承旧环境） |
| `msiexec` 报 1601 / 1603 | Windows Installer 服务被禁或权限不足（公司镜像常见）→ 改用 zip 方式 |
| `hta apps` 只有 `exec`，其它包没了 | 包目录没装上或被杀软清掉：`hta pack list`、`hta doctor`；必要时 `hta pack install <目录>` |
| Office/Excel 打不开或写不进去 | `hta doctor` 先看版本与进程；完整性标签、恢复对话框等见 [env-issues.md](env-issues.md) |
| 浏览器 op 全部失败 | 低完整性进程起不了 Chrome/Edge；在普通桌面（Medium 以上）里跑 |
| 杀软报毒 / 直接隔离 | 未签名 + 直接碰 Office COM，误报常见；加白该目录，或从源码自己构建 |

更多坑位（Office 模块版本不一致、UIPI、非交互会话空树、DPI 坐标）都在
[env-issues.md](env-issues.md)。

## 相关文档

- [`docs/commands/install.md`](commands/install.md) —— `hta install` / `uninstall` 的细节、`HTA_INSTALL_DIR`、清单格式
- [`docs/commands/upgrade.md`](commands/upgrade.md) —— 签名发布源与 `hta upgrade`
- [`docs/app-packs.md`](app-packs.md) —— 7 个包、91 个 op 的参考，以及自己打包装包
- [`docs/dev-setup.md`](dev-setup.md) —— 想从源码构建、跑测试、打自己的发布包
