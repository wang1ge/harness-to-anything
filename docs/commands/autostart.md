# `hta autostart` —— 登录自启

```powershell
hta autostart status     # 现在开没开，附一句人话说明
hta autostart on         # 登录后自动起守护进程
hta autostart off        # 关掉
```

## 它到底改了什么

往**当前用户**的 Run 键写一条：

```
HKCU\Software\Microsoft\Windows\CurrentVersion\Run
  HTA Serve = "C:\Users\me\AppData\Local\hta\app\hta.exe" serve --hidden
```

- 只动当前用户，不碰 `HKLM`，不需要管理员；
- 值名固定是 `HTA Serve`，`hta autostart status` 认的就是这一条；
- 写完立刻回读核对，读不回来就报错，不会出现「显示成功、实际没写进去」。

## 为什么不是计划任务

`schtasks /Create /SC ONLOGON` 需要管理员——非提权的普通账户跑出来是「错误: 拒绝访问。」（四种变体：加不加 `/RU`、加不加 `/IT`，全部一样）。Run 键是登录自启的常规做法，普通用户就能写，够用。

## `--hidden` 是什么

`serve --hidden` 起守护进程时把控制台窗口藏起来（`ShowWindow(SW_HIDE)`）。自启场景下不该弹一个黑框；调试时直接跑 `hta serve` 看日志就行。

## 状态与关闭

`hta autostart status` 三种结果：

| 结果 | 意思 |
| --- | --- |
| 未打开：当前用户的 Run 键里没有自启项 | 没开 |
| 已打开：登录后自动运行 "…" serve --hidden | 开着，附完整命令行 |
| 读不到：… | 注册表读失败（权限/被策略锁），附原因 |

`hta autostart off` 删掉这条值；本来就没开也算成功（幂等）。

## 和 `hta uninstall` 的关系

**先 `hta autostart off` 再卸载**。`hta uninstall` 只删本体、安装清单和 PATH 项，不会替你去清 Run 键——留着的话下次登录会去启动一个已经不存在的 exe（Windows 会静默跳过，但注册表里会留一条脏值）。

## 实现位置

- 注册表读写：`src\Hta.Core\Autostart.cs`；
- 命令：`src\Hta.Cli\Program.cs` 的 `CmdAutostart`；
- 隐藏窗口：同文件末尾的 `ConsoleWindow`（`GetConsoleWindow` + `ShowWindow`）。
