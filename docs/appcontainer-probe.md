# AppContainer 硬隔离可行性探针（2026-12-10，约 30 分钟）

目的：在投入 C 期（AppContainer）之前，先回答两个问题——**能不能建容器**、**Office COM 在容器里能不能用**。

## 结论（先说）

1. **建容器需要管理员**：标准用户调 `CreateAppContainerProfile` 直接 `E_ACCESSDENIED`，所以 AppContainer 方案必须有一次「提升权限」的安装步骤（或常驻服务）来建 profile 并给目录加 ACE。
2. **Office 在更严格的完整性下起不来**：Low 会话里 `EXCEL.EXE` 能创建进程但 12 秒后仍没有窗口标题（初始化不完成）；同一台机器 Medium 会话里 `excel.open(create)` + `info` + `save` 3 op / 13.8 s 正常。AppContainer 比 Low 更严（隔离注册表视图 + 进程外 COM 激活受限），**Excel COM 在 AppContainer 里不可用**。
3. **因此 C 期（AppContainer）对 Office 包不做**：收益为零，成本是「提升安装 + 必然失败」。硬边界如果要做，应该走**独立本地用户账户**（`CreateProcessAsUser` 到另一个账户 + 目录 ACL），而不是 AppContainer。

## 实验记录

### A. 标准用户能否创建 AppContainer profile

```powershell
whoami /groups | findstr Administrators
# BUILTIN\Administrators  S-1-5-32-544  Group used for deny only   → 当前是标准用户

CreateAppContainerProfile("hta-probe-1", ...)
# 返回 hr=0x80070005 (E_ACCESSDENIED)
```

结论：`CreateAppContainerProfile` 需要提升权限；普通用户连 profile 都建不出来。

### B. Excel 在不同完整性下的表现

| 会话 | 动作 | 结果 |
|---|---|---|
| Low（默认 shell，`Mandatory Label\Low`） | `Start-Process EXCEL.EXE` | pid 存活、`Responding=True`，12 s 后 `MainWindowTitle` 仍为空——初始化卡住 |
| Low（经 hta strict 工作进程） | `excel.open(create:true)` + `info` + `save` | >120 s 不返回，窗口标题只有 `Excel`，无工作簿（见 `docs/app-packs.md` §4.10） |
| Medium 完整性（普通桌面窗口） | 同一组 op | 3 op 全 ok / 13.8 s，`saved:true` |

结论：Excel 在 Low 下**起得来但初始化不完**；Medium 正常。这不是授权判断问题，是 Office 与低完整性不兼容。

### C. AppContainer 里跑 COM 的推断（未实测，标注为推断）

- AppContainer 进程访问注册表走隔离视图，HKCR 里 Excel 的 COM 注册在容器内不可见；
- Excel 是 full-trust 的进程外 COM 服务器，AppContainer 客户端默认拿不到它的激活权限（即使给 `ALL APPLICATION PACKAGES` 读目录也没用）；
- Microsoft 不支持在 AppContainer 内运行 Office。

结合 B 的实测（更宽松的 Low 都已经起不来），可以判定这条路对 Office 包**没有验证价值**，不再花时间做容器内实测。

## 对方案的修正

- **Office 包（excel/word/ppt）**：保持 `normal` + `grants.fs` 目录白名单（已实现）。边界是「拒绝误用与手滑」，不是防恶意包——文档里已写明。
- **非 COM 包（clipboard）**：保持 `strict`（Low IL + 去特权 + Job），已实测可用（剪贴板读写不被 UIPI 挡）。
- **uia 包**：不能上 AppContainer（要跨进程访问 Medium 窗口的 UIA，容器内同样受限），继续 `normal` + 能力授权。
- 真硬边界若要做：**独立本地用户账户 + 目录 ACL + 一次性凭据/服务**，估计 2–3 天，且需要管理员配合；在「Office 不可沙箱化」的前提下，收益主要是防包内代码越权读用户文件，优先级低于 M2/M3。