# hta — harness-to-anything

[English](README.md) · **简体中文**

**给 Windows 桌面一个 JSON 接口。** `hta` 让 AI harness 通过一小组带类型、带权限门控的 op 来驱动
Excel、Word、PowerPoint、Photoshop、浏览器以及其它 Win32 应用——而不是靠猜像素或啃控件树。

```powershell
hta run task.json --allow-write      # 一次跑完一组 op
hta call excel.write '{"range":"A1:B2","values":[["a",1],["b",2]]}' -w
```

```json
[
  { "op": "excel.open", "args": { "path": "report.xlsx" } },
  { "op": "excel.write", "args": { "range": "D2:D4", "values": [["=SUM(C2:C4)"]] } },
  { "op": "excel.calc", "args": { "range": "D2:D4" } },
  { "op": "excel.save", "args": {} },
  { "op": "excel.export_pdf", "args": { "path": "report.pdf" } }
]
```

## 为什么

电脑操作型 agent（computer-use）的账单主要在「看屏幕」。通过对象模型读一块 Excel 区域只要几百
token；截一张图要几万，而且模型还得算准点哪一格。`hta` 把**决策**留给模型，把**操作**交给确定性的 op：

| | 纯截图 | 裸 UIA | **hta** |
|---|---|---|---|
| 平均每任务 token | 9 301 | 287 | **792** |
| 24 条任务成功率 | 4/6 | 3/4 | **24/24** |

都是实测值，见 [`docs/eval-three-baselines.md`](docs/eval-three-baselines.md)。截图路每任务比 `hta`
贵约 11.7 倍，还有三分之一失败；裸 UIA 便宜，但打不进 Word 的编辑面、也读不到 Edge 的页面。

## 能驱动什么

仓库自带 7 个应用包，共 91 个 op。每个 op 都带 `tier`（read / mutate / destructive）、参数说明、
示例和一句话描述，`hta help` 直接打印。

| 包 | op 数 | 覆盖 |
|---|---|---|
| `excel` | 25 | 打开/读写/排序/去重/格式/条件格式/图表/透视表/筛选/名称/打印/导出 PDF，外加受控的 `com` 出口 |
| `ps` | 18 | 文档、图层、文字、变换、选区、填充、置入、画布、调色、ExtendScript `eval` |
| `browser` | 17 | 走 CDP 驱动 Edge/Chrome：导航、填表、标签页、eval、取文本、截图 |
| `uia` | 13 | 通用 UI Automation 兜底：tree/find/click/type/read/keys/menu/wait/chat/launch |
| `word` | 8 | 打开/写入/替换/查找/读取/保存/导出 PDF |
| `ppt` | 8 | 幻灯片、文字、形状、图片、备注、保存/另存、导出 |
| `clipboard` | 2 | 按序号读写剪贴板文本 |

应用通过一套 wire 协议接入，三种通道：进程内、命名管道（`hta-v1`，连续调用复用已热的 Office 进程）
与 HTTP（`POST /rpc`，给沙箱或远端客户端）。`hta mcp serve` 把同一套能力包成 5 个 MCP 工具。

## 安装

环境：Windows 10/11 x64。Office / Photoshop / Edge / Chrome 只在对应包需要。发布包自带运行时，
不用另装 .NET。

**从 Release 装**（普通用户）：去 Releases 页下载，二选一：

| 文件 | 怎么用 |
| --- | --- |
| `hta-<版本>.msi` | 双击装；进 `%LOCALAPPDATA%\hta\app`，追加用户 PATH、开始菜单与卸载项，不需要管理员 |
| `hta-<版本>-win-x64.zip` | 解压到任意目录直接跑 `hta.exe`，或 `hta.exe install --source .` 让它进 PATH |

两个包都带 CLI 和 `apps\<id>\` 下 7 个应用包。装完**新开一个终端**再验证：

```powershell
hta --version
hta apps          # 7 个包
hta doctor        # Office 版本、LibreOffice、守护进程
```

升级：先卸旧 MSI 再装新 MSI（`msiexec /x` + `msiexec /i`），或把新 zip 解压覆盖旧目录。状态目录
（`%LOCALAPPDATA%\hta\{apps,keys,audit.log,…}`）两种方式都留着；`hta uninstall --purge` 才连状态一起删。
完整步骤、安装位置与排错见 [`docs/install-from-release.md`](docs/install-from-release.md)。

**从源码构建**（想改代码）：

```powershell
git clone <本仓库>
cd hta
.\scripts\bootstrap.ps1          # 把 .NET SDK 10 拉到 .tools\ 再构建
.\scripts\hta.cmd doctor         # 体检
.\scripts\hta.cmd run examples\excel-basic.json --allow-write
```

**自己打发布包**（MSI 或 zip）：

```powershell
python scripts\build-msi.py --source artifacts\dist\hta-win-x64 --out artifacts\dist\hta-0.9.0.msi
```

`scripts\publish.ps1 -SelfContained` 产出的目录就是 zip 和 MSI 的来源；`hta install`、`hta upgrade`、
`hta autostart on` 在 CLI 里做同样的事。

## 文档

| 入口 | 内容 |
|---|---|
| [`docs/dev-setup.md`](docs/dev-setup.md) | 构建、测试、运行、排错 |
| [`docs/commands/`](docs/commands/README.md) | 每个命令、旗标、退出码与环境变量 |
| [`docs/app-packs.md`](docs/app-packs.md) | 包格式、op 元数据、签名与安装 |
| [`docs/adapter-authoring.md`](docs/adapter-authoring.md) | 自己写适配器 |
| [`docs/excel-com.md`](docs/excel-com.md)、[`docs/word-ppt-verify.md`](docs/word-ppt-verify.md)、[`docs/uia-adapter.md`](docs/uia-adapter.md)、[`docs/browser.md`](docs/browser.md) | 各包深挖与 COM/UIA 坑位 |
| [`docs/benchmarks.md`](docs/benchmarks.md) | 138 条端到端基准 + 62 条加宽用例与 token 成本 |
| [`docs/eval-three-baselines.md`](docs/eval-three-baselines.md) | hta vs 裸 UIA vs 截图：成本、成功率、曲线 |
| [`docs/product-design.md`](docs/product-design.md) | 为什么用 op 模型，以及明确不做什么 |

例子在 [`examples/`](examples/README.md)：`excel-basic.json`、`word-basic.json`、`ppt-basic.json`、
`uia-basic.json`，以及 `examples/benchmarks`、`examples/bench-excel`、`examples/bench-wide` 下 200 多条基准任务。

## 安全模型

桌面自动化天然带破坏性，所以默认保守：

- **三档授权**：`read` 直接跑；`mutate` 要 `--allow-write`；`destructive` 要 `--allow-destructive`。
  被拒时会直接说缺哪面旗标，不静默失败。
- **受控出口**：`excel.com` / `ps.eval` 能触达应用能做的一切；它们有档位、按成员名白名单，并拒绝
  `Run` / `ExecuteExcel4Macro` / `Shell` / `SendKeys` / `Quit`。
- **审计 + 急停**：每个 op 都写进 `%HTA_HOME%\audit.jsonl`；`hta panic` 之后所有 op 一律拒绝。
- **按客户端发身份**：`hta client add` 发放受限 token，每个客户端只看得见自己的包、只到自己的档位。
- **路径与能力守卫**：会写文件的 op 有路径守卫；覆盖与「文档有未保存改动」都要显式旗标。
- **可选用户隔离**：op 可以跑在独立本地账户下，不继承你的桌面会话。见 [`docs/user-isolation.md`](docs/user-isolation.md)。

`hta` 不连接任何云服务；模型调用由驱动它的 harness 自己发起。

## 项目状态

`0.9.0` —— Windows-only 预览版，已在日常使用。测试套件 294 项，CI 每次 push 构建并跑全量；op 面
已经可以照着写脚本，但 1.0 之前仍可能有破坏性调整。

已知缺口：不支持 Linux/macOS；浏览器自动化需要带 CDP 的 Edge/Chrome；部分 Photoshop 操作仍要走
`ps.eval`；MCP 服务端只暴露 op，不暴露完整 CLI。

## 参与

欢迎 issue 与 PR，见 [`CONTRIBUTING.md`](CONTRIBUTING.md)。改完跑 `scripts\build.cmd -Test`；发布级改动跑
`scripts\verify-all.ps1`。

## 协议

MIT，见 [`LICENSE`](LICENSE)。
