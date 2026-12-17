# 文档索引

先读哪个，取决于你要做什么。

## 想用起来

| 文档 | 内容 |
| --- | --- |
| [../README.zh-CN.md](../README.zh-CN.md) | 项目是什么、五种集成方式、安装 |
| [install-from-release.md](install-from-release.md) | 直接从 Release 装（MSI / zip）、装到哪、升级与卸载、装不上怎么办 |
| [commands/README.md](commands/README.md) | CLI 全部命令：`run` `call` `serve` `mcp` `install` `doctor` `pack` `upgrade` `autostart` … |
| [../examples/README.md](../examples/README.md) | 现成任务示例，从最简单的 JSON 开始 |
| [app-packs.md](app-packs.md) | 7 个应用包、91 个 op 的完整参考 |
| [adapter-authoring.md](adapter-authoring.md) | 想支持新软件时怎么加（多数情况不用写 C#） |

## 想改代码

| 文档 | 内容 |
| --- | --- |
| [dev-setup.md](dev-setup.md) | 构建、测试、打包、基准、发布 |
| [../CONTRIBUTING.md](../CONTRIBUTING.md) | 贡献流程与代码风格 |
| [../AGENTS.md](../AGENTS.md) | 给 AI 编码助手的仓库约定 |
| [benchmarks.md](benchmarks.md) | 200 条任务基准的清单、口径与历史结果 |
| [env-issues.md](env-issues.md) | Windows/Office/权限坑位手册（跑不通先看这里） |

## 想了解内部设计

| 文档 | 内容 |
| --- | --- |
| [product-design.md](product-design.md) | 产品设计：问题、边界、权限模型、路线 |
| [uia-adapter.md](uia-adapter.md) | UIA 通道：选择器、控件树、快照、坐标 |
| [browser.md](browser.md) | 浏览器通道：CDP、独立 profile、快照与动作 |
| [app-packs.md](app-packs.md) | 包格式、加载、签名与信任 |
| [exec-scripts.md](exec-scripts.md) | `exec.script` 宏 op |
| [idempotency.md](idempotency.md) | 幂等键与重放语义 |
| [http-broker.md](http-broker.md) | HTTP 通道（给不能连命名管道的宿主） |
| [templates.md](templates.md) | 文档模板目录（Word/PPT/Excel） |
| [runner.md](runner.md) | 常驻执行器与完整性跨会话问题 |
| [user-isolation.md](user-isolation.md) | 可选的每包独立账户隔离 |

## 实测与探针记录

这些是一手实验记录，保留原始数字与失败过程，方便判断结论的可信度。

| 文档 | 内容 |
| --- | --- |
| [eval-three-baselines.md](eval-three-baselines.md) | 三基线对比：HTA / 裸 UIA / 纯截图（成本与成功率） |
| [eval-cost-success.svg](eval-cost-success.svg) | 成本-成功率曲线（由 `scripts/eval-report.py` 生成） |
| [excel-com.md](excel-com.md) | Excel COM 的边界条件（在真实文件上踩出来的） |
| [excel-slice.md](excel-slice.md) | Excel 纵向切片：最小闭环与成本 |
| [excel-object-model-probe.md](excel-object-model-probe.md) | Excel 类型库规模与探索策略 |
| [excel-discover.md](excel-discover.md) | `hta discover` 与对象模型目录 |
| [excel-startup-probe.md](excel-startup-probe.md) | Excel 冷启动与完整性对照实验 |
| [word-ppt-verify.md](word-ppt-verify.md) | Word/PowerPoint 通路验证记录 |
| [web-cases.md](web-cases.md) | 真实站点业务链用例 |
| [appcontainer-probe.md](appcontainer-probe.md) | AppContainer 硬隔离可行性 |
| [user-isolation-probe.md](user-isolation-probe.md) | 用户隔离进程内探针 |
| [user-isolation-session.md](user-isolation-session.md) | 跨会话启动应用实验 |

## 约定

- 文档里所有数字（op 数、任务数、测试数）以代码与 `artifacts/` 里的最新产物为准，
  `report/` 不在公开仓库里。
- 中文为主，README 提供英文对照；op 名、参数名、错误码一律用代码里的原文。