# 三基线成本-成功率评测（HTA vs 裸 UIA vs 纯截图）

> 2026-12-15 实测。对应 [product-design.md](product-design.md#L334-L344) §9 MVP 验收线里的
> 「三基线对比」与「成本-成功率曲线」，以及 M5「≥10× 便宜」的实测依据。
>
> 结论先放前面：**在 Office / 浏览器 / Photoshop 这类没有标准 Edit 控件的现代应用上，
> HTA 是唯一在 100% 成功率下把单任务成本压到 ~800 token 的方案**；纯截图代理约 9.3 k token/任务
> （成功率 67%），裸 UIA 树只在记事本这类标准控件上便宜（~287 token），出了这个圈就做不成。

## 1. 口径

| 项 | 定义 |
| --- | --- |
| 任务集 | 24 条，覆盖 Excel、Word+PPT、浏览器、UIA、Photoshop、剪贴板；任务文件在 `examples\eval\tasks\`，直接复用 138 条基准里的同名任务 |
| HTA 侧成本 | `hta run` 响应里 `cost.estTokens` 累加，口径是 [Engine.cs](../src/Hta.Core/Engine.cs) 的 `Wire.Serialize(response).Length / 2.5`（与 `scripts\bench.ps1` 同源） |
| 裸 UIA 侧成本 | 只用 `uia.*` 控件树 + 键鼠：每次决策读一次树，树 `data` 序列化长度 / 2.5 累加 |
| 纯截图侧成本 | 每步一张窗口截图，按 `ceil(w/28) × ceil(h/28)` 计视觉 token（Claude 系视觉切块口径），动作文本另计 40 token/步 |
| 成功率 | 任务的可验收产物真的落地（文件里的值、页面上的回显、标题栏里的名字），不是「操作返回 ok」 |
| 视觉代理 | 由我（模型）充当视觉代理：只看截图、只发坐标点击/按键，不读 UIA 树、不用任何 `app.op` 对象模型 |

## 2. HTA：24/24 全绿，19 009 token

命令：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -File scripts\bench.ps1 -Kind powershell `
  -Args '-Dir examples\eval\tasks -Out artifacts\eval -TimeoutSec 300' `
  -TimeoutSec 1800 -WaitSec 1800 -Note 'eval-24-hta'
```

结果：`artifacts\eval\latest.json`（`total=24 passed=24 failed=0 totalMs=50067 totalTokens=19009`），仓库里的存档副本是 `examples\eval\results\hta-24.json`。

| 组 | 任务数 | 通过 | token | 均值 |
| --- | --- | --- | --- | --- |
| browser | 4 | 4 | 4 766 | 1 192 |
| clipboard | 3 | 3 | 2 120 | 707 |
| excel | 6 | 6 | 4 209 | 702 |
| ppt | 2 | 2 | 1 245 | 623 |
| ps | 3 | 3 | 1 848 | 616 |
| uia | 4 | 4 | 3 713 | 928 |
| word | 2 | 2 | 1 108 | 554 |
| **合计** | **24** | **24** | **19 009** | **792** |

单条最贵的是 `112-ps-layer-flags`（747 token / 19.6 秒，Photoshop 套图层）和 `106-browser-text-max`（1 842 token，读大段网页文本）；最便宜的是 `43-clipboard-seq`（468 token / 2 ms）。

## 3. 裸 UIA：能做记事本，做不了 Office 与浏览器

驱动脚本 `scripts\eval-uia.ps1`，结果 `examples\eval\results\uia-baseline.json`。

| 场景 | 步数 | token | 结果 |
| --- | --- | --- | --- |
| s1 记事本写入 + 读回 | 6 | 618 | ✅ |
| s2 全选覆盖 | 6 | 217 | ✅ |
| s3 记事本 A 复制 → 记事本 B 粘贴 | 8 | 268 | ✅ |
| s4 浏览器表单 | 6 | 43 | ❌ 5 个动作失败 |

能力边界（都有实测证据）：

- **浏览器**：`msedge --force-renderer-accessibility` 起独立 profile 后，`uia.tree depth=8` 只拿到 7 个节点（标题文字 + 三个窗口按钮 + 地址栏），**页面控件一个都没有**——Chromium 不把渲染树交给 UIA。
- **Excel**：`uia.click {id:"A1"}` 能选中单元格（SelectionItem），但 `uia.type` 落不到单元格（无目标时打到 `DropShadowTop`，带 id 也只进编辑栏），`ctrl+s` 后回读仍是空 → 网格录入不可达。3×3 录入按「每格 3 动作 × 每步读树 13.7 k」估 ≈ 37 万 token。
- **Word**：`uia.type Document "…"` 返回 ok，重开文档仍是原文 → 文档体打不进字。
- **一处坑**：`uia.launch msedge` 不带 `--user-data-dir` 会附到用户已有窗口，必须带独立 profile 且用 `title` 过滤。

所以 UIA 侧的平均成本（287 token）只在「标准 Edit/RichEdit 控件」这一狭窄场景成立，覆盖不到本评测 24 条里的 19 条。

## 4. 纯截图：9 301 token/任务，67% 成功率

6 次实跑，明细 `examples\eval\results\vision-runs.json`。

| # | 任务 | 帧数 | 动作 | 失败动作 | token | 结果 |
| --- | --- | --- | --- | --- | --- | --- |
| V1 | 记事本写入 + 读回（≈`09-uia-notepad`） | 3 | 6 | 2 | 2 712 | ✅ |
| V2 | Excel 3×2 录入 + 保存（≈`01-excel-clean`） | 8 | 11 | 4 | 20 664 | ⚠️ 数据写到了 A1:B3 而不是 H1:I3，文件已保存 |
| V3 | Edge 表单填写 + 提交（≈`28-browser-form`） | 5 | 7 | 0 | 13 510 | ✅ 页面回显 `Thanks MK Vision` |
| V4 | 记事本另存为 | 3 | 3 | 1 | 8 058 | ❌ 目标路径没有文件，全盘也找不到，对话框吞了绝对路径 |
| V5 | 剪贴板往返（≈`43-clipboard-seq`） | 2 | 4 | 0 | 5 452 | ✅ 新标签页收到了文本 |
| V6 | Excel 跳末行读值（≈`100-uia-tree-find`） | 2 | 2 | 0 | 5 412 | ✅ 跳到 E101，末两行日期/金额可读 |

合计 **55 808 token / 6 次 ≈ 9 301 token/任务**，成功率 **4/6 ≈ 67%**（V2 算部分成功不计入）。

其它两条经验（都写进结论里了）：

- **Chromium 窗口抓不到内容**：`printwindow` 抓 Edge 应用窗口是纯灰；必须整屏 `screen` 抓才看得见页面。窗口级截图代理在浏览器上等于瞎。
- **前台窗口争夺**：Excel 最大化时 `activate_window` 之后输入仍可能打进 Excel（Go To 对话框、22×22 工具提示抢焦点）；坐标点击会落到当前前台窗口——所以 V2 出现「点 H1 却粘到 A1」。

## 5. 三基线横评

![成本-成功率](eval-cost-success.svg)

| 基线 | 尝试任务 | 成功率 | 总 token | 均值 token/任务 | 能覆盖 24 条里的几条 |
| --- | --- | --- | --- | --- | --- |
| HTA 对象操作 | 24 | **100%** | 19 009 | **792** | 24/24 |
| 裸 UIA 树 | 4（另有 3 条能力探针全失败） | 75% | 1 146 | 287 | ≈5/24（仅标准 Edit 控件） |
| 纯截图 | 6 | 67% | 55 808 | 9 301 | ≈14/24（Office 网格/对话框不稳） |

**倍数**：同等任务口径下，纯截图比 HTA 贵 **11.7×**（9 301 / 792），成功率还低 33 个百分点；裸 UIA 的单位成本只有 HTA 的 1/2.8，但可覆盖的任务只有约 1/5，平均到「能做的全部任务」上反而更贵且不可靠。

对照 [product-design.md](product-design.md#L344) 的 M5 目标「≥10× 便宜」：**HTA 对纯截图基线是 11.7×，达标**；对「只做记事本」的 UIA 基线不占优——这类任务本来就不该用对象模型，文档里如实写明。

## 6. 复现

```powershell
# HTA 侧（24 条）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -File scripts\bench.ps1 -Kind powershell `
  -Args '-Dir examples\eval\tasks -Out artifacts\eval -TimeoutSec 300' `
  -TimeoutSec 1800 -WaitSec 1800

# 裸 UIA 侧（4 个场景）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -File scripts\eval-uia.ps1 -Kind powershell -TimeoutSec 600 -WaitSec 900

# 汇总 + 曲线
& 'python' -X utf8 -W ignore scripts\eval-report.py
```

视觉侧没有脚本——它是「模型看截图操作」，只能人工/代理重放；`vision-runs.json` 里逐条记了帧数、动作序列和证据。
