# Photoshop 案例（ps 包 · 实时驱动）

这里是用 HTA 的 `ps` 包（COM + ExtendScript）在 Photoshop 里**逐层画出来**的三个 PSDEE 风格样张，脚本全部是可读的 `.jsx`，不依赖外部素材。

| id | 标题 | 画布 | 典型耗时 | 预览 |
| --- | --- | --- | --- | --- |
| `fireball` | 熔岩火球 | 800×800 | ~48 s | [png/fireball.png](png/fireball.png) |
| `neon` | 霓虹灯牌海报 | 800×800 | ~25 s | [png/neon.png](png/neon.png) |
| `ink` | 水墨山水 | 800×800 | ~27 s | [png/ink.png](png/ink.png) |

每个案例对应 `cases/<id>.json`（画布、图层结构、调色板、运行时长、注意事项），脚本在 `jsx/<id>.jsx`。

## 怎么跑

需要一个能驱动 Office/Photoshop 的**中等完整性**环境（低完整性会话里 COM 起不来）。

```powershell
# 1) 起常驻执行器（只需一次，避免每次弹安全框）
Start-Process "<repo>\artifacts\runner\HtaRunnerFx.exe"

# 2) 提交渲染任务（PS 必须保持打开，因此带 -KeepOpen）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -Kind powershell `
  -File "<repo>\scripts\run-ps-case.ps1" `
  -Args '-Case ink -KeepOpen' -Id ink-run -TimeoutSec 900
```

产物：

- `artifacts\ps-cases\<id>.psd`（图层完整，可继续编辑）
- `artifacts\ps-cases\<id>.png`（导出预览）

`run-ps-case.ps1` 会把 jsx 里的 `__OUT__` 替换成 PSD 绝对路径，然后依次执行 `ps.eval` → `ps.export` → `ps.close`。

## 两个已知现象

1. **跑脚本时 PS 窗口像卡住/白屏**：`ps.eval` 在 Photoshop 主线程同步执行，期间不重绘；看到的是新文档的初始白底，脚本结束才一次性刷新，导出的 PNG 是对的。
2. **标签页堆积**：脚本开头会关闭所有 `case-*` 文档（`SaveOptions.DONOTSAVECHANGES`），但如果中途崩溃，仍可能残留；手动关掉即可。

## 三个案例的取舍

- `fireball`：程序化火焰和熔岩裂隙，观感偏插画；每次火舌弯曲方向、裂隙走向随机。
- `neon`：纯图层叠加的灯管辉光，最稳定、也最快。
- `ink`：随机折线山脊 + 云雾，靠不透明度和模糊做层次；题字用系统楷体。

另有 `jsx/type-portrait.jsx`（彩色字符人像）是试验稿：逐字建 300+ 文字层，渲染要 6 分钟且效果不稳定，未列入交付。
