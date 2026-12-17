# drivethelife.com 真实任务用例

四条任务对应一个普通用户在该站点上的真实诉求：找到某个型号的驱动、翻页定位、下载安装包、用站内搜索对照。
每条都是可复跑的 `[{op,args}]`，验收写在 `browser.eval` 里（不通过就 `throw`），跑法见
`docs\web-cases.md`。

| 文件 | 内容 |
|---|---|
| `01-find-canon-driver.json` | Canon 打印机 → 翻到第 2 页 → 定位 Bubble-Jet BJC-1000 → 详情页读 `Supported OS` |
| `02-find-dell-driver.json` | Dell 笔记本/台式分类（`Laptops_%26_Desktops`）→ 列表里的 Adamo 13 → 详情页 |
| `03-download-setup.json` | 详情页 → `thankspage` 解析真实下载链 → 取字节（`limit` 4 MB，链路验证） |
| `04-search.json` | 站内搜索 `printer driver` 是否返回型号链接（该站搜索为空模板，预期失败） |

注意：

- `headless: true` 必须配 `ua`（桌面 Edge UA），否则站点回 403。
- 03 的下载走 `browser.download` 的 HTTP 兜底（本机 Edge 126 的下载管道不落盘），返回 `how=http`。
- 站点 CDN 约 110 KB/s，完整 83 MB 要十多分钟；脚本用 `limit` 截断，只验"字节能拿到"。
