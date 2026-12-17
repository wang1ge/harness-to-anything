# 本地确定性站点用例

四条用例覆盖桌面自动化的四类常见网页动作：**登录表单、列表翻页、文件上传、多标签切换**。
全部走仓库自带的本地页，不依赖公网——公网站点会改版、会风控、会断网，本地页只依赖仓库自身，
所以这四条可以天天拿来当回归。

## 跑法

```powershell
# 1) 生成页面（写 artifacts\tmp\local-site\，任务里用相对路径打开）
powershell -NoProfile -ExecutionPolicy Bypass -File examples\web-cases\local-site\setup.ps1

# 2) 逐条跑
scripts\hta.cmd run examples\web-cases\local-site\01-login.json --json --allow-write --allow-destructive
```

## 用例

| 文件 | 动作 | 断言（失败即抛错） |
|---|---|---|
| `01-login.json` | 填账号/密码 → 点登录 | 正文出现「欢迎 alice，登录成功」 |
| `02-pagination.json` | 第 1 页 → 点「下一页」 | 正文出现「第二页条目：VPN 连不上」；`eval` 数出 2 个 `li` |
| `03-upload.json` | snapshot 拿文件控件 → `upload` 填路径 | 正文出现「已选择 upload-sample.txt」；`eval` 读到 `files[0].size > 0` |
| `04-tabs.json` | `new_page` 开第 2 页 → `switch_page` 来回切 | 每次切换后正文都是对应页的条目 |

## 两个真机结论（别的用例也会踩）

- **上传控件的 ref 不是固定的**：`<input type=file>` 在无障碍树里表现为一个「选择文件」按钮。
  本页 `snapshot` 里它是 `e3`，但换一个页面就不一定——所以任务里先 `snapshot`，再按当次结果填 `ref`。
- **切标签按地址/标题片段，别按序号**：`new_page` 开出的标签通常排在 `/json/list` 的最前面，
  「第 1 个」不一定是原来的标签。`switch_page` 支持 `list.html` 这种地址片段，最稳。

## 最近一次结果（2026-12-13）

4/4 通过，单条 1.2–1.6 秒。
