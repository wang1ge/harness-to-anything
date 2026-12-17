# 真实站点用例库

每条用例是一组 `[{op, args}]`，`hta run <json> --json --allow-write --allow-destructive` 逐条执行，
靠 `browser.eval` 里 `throw` 或 `browser.text contains` 做验收。跑法与打分口径见 `docs\web-cases.md`。

| 目录 | 站点 | 用例 | 3 轮结果 | 说明 |
|---|---|---|---|---|
| `drivethelife` | https://www.drivethelife.com/ | 4 | 9/12（75%；剔除站点缺陷 9/9） | 驱动目录、分页、thanks 页下载、站内搜索；搜索页本身是空的 |
| `local-site` | 本地（`setup.ps1` 生成） | 4 | 4/4 | 登录、翻页、上传、切标签；完全确定，适合天天回归 |
| `books-toscrape` | https://books.toscrape.com/ | 1 | 3/3 | 列表 20 本 → 鼠标点 `li.next a` → 第 3 页 |
| `quotes-toscrape` | https://quotes.toscrape.com/ | 1 | 3/3 | 带 csrf 的登录表单 → Logout → 回游客态 |

## 环境怪癖（都会影响用例写法）

- **eval 的参数叫 `expression`**，不是 `script`；`browser.eval` 属于破坏性 op，跑用例要给
  `--allow-write`（或 `--force`），只给 `--allow-write` 之外的最小权限会报「需要 destructive 授权」。
- **没有 `browser.wait` 这个 op**。页面跳转/表单提交后的等待，用 `browser.eval` 里
  `(async()=>{ for(...){ ... await new Promise(r=>setTimeout(r,100)); } throw ... })()` 轮询——
  eval 会 await Promise，超时用循环次数控制。
- **navbar 上的链接，鼠标点击可能不触发导航**（quotes-toscrape 的 Logout，本机无头 Edge 156 上 3/3 不跳；
  同页 `elementFromPoint` 确认点击坐标就是那个 `<a>`；换 DOM `.click()` 立刻生效 3/3）。
  同一浏览器上 books-toscrape 的 `li.next a` 鼠标点击 3/3 正常，所以这是页面/链接层面的怪癖，
  不是适配器普遍失效——遇到时先用 eval `.click()`，并在用例注释里写明。
- **无头 UA 会被部分站点 403**，统一在 `browser.launch` 里给 `ua`。
- 登录/表单类站点常带 csrf_token 隐藏字段，浏览器提交会自带；用 HTTP 复现时要先 GET 取 token + 带 cookie。