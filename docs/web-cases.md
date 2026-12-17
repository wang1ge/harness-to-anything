# 真实站点用例：能不能把网页上的活干完

> 2026-12-13 落地。基准（`examples\benchmarks`）回答的是"每个 op 对不对"，
> 这里回答另一个问题：**给一个没见过的真实网站，agent 能不能把一条完整业务链跑通、成功率多少**。

## 1. 怎么评

- 用例放在 `examples\web-cases\<站点>\`，每条是一组 `[{op, args}]`，靠 `browser.eval` 里 `throw` 或
  `browser.text contains` 做验收——**没有"人工看一眼"的环节**，跑完就是 ok / 失败原因。
- 每条用例跑 **3 轮**，每轮重新 `launch`（独立 profile）到 `close`，统计通过率与耗时。
- 浏览器默认无头。**无头 UA 带 `Headless` 字样，很多站点直接 403**，所以用例里都显式给 `ua`。

## 2. drivethelife.com（Driver Talent 落地页）

站点结构（静态 HTML，可爬）：

```
/drivers/                                 品牌索引
  /drivers/brands/<Brand>/                分类（Canon 9 个）
    /drivers/brands/<Brand>/<Category>/   型号列表，分页 /2/ /3/ …
      /Download-<Brand>-<Model>-drivers/  型号详情（Supported OS / Description / Download Now）
        → /thankspage/DriverTalentSetup.exe?variant=…&device_id=…   “谢谢下载”HTML
          → /download/DriverTalentSetup.exe?variant=…               真文件（83 440 040 B，MZ 头）
```

几个坑（都写进了用例）：Dell 的分类名里有 `&`，必须写成 `%26`；站点的搜索页把 search 拼成
`/serach/?q=`；详情页的 `Download Now` 给的是**自家安装器**，不是驱动包本身。

### 2.1 用例与结果

| # | 用例 | 验的是什么 | 3 轮结果 | 耗时 |
|---|---|---|---|---|
| 01 | `01-find-canon-driver.json` | 品牌 → 分类 → 翻页 → 型号列表里定位 BJC-1000 → 详情页读出 `Supported OS` | **3/3** | 4.1 / 4.8 / 4.9 s（7 op） |
| 02 | `02-find-dell-driver.json` | Dell 分类（`%26`）→ 列表 ≥20 个型号 → Adamo 13 详情页 | **3/3** | 4.6 / 4.1 / 3.9 s（7 op） |
| 03 | `03-download-setup.json` | 详情页 → thanks 页解析真链 → `browser.download` 拿到字节 | **3/3** | 13.9 / 87.8 / 75.4 s（`how=http`，每条 4 000 000 B） |
| 04 | `04-search.json` | 站内搜索 `printer driver` 是否给出型号结果 | **0/3**（站点缺陷） | 8.0 / 3.0 / 2.9 s |

**合计 9/12 = 75%**；把 04（站点自身搜索为空模板）排除后，**9/9 = 100%**。四个站点合起来 **19/22 = 86%**，剔除站点缺陷后 **19/19 = 100%**。

04 的失败不是适配器问题：搜索页静态 HTML 里只有导航和页脚，正文 623 字，没有任何结果节点，
脚本块也只有广告位——这个站的搜索依赖后端且当前不返回结果。

03 用 `limit: 4000000` 只取前 4 MB 验证链路（站点 CDN 约 110 KB/s，完整 83 MB 要十多分钟）；
**完整包另外全量下过一次**：`HTTP 200`、`application/octet-stream`、83 440 040 B、MZ 头，和 `HEAD` 的
`Content-Length` 一致。

### 2.2 顺手补的两个能力

- `browser.launch` 的 **`ua`**：覆盖 `--user-agent`。不加的话 headless 访问 drivethelife 直接
  `403 Access Denied`（非无头正常）。
- `browser.download` 的 **`selector`**、**`limit`**、返回里的 **`how` / `truncated`**：
  Edge 会忽略 `downloadPath`、把文件写进用户默认下载目录（`D:\Downloads`）；适配器会盯着那儿，
  稳定后搬回调用方给的 `path`（2026-12-13 修正：之前"取到字节但不落盘"的结论是错的）。
  浏览器真的取不到时才按链接自己 HTTP 取一次（安静 0.5 秒就提前转）；`limit` 用来对大文件只验前 N 字节。

## 3. 本地确定性用例（`examples\web-cases\local-site`）

公网站点适合"证明能干真活"，但不适合天天回归——会改版、会风控、会断网。所以另有一组
完全本地的四条用例，覆盖网页操作的四类常见动作：

| 用例 | 动作 | 断言 |
|---|---|---|
| `01-login.json` | 填账号密码 → 点登录 | 正文出现「欢迎 alice，登录成功」 |
| `02-pagination.json` | 第 1 页 → 点下一页 | 正文出现第 2 页条目；`eval` 数出 2 个 `li` |
| `03-upload.json` | `snapshot` → `upload` 填本地文件 | 页面回显文件名；`eval` 读到 `files[0].size > 0` |
| `04-tabs.json` | `new_page` → `switch_page` 来回切 | 每次切换后正文都是对应页的条目 |

跑法：先 `examples\web-cases\local-site\setup.ps1` 生成页面，再逐条 `hta run`。
2026-12-13 实测 **4/4**，单条 1.2–1.6 秒。两个真机结论：上传控件的 `ref` 会随页面变化，
必须当次 `snapshot` 拿；切标签按地址片段（`list.html`）而不是序号——`new_page` 开出的标签
通常排在列表最前面，序号不稳。

## 4. 另外两个公网练习站（books / quotes）

两个站点都是 Zyte 的公开练习站，稳定、无需登录态，适合放进日常回归。各一条用例、各跑 3 轮。

| # | 用例 | 验的是什么 | 3 轮结果 | 耗时 |
|---|---|---|---|---|
| 01 | `books-toscrape/01-catalogue-page.json` | 第 2 页 20 本 → 鼠标点 `li.next a` → URL/页码到第 3 页 | **3/3** | 6.4 / 6.5 / 7.0 s（6 op） |
| 01 | `quotes-toscrape/01-login-logout.json` | 带 `csrf_token` 的登录表单 → Logout → 回游客态 | **3/3** | 3.5 / 3.7 / 3.9 s（9 op） |

这两条顺手钉住了几个写用例时容易踩的坑（都记在 `examples/web-cases/README.md`）：

- `browser.eval` 的参数叫 **`expression`**，且属于破坏性 op，跑用例要给 `--allow-write`；
- **没有 `browser.wait`**，跳转后的等待用 eval 里的 `async` 轮询（eval 会 await Promise）；
- quotes 的 navbar `Logout` 链接在本机无头 Edge 上鼠标点击 3/3 不跳转（`elementFromPoint` 证明坐标就是那个
  `<a>`），换 DOM `.click()` 立刻生效；同一浏览器上 books 的分页链接鼠标点击 3/3 正常——属页面/链接层面的怪癖，
  用例里改用 DOM click 并注明原因。

## 5. 评测三分法与打分模板

跑完一个站点，失败要分三类，**别把站点的问题算到适配器头上，也别把自己的坑算成站点不行**：

| 类别 | 判定标准 | 处理 |
|---|---|---|
| **A 适配器缺陷** | 同一动作在别的站点/本地页能过，只在这里挂；日志里是选择器、协议、超时等实现细节 | 修适配器，补一条本地页回归 |
| **B 站点缺陷** | 页面本身就缺功能或返回空模板（如 drivethelife 的 `/serach/`），HTTP 层拿到的就是空结果 | 记为站点问题，在报告里给证据（字节数、正文长度、节点数），不算成功率分母 |
| **C 环境限制** | 锁屏、无头 UA 被 403、下载被写到用户默认目录、CDN 太慢 | 写明绕过方式（`ua`、`limit`、`how=http`、自动搬回 `path`、解锁），单独统计 |

打分表（直接抄）：

| 站点 | 用例数 | 轮次 | 通过 | 成功率 | A 类失败 | B 类失败 | C 类失败 | 平均耗时 |
|---|---|---|---|---|---|---|---|---|
| drivethelife.com | 4 | 3 | 9/12 | 75%（剔除 B 后 9/9） | 0 | 3（搜索） | 0 | 01/02 ≈4.4 s，03 因限速 14–88 s |
| local-site（本地） | 4 | 1 | 4/4 | 100% | 0 | 0 | 0 | 1.2–1.6 s |
| books.toscrape.com | 1 | 3 | 3/3 | 100% | 0 | 0 | 0 | 6.4–7.0 s |
| quotes.toscrape.com | 1 | 3 | 3/3 | 100% | 0 | 0 | 0 | 3.5–3.9 s |

结论写法：先给「**能否完成**」（通过/总数、剔除 B 类后的分母），再给「**为什么没完成**」（按 A/B/C 归因），
最后给「**复跑条件**」（UA、限速、工位状态）。

## 6. 复跑

执行器在跑（`docs\runner.md` §6）的前提下：

```powershell
# 单条
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\submit-job.ps1 `
  -Kind powershell -File "$PWD\artifacts\tmp\run-task-file.ps1" `
  -Args '-Task "<repo>\examples\web-cases\drivethelife\01-find-canon-driver.json"' `
  -Id webcase-01 -TimeoutSec 300

# 3 轮统计（脚本在 artifacts\tmp\dl-eval-run3.ps1 / dl-eval-run12.ps1，产物 artifacts\tmp\dl-eval\results-*.json）
```

结果里每条 op 的 `status`、`ms` 都在 `--json` 输出中；失败会带 `error` 首行，可以直接贴进报告。
