# 浏览器包（`browser.*`）：用 CDP 驱动 Edge / Chrome

> 2026-12-11 落地。目标：**不抢焦点、不碰用户正在用的浏览器**，用一个独立 profile 把网页上的事干完——
> 打开页面、读正文、按快照点/填/选，需要时执行一段 JS、切标签、传文件、收下载。

## 1. 它是什么

`browser` 是一个和能力包平级的适配器（`src/Hta.Browser`，17 个 op），通道是浏览器自带的
DevTools 协议（CDP）：启动时开 `--remote-debugging-port`，用 WebSocket 发命令。
语义层是 **L0**——走的是浏览器的原生调试接口，不是模拟鼠标键盘，所以窗口可以最小化、可以无头。

它和 `uia` 的分工：

| 场景 | 用哪个 |
| --- | --- |
| 网页里的表单、按钮、正文、下载 | `browser.*`（快、稳、不看屏幕） |
| 浏览器自己的界面（地址栏、书签、原生文件对话框） | `uia.*` |
| 桌面软件 | `uia.*` / 对应应用的 COM 包 |

## 2. 十七个 op

**会话与页面**

| op | tier | 干什么 |
| --- | --- | --- |
| `browser.launch` | mutate | 起浏览器（独立 profile、调试端口），已有会话就复用 |
| `browser.attach` | destructive | 附着到一个**已经开着**调试端口的浏览器；`close` 只断连接 |
| `browser.status` | read | 会话概览：进程号、端口、profile、当前地址与标题 |
| `browser.navigate` | mutate | 打开地址并等加载完（没会话就自动启动）；也认本机文件路径（`artifacts\tmp\a.html`、`%TEMP%\a.html`），会自己转成 `file://`，文件不存在当场报错 |
| `browser.close` | mutate | 关浏览器（`Browser.close`，5 秒不退强杀）；profile 留着 |

**看与操作**

| op | tier | 干什么 |
| --- | --- | --- |
| `browser.snapshot` | read | 取无障碍树，返回 `ref` / 角色 / 名字 / 当前值 |
| `browser.click` | mutate | 按 `ref` 或 CSS `selector` 点（真实鼠标事件，拿不到盒子退化成 JS click） |
| `browser.fill` | mutate | 按 `ref` 或 `selector` 填文本（聚焦 + 全选 + insertText，覆盖原内容） |
| `browser.select` | mutate | 给 `<select>` 选值，按 `ref` 或 `selector` 定位（派发 input/change） |
| `browser.text` | read | 读 `document.body.innerText`（默认截 20 000 字）；带 `contains` 时正文里没有这个串就报错，可以当断言用 |
| `browser.eval` | destructive | 在页面里执行一段 JS 并取回结果（`returnByValue` + `awaitPromise`） |

**多标签**

| op | tier | 干什么 |
| --- | --- | --- |
| `browser.pages` | read | 列出所有标签（序号从 1 起、target id、地址、标题，标出当前页） |
| `browser.new_page` | mutate | 开新标签并切过去（`url` 缺省 `about:blank`） |
| `browser.switch_page` | mutate | 切标签：序号 / target id 或其前缀 / 地址或标题片段；不写回活动页。页签顺序会变（最新开的排最前），能按 URL 就别按序号 |
| `browser.close_page` | mutate | 关标签（默认当前页），自动连到剩下第一个 |

**文件与下载**

| op | tier | 干什么 |
| --- | --- | --- |
| `browser.upload` | destructive | 把本地文件填进 `<input type=file>`（`DOM.setFileInputFiles`，不点系统对话框） |
| `browser.download` | destructive | 触发下载并等文件落盘，返回落了哪些文件、多大、耗时 |

`download` 的实际路径：

- `ref` / `selector` 指向页面上的下载按钮（会先真实点击、带用户手势），`url` 则直接导航到下载地址。
- 目录用 `path`（缺省 `<HTA_HOME>/browser/downloads`），等文件的上限用 `timeout`（默认 20 s）。
- 返回值里 `how` 说明这次走的是哪条路：`browser`＝浏览器自己的下载管道，`http`＝适配器兜底。
  **这台机器上 Edge 其实下载了，只是没写进 `path`**：它忽略 `Browser.setDownloadBehavior` 的 `downloadPath`，
  把文件写进用户默认下载目录（注册表 `User Shell Folders` 的 `{374DE290-...}`，本机是 `D:\Downloads`）。
  2026-12-13 17:34 的复现实验：目标目录拿到 HTTP 兜底那份的同时，`D:\Downloads\x.bin` 出现同大小的一份——
  之前"Edge 不落盘 / 被扩展劫持"的结论是错的，真凶是下载目录被换掉了。
  现在的做法：等待时同时盯 `path` 和默认下载目录，**默认目录里的文件稳定后直接搬回 `path`**（`File.Move`，
  同名加序号）；如果兜底 HTTP 先拿到了成品，默认目录里的重复副本会被删掉（只认同名去序号 + 同大小，
  不碰用户自己下的文件）。所以跑完以后用户目录是干净的（17:39 复测：`D:\Downloads` 零新增）。
- 兜底仍然保留：浏览器确实取不到（服务端没 GET、要登录态、POST 型）时，适配器把链接抄下来用 `HttpClient`
  再取一次（同一个 UA、`Referer`、同源 cookie），安静超过 `wait`（默认 **500 ms**，最小 200）就提前转；
  HTTP 也取不到就回到浏览器等满 `timeout`，不会因为窗口短就误判失败。
  默认值下 55 号任务 **1.5 s**（127 号 1.1 s、109 号 2.0 s，都是含浏览器启动的整条任务时间）。
  在别的机器上以返回的 `how` 为准：`browser` 说明文件是浏览器自己落下的，`http` 说明兜底取回。
  **用 `selector` 或 `url` 才能兜底**：`ref` 反查不到 CSS 选择器。
- 大文件只想验证「链路能通」时传 `limit`（字节数）：HTTP 兜底只取前 N 字节，返回 `truncated: true`；
  不传就是完整下载。drivethelife 的 83 MB 安装器用 4 MB 验证，40 秒内出结果。
- 直接导航到下载地址时 Chromium 会以 `net::ERR_ABORTED` 结束这次导航，这是正常信号，不算失败。

```bash
# 装包（pack.ps1 已经构建并签名）
scripts\hta.cmd pack install artifacts\packs\browser-0.1.0.htapkg --force --allow-sandbox-change

# 打开一个页面并把正文读出来
scripts\hta.cmd run examples\browser-read.json --allow-write
```

`eval`、`upload`、`download` 是 **destructive**：它们能读走页面数据、能把本地文件送出去、能往磁盘写东西。
跑这三类 op 要显式给授权：

```bash
scripts\hta.cmd call browser.eval "{\"js\":\"document.title\"}" --allow-destructive
```

## 3. ref 的生命周期（最容易踩的一条）

`snapshot` 给每个可交互节点编一个 `ref`（`e1`、`e2`…），`click`/`fill`/`select`/`upload`/`download` 只认它。

- **一次快照内有效**：导航、点链接、切标签、`eval`、页面局部重绘之后旧 ref 全部作废，要重新 `snapshot`。
- 报「快照里没有 ref e7…」就是这种情况——不是参数写错，是页面变了。
- **也不跨进程**：每个 `hta run` 都是新进程、新适配器实例，`launch` 的会话和 ref 表都不会留到下一次调用。
  要连着操作同一个页面，就把 navigate→snapshot→click 写进**同一条 run**，或者先 `hta serve`、
  再每条命令加 `--via-http`（详见 §6）。
- `max` 默认 200 个节点；页面特别大或要"连纯文本节点一起看"时加 `all: true`。
- `snapshot` 是只读的：读完页面不会变，可以连着拍多次。

选择器与断言：

- `click`/`fill`/`select` 都接受 `selector`（CSS）**或** `ref`（上一轮 `snapshot` 给的编号）。**稳定页面优先用选择器**：AX 树一变，`ref` 编号就漂；只有"结构每次都不一样"的场景才值得先快照再按 `ref` 点。
- `text` 的 `contains` 是基准里用的断言原语：正文里找不到就直接失败并回一段开头文字，省得在脚本里再比对。
- `navigate` 认本机路径（含 `%TEMP%` 这类变量）：`file://` 跨机器不好写，写相对路径反而更省事。

## 4. 启动、附着与 profile

- 浏览器按顺序自动找：Edge（`Program Files (x86)` → `Program Files`）→ Chrome（`Program Files` → `(x86)` → `%LOCALAPPDATA%`）；
  也可以 `exe` 参数直接指定。
- profile 默认 `<HTA_HOME>\browser\profile`，**和用户自己用的浏览器完全隔离**：不共享 cookie、不抢窗口。
  同一个 profile 同时只能开一个实例；上一次没关干净会报启动失败，先 `browser.close`。
- `port` 默认 0——让浏览器自己挑端口，再从 profile 目录的 `DevToolsActivePort` 读回来（避免固定端口被占）。
- `headless: true` 走 `--headless=new`；默认有窗口，方便人看着它干什么。
  **无头模式的 UA 带 `Headless` 字样，有些站点（drivethelife.com 就是）直接回 403**；这时给 `ua`
  覆盖成一个普通桌面 UA（例如 `Mozilla/5.0 (Windows NT 10.0; Win64; x64) … Edg/126.0.0.0`）即可，
  `launch` 会补 `--user-agent=…`，下载兜底也复用同一个 UA。
- 进程启动后就退出时，错误里会带退出码；低完整性（Low 沙箱）下会直接提示"需要在普通桌面里跑"。
- **`attach` 只在对方启动时带 `--remote-debugging-port=N` 时可用**；`endpoint` 也可以直接写
  `http://127.0.0.1:N` 或只写端口。附着后 `close` 只断连接，不关对方的浏览器——
  所以冒烟脚本收尾要自己按 profile 路径杀进程。
- **上传不弹系统文件对话框**：`DOM.setFileInputFiles` 直接把路径塞给控件，本地文件必须是绝对路径、
  且要过 `fs` 授权（默认 profile 之外读不了）。填完回读控件里的文件名；页面若还有「上传」按钮，再 `click` 它。
- **下载**落到 `<HTA_HOME>\browser\downloads`（可用 `path` 改），`download` 会等你指定的时间内文件出现；
  浏览器把文件写到用户默认下载目录时（Edge 会忽略 `downloadPath`，见 §2 那段 `how` 说明），适配器把它搬回 `path`；
  浏览器真的取不到时才用同一个链接 HTTP 兜底，`how` 标出这次走的哪条路（`browser` / `http`）。

## 5. 实测与边界

**冒烟脚本（2026-12-11 23:45，Medium，Edge 156）**：`scripts\verify-browser.ps1` **十三步全通**（普通 PowerShell / Medium，Edge 156）——
launch → navigate → snapshot → fill/select → click 读回 → `eval`（`6*7==42` 且从 DOM 读回正文）→
`pages` → `new_page`/`switch_page`/`close_page` → `upload`（文件进了控件）→ `download`（文件落地）→
`attach`（附着到另一个自己起的调试端口），最后收尾关浏览器、杀残留进程、收守护进程。
**注意最后那一步**：`attach` 之后 `browser.close` 只断开调试连接、**不关对方的浏览器**，脚本按 profile 路径
自己收尾——所以看到「已断开附着的浏览器」是正常的成功态，不是没关掉。
整轮输出同时写到 `artifacts\tmp\verify-browser.log`（`Write-Host` 只上屏，贴回来常常只剩尾巴）。
那一轮的实际数字（`artifacts\tmp\verify-browser.log`，五十多行，含每一步的输出）：

| 步 | 这次的结果 |
| --- | --- |
| 1 包 | 已安装，`integrity=Medium` |
| 2 守护进程 | `127.0.0.1:9433` 就绪，token 已读 |
| 4 launch | Edge x86，`pid=10432`，调试端口 `9878`，`running=True` |
| 5 navigate | `file:///…/browser-smoke.html`，`readyState=complete` |
| 6 快照 | 8 个节点；`fill e4` → `测试`，`select e5` → `us` |
| 7 提交读回 | 正文匹配「填了 测试 / us」 |
| 8 eval | `6*7 = 42`；DOM 读回同一串 |
| 9 pages | 1 个页面 |
| 10 多标签 | 1 → 2 → 切回页 1 → 关掉页 2 → 1 |
| 11 upload | 1 个文件进了控件 |
| 12 download | 落地 14 字节 |
| 13 attach | 附着 `127.0.0.1:9444`，1 个页面，原会话断开 |

收尾后 `msedge` / `hta` 残留进程都是 0。

**环境事实（2026-12-11，本机）**：

- Edge `156.0.4314.58`（`C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe`）、
  Chrome `158.0.8127.108`（`C:\Program Files\Google\Chrome\Application\chrome.exe`）。
- **Low 完整性下不能可靠使用**：Chrome 直接崩（`crashpad … OpenProcess: 拒绝访问`、`mojo … Check failed`），
  Edge 能起来、调试端口也开得出来，但监听随后消失。浏览器 op 请在普通 PowerShell（Medium）里跑。
- 单测只覆盖纯函数（`src/Hta.Browser.Spec`：地址规范化、exe 探测、启动参数、端口文件、ref 解析、
  AX 树拍平、target 选择、页面选择、端点规范化、返回值截断、上传文件清单），真实浏览器由
  `scripts\verify-browser.ps1` 冒烟。
- **仓库里的 `hta.exe` 带 Low 完整性标签**：`src\Hta.Cli\bin\...` 是沙箱里构建的，目录和 exe 都带
  `Mandatory Label\Low Mandatory Level`，而 Windows 会把**从 Low 标签文件启动的进程**也压到 Low。
  于是哪怕在 Medium 终端里直接跑仓库的 exe，`hta doctor` 也报 `integrity=Low`，浏览器能起来、
  调试端口也开得出来，但页面是死的（`Page.enable` 一直没回执 → 两个空白页）。三条对策任选其一：
  1. 在普通 PowerShell 里跑一次 `scripts\build.ps1`（末尾会把 `src\**\*.exe` 的标签尽力提回 Medium）；
  2. 用 `scripts\hta.cmd`（它先 xcopy 到 `%LOCALAPPDATA%\hta\bin`，新文件继承 Medium 标签）；
  3. 直接跑 `scripts\verify-browser.ps1`——它发现 exe 带 Low 标签会自己复制到
     `%LOCALAPPDATA%\Temp\hta-bin-run-<pid>` 再跑，并打印这件事。

**边界**：

- `eval` 是"在你打开的那个页面里敲一行 JS"，没有额外沙箱：能读页面能改页面，所以定成 destructive、
  默认要显式授权。它不改变进程权限——页面里的 JS 拿不到本机文件（除非页面自己有权限）。
- `upload` 只支持页面里已经存在的 `<input type=file>`；`<input type=file>` 被 CSS 藏起来也认（CDP 不看可见性）。
- `download` 只认"点了之后浏览器自己存盘"这一条路；另存为对话框、打印成 PDF 这类原生 UI 走 `uia.*`。
- 截图、录屏、请求拦截、cookie 导出都不在包里。
- `click` 是坐标点击：元素被浮层盖住时会点到上面那层，先关遮罩。

## 6. 冒烟脚本

除了下面这个一次性冒烟脚本，`examples\benchmarks\28-browser-form.json`（表单闭环）与 `29-browser-tabs.json`（多标签）也进了 29 条基准，每轮全量都会跑到；它们走的是分组里的 `browser` 组，跑完 `scripts\bench.ps1` 会顺手清掉带 `browser-profile-` 前缀的浏览器进程。

```powershell
# 普通 PowerShell（Medium）里跑；不带参数就自动找浏览器
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-browser.ps1

# 指定浏览器、无头跑
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\verify-browser.ps1 -BrowserExe "C:\Program Files\Google\Chrome\Application\chrome.exe" -Headless
```

它做十三步：确认包已安装 → **起一个临时守护进程**（`serve --http`，端口 9433）→ 写冒烟页面 →
`browser.launch` → `browser.navigate` → 快照后填字、选值 → 点提交并读回正文确认 `填了 测试 / us` →
`eval`（`6*7` 与读回 DOM）→ 多标签（`new_page` / `switch_page` / `close_page`）→ 上传 →
下载 → 附着到另一个带调试端口的实例；最后关浏览器、收守护进程。

**为什么必须经由守护进程**：每条 `hta run` 都是一个新进程，也就一个新适配器实例——
`launch` 起的会话和 `snapshot` 给的 `ref` 都活不过这一条命令。脚本里所有 op 都走
`--via-http`，落在守护进程里同一个适配器上，`ref` 才不会一步就失效。自己写脚本时同理：
要么一条 `run` 里把 navigate→snapshot→click 连起来，要么先 `hta serve` 再逐条 `--via-http`。

任一步失败都会打印原因并返回 `2`；成功输出 `冒烟：全部通过`。
脚本只清理**命令行里带自己 profile 路径**的浏览器进程，不会碰你正开着的 Edge/Chrome。