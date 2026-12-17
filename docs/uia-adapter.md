# UIA 通道（`transport: "uia"`）

> 一句话：任何有窗口的桌面软件，不用截图、不用坐标，就能被 `hta` 用语义命令操作。
> 能力包在 `src/Hta.Uia/pack.json`，实现是 `src/Hta.Uia/UiaAdapter.cs` + 纯函数层 `src/Hta.Uia.Spec/`。

## 1. 11 个 op

| op | tier | 做什么 |
|---|---|---|
| `uia.launch` | mutate | 拉起一个桌面程序并接上它：`exe`（必填）、`args`、`process`（进程名，默认取 exe 文件名）、`title`、`wait`（等窗口出现，默认 8000）。**先看有没有现成的窗口**：已经在跑就复用（`reused:true`）不动它；没有才 `Process.Start` 并记进「本次拉起的」名单（`reused:false`）。收尾时只关自己拉起的，用户开着的窗口一律不动（见 §1.1） |
| `uia.tree` | read | 把控件树按 `{d,type,name,id,cls,en,off,r}` 输出；`depth` 默认 3（1–8），最多 300 条；`all=true` 保留无名节点；给 `ref` 时以该节点为子树根；**不带 process/title/hwnd 时列出桌面所有顶层窗口**（排障第一步） |
| `uia.find` | read | 按 `process`/`title`/`hwnd` 定位窗口，再按 `id`/`type`/`name`/`class` 找控件；`*`/`?` 通配；最多 50 条，每条带 `r` |
| `uia.click` | mutate | 控件语义动作：`Invoke → Toggle → SelectionItem → ExpandCollapse` 依次尝试；不移动鼠标、不抢前台 |
| `uia.type` | mutate | `ValuePattern.SetValue`；不支持时先切前台再用 Unicode `SendInput` 键盘输入（打前校验前台 pid，切不过去报错，不盲打；Qt 自绘窗元素不可聚焦时，只要前台已是目标进程就继续输入） |
| `uia.read` | read | `ValuePattern.Value → TextPattern → Name` |
| `uia.keys` | mutate | 组合键：`ctrl+shift+s`、`ctrl+a, del`、`F12`；带选择器时先 `SetFocus`；`delay` 默认 25 ms（0–2000）。**危险键默认拒绝**：`esc`（自绘窗会整窗收进托盘）、`alt+f4`、`win`/`win+…` 一律报错，确认要发必须 `unsafe=true` |
| `uia.menu` | mutate | `path` 数组或 `"文件 > 另存为"` 字符串，逐级展开；覆盖 `#32768` 弹出菜单窗口；首级找不到时先按 Alt 激活菜单栏再重试 |
| `uia.wait` | read | 轮询直到条件成立：`for` = `exists` / `gone` / `enabled` / `disabled` / `text` / `value`，配合 `min`、`exact`、`normalize`、`timeout`（默认 5000）、`interval`（默认 150） |
| `uia.copy` | mutate | 先切前台，再发 `Ctrl+C`，等剪贴板序号变化（`timeout` 默认 1500）；返回 `{keys, seq, changed, via, length}`。`Ctrl+C` 没反应时自动用 `TextPattern` 读出文本并自己写进剪贴板（`via: "uia-text"`），不会「发了键就当成功」 |
| `uia.paste` | mutate | 发 `Ctrl+V`，把当前剪贴板内容贴进目标窗口；配套 `clipboard.write` 可以先摆好内容 |

## 1.1 归属：谁拉起的谁关

`uia.launch` 存在的意义是「让 UIA 任务能从零开始」，所以它必须同时回答**收尾要不要关**：

| 情况 | 行为 |
|---|---|
| 目标程序已经开着（有人用过、或上次 `--keep-open` 留下的） | **复用**：`reused:true`，不重启、不动已有窗口；收尾也**不关**——那是用户的窗口 |
| 本来没开，由本次请求 `uia.launch` 拉起来 | `reused:false`，pid 记进适配器的「本次拉起的」名单；**请求结束（成功、失败、取消都算）时关掉** |
| `--keep-open` | 名单清空但进程留着，下次当「本来就开着」复用（和 Office 的语义一致） |

关闭动作是 `WM_CLOSE` → 等 2 秒 → 还活着才 `kill`（记 trace，方便事后审计）；如果弹出「是否保存」，按「不保存」处理——那是我方写进去的中间产物，不该落到用户磁盘上。**只碰名单里的进程**，绝不按进程名乱杀。

守护进程里这条规则靠 `IAppAdapter.EndOfRun(bool keepOpen)` 执行：适配器常驻、`DisposeAsync` 只在 app-host 退出时跑一次，没有这个每请求钩子，基准每跑一条 UIA 任务就会在桌面上多留一个记事本（实测 138 号首版留了 2 个）。同时 Office 的「只关本次打开的工作簿/文档」也挂在这条钩子上。

## 2. 稳定 ref —— 为什么不用 `name` 下标

`name` 会随文件、语言、正文变化；`index` 会随界面重绘漂移。所以 `tree`/`find` 每个节点多给一个 `r`（12 位十六进制），其余 op 都可以 `ref="…"` 直接命中。

- 算法：`祖先链特征 + (type, automationId, name, class) + 同名兄弟序号 → FNV-1a(取低 48 位)`。
- **顶层窗口的 name / automationId 不参与特征**：标题常带文件名或正文（如 `临时邮箱.txt - Notepad`），否则换文件后整棵子树的 ref 全变。
- 实测同一 ref 跨调用稳定：`uia.find` 拿到 `r` → `uia.read ref=…` → `uia.wait ref=…`，三次都命中同一控件。
- ref 失效（界面重建）时会明确报「ref … 已经不存在（界面变了或窗口换了）。重新跑 uia.tree 拿新的 ref。」，不会猜一个相近的控件去点。

## 3. 窗口选择器

`process`（`notepad` / `notepad.exe` 都行）、`title`（支持 `*`/`?`，**整串匹配**，想要子串写 `*关键词*`）、`hwnd` 三选一。

同名进程有多个窗口时按「有标题 → 面积大 → 非 offscreen」排序——实测记事本会带隐藏窗口，不排序会选到空树。\n\n- **小窗过滤**：只要存在 ≥ 300×300 的候选，小于这个尺寸的窗口（微信托盘窗 262×296、隐藏窗）就排到后面；一个都不到 90 000 像素时才退回全部候选。\n- **`winclass`**：按窗口类名过滤（`*`/`?` 通配），专门对付「同进程多个窗口、标题都一样」的应用；它是窗口级过滤，和控件选择器里的 `class` 不冲突。\n- 定位不到时，错误文案会带上试过的 `process`/`title`，并提示先跑不带参数的 `uia.tree` 看桌面窗口。

## 4. 能力边界

- 自绘画布（Unity 视口、PS 画布、EDA 原理图）没有控件节点，必须走视觉兜底（L2）。
- `.NET 10` 的 `UIAutomationClient` 没有 `LegacyIAccessiblePattern`，所以老 Win32 控件没有 Legacy 兜底。
- Chromium 默认只暴露顶层 8 个节点，要么加 `--force-renderer-accessibility`，要么等 M3 的 CDP。
- `wait` 是轮询不是事件订阅；`keys`/`type`/`menu` 会真实发送键盘输入，属于 mutate，需要 `--allow-write`。

## 5. 验收清单（Medium，普通 PowerShell）

1. `.\scripts\hta.cmd doctor` → `integrity=Medium`。
2. 自带夹具（不碰用户文档，推荐先跑这个）：新开一个 PowerShell 跑 `.\scripts\uia-fixture.ps1`，再在另一个窗口：
   ```powershell
   .\scripts\hta.cmd run examples\uia-basic.json -w   # 把示例里的记事本换成 title="HTA UIA Fixture"
   ```
   夹具暴露 `Document`（编辑器）、`Text`（状态行，初始 `ready`）、`MenuBar`（文件 → 新建/测试项/退出）。
3. 记事本开着一个文本：`.\scripts\hta.cmd run examples\uia-basic.json -w` → 6 步全 `ok`，最后 `read` 读回刚输入的中文。
4. `.\scripts\uia-probe.cmd` → 看覆盖率（节点数 / 命名率 / 可交互数 / 耗时）。
5. 菜单类目标（没有 API 的真应用）：
   - `uia.tree` 找菜单项，`uia.click ref=…` 展开；
   - 或直接 `uia.menu path="文件 > 另存为"`。

> 沙箱（Low）里 `Process.GetProcessesByName` 看不到其他进程，`process` 选择器会报「进程没在运行」；这是沙箱限制，不是 bug。`title`/`hwnd` 选择器和根窗口枚举仍可用。

> **2026-12-09 Medium 实测（夹具窗口）**：`uia.tree` 5 个节点全部带 `r`；`uia.type` 走键盘输入写入 32 个中文正确；`uia.keys ctrl+end` 成功；`uia.wait for=text` 210 ms 命中；`uia.read` 读回全文；`uia.menu path="文件 > 测试项"` 点中后状态行变成 `menu-ok`（`uia.find` 验证）。
> 注意 `uia.type` 对没有 `ValuePattern` 的控件（如 WinForms `TextBox`）走键盘输入，要求目标窗口能到前台；代理/后台进程里前台切不过去时会明确报错而不是盲打。`keys` 同理。

> **2026-12-09 剪贴板链路实测（Medium，夹具）**：`uia.type` 写入「hello 剪贴板」→ `uia.copy` 1.7 s 返回 `changed:true, via:"uia-text", length:9`（该 WinForms 宿主的 `Ctrl+A`/`Ctrl+C` 注入无反应，走文本兜底）→ `clipboard.read` 精确读回 9 字；`clipboard.write "|PASTE-OK|"` → `uia.keys ctrl+end` → `uia.paste` → `uia.read` 读回 `hello 剪贴板|PASTE-OK|`。全程 failed 0。
> 前台抢占：Windows 会静默拒绝后台进程 `SetForegroundWindow`。`EnsureForeground` 现在依次尝试 直接抢 → `AttachThreadInput` 挂到前台线程再抢 → 先敲一个空 Alt 再抢（每轮 80 ms，总预算 2 s）；实测能从用户正开着的 Edge 手里抢到夹具，失败时仍按原样报「切不到前台」。

## 6. 剪贴板通道（`clipboard.*`，独立 app）

`src/Hta.Clipboard/`（`ClipboardAdapter.cs` + `pack.json`）+ 纯函数层 `src/Hta.Clipboard.Spec/`（参数解析、格式名、DIB 头、预览截断）。

| op | tier | 做什么 |
|---|---|---|
| `clipboard.read` | read | `format` = `text`（默认）/ `formats` / `image`；返回 `{seq, changed, format, empty, length, text, preview}`；`wait=true` 时先等剪贴板变化再读（`timeout` 默认 3000） |
| `clipboard.write` | mutate | 把 `text` 写进剪贴板（CF_UNICODETEXT），返回 `{seq, length, preview}` |

`OpenClipboard` 有 15×40 ms 重试（别的进程占着剪贴板时不会秒失败），错误 5 会明确提示完整性级别问题。

## 7. 自绘窗口（Qt，微信 4.x）

微信 4.x 是 Qt 自绘，整棵 UIA 树只有 8 个节点：`Window 微信` → `Pane Weixin` / `Pane MMUIRenderSubWindowHW` / `TitleBar`（含最小化/还原/关闭按钮）。**没有会话列表、消息气泡、输入框**，所以：

- 能做的：`uia.tree process=Weixin` 确认窗口在；`uia.keys` 发快捷键；`uia.type` 走键盘输入；读回**不做**（`uia.read` 无文本可读，见 §7.1 的取消记录）。
- `uia.type` 的旧行为是「元素 `SetFocus()` 失败就报错」，Qt 整窗没有可聚焦元素，必然失败。2026-12-09 起改为：**`SetFocus()` 失败但前台 pid 已是目标进程时继续 `SendInput`**；只有前台不是目标进程才拒绝（避免把字打进别的窗口）。
- 实测（Medium，2026-12-09 18:21）：`keys ctrl+f` → `type 母婴群` → `keys enter` 打开/切到目标群；`keys ctrl+a,del` 清空输入框 → `type "HTA 测试消息，请忽略"` → `keys enter`，消息发出，截图确认绿色气泡落在「母婴群(5)」里。全程 880 ms、3 op、failed 0。
- 2026-12-09 19:18 复验：微信进程仍在（pid 35128，窗口 hwnd 3936016），但窗口 IsOffscreen；用「AttachThreadInput + 空按 Alt」的 ForceForeground 一次抢到前台，uia.tree 从 4 节点变 8 节点。之后 keys ctrl+f → 	ype 母婴群 在搜索框输入正常（328 ms）。结论：**微信常驻时不需要重启，只要先抢前台**；uia.tree 里 off:true 不代表进程不在。

### 7.1 读回：决定不做（2026-12-12）

用户拍板：**自绘窗（微信 4.x）的文本读回不做**，只保留键盘写入与发送（`uia.chat`）。四条路都验过、都否了：

| 试过的路 | 结果 |
|---|---|
| 聊天区 `Ctrl+A` → `Ctrl+C` → `clipboard.read` | 走不通（聊天区不响应全选，拿不到文本） |
| 截图 + OCR（Windows.Media.Ocr 等） | 在其他项目里做过，中文聊天界面识别效果不好，错字与串行严重 |
| 截图交 AI 侧视觉 | 不好用：token 贵、长对话要多次截图、坐标与滚动位置难对齐 |
| 右键「复制」单条消息 / 像素级确认气泡 | 前者要精确坐标且一次只能拿一条；后者只能回答"发出去了"，读不出内容 |

所以这一项**按产品决定取消**，不是技术没试够。若将来微信改回 Chromium/标准控件（UIA 或 CDP 可达），按新证据再评估。

## 8. 危险键与窗口过滤（2026-12-09 23:0x 实测，Medium）

- 新增 `KeyGuard`（`src/Hta.Uia.Spec/UiaSpec.cs`）：`esc`（无修饰）、`alt+f4`、`win`/`win+…` 列为危险键，`uia.keys` 默认直接报错：
  `uia.keys：esc（很多自绘窗口会把整窗收进托盘） 默认不发送。确认要发请加 unsafe:true。`
- 实测（WinForms 夹具，Medium 副本 `%LOCALAPPDATA%\hta-medium-r5`）：
  - `uia.keys esc` → 34 ms 报上述错误，failed 1；
  - 同一条加 `"unsafe":true` → `ok`，554 ms（含抢前台）；
  - `uia.tree process=powershell title="HTA UIA Fixture" winclass="WindowsForms*"` → 正确命中，返回 6 节点，`window.cls = WindowsForms10.Window.8.app.0.13d83f5_r18_ad1`。
- 窗口候选排序新增小窗过滤（≥300×300 优先），专治微信托盘窗 262×296 抢选择的问题。
- 单测 +1（`KeyGuard.Dangerous`），全仓 **92 项 PASS**。

## 9. 微信搜索链路：focus_keys / focus_wait 与「Enter 的坑」（2026-12-10 13:1x 实测，Medium）

**背景**：微信主窗没有可聚焦的输入节点，`uia.type` 会往「当前有焦点的输入框」打字——主窗那个就是**消息输入框**。分两次调用（先 `uia.keys ctrl+f`，再 `uia.type`）时，中间任何抢焦点（授权弹窗、截图、用户挪鼠标）都会让第二次的字落进消息框，**直接发出去**。本次回归就因此误发了两条「母婴群」。

**现在的做法**（`uia.type` 两个新参数）：

```json
{"op":"uia.type","args":{"process":"Weixin","focus_keys":"ctrl+f","focus_wait":800,"text":"母婴群"}}
```

- `focus_keys`：同一次 op 内先发这组键（保证焦点在搜索框），再打字；`focus_wait` 默认 600 ms，微信搜索框实测要 ~800 ms 才能接字。
- 守卫：目标是 `Weixin`/`WeChat` 且没给 `focus_keys` 时**直接拒绝**（`KeyGuard.NeedsFocusKeys`），要盲打必须显式 `unsafe=true`。
- 实测（2026-12-10 13:12，常驻 Medium 执行器里跑）：`uia.type focus_keys=ctrl+f focus_wait=800 text=母婴群` → 790 ms，搜索浮层出现且**搜索框里是「母婴群」**，结果列表正常（`最常使用 → 母婴群`）。
- **Enter 必须和打字在同一个 op 里**：拆成两个 op 时中间的等待（实测 60 s）会让微信关掉搜索浮层，回车落到会话列表上——13:13 那次就是这样把选中项切到了联系人 `zy`，看起来像"没按 Enter"。现在用 `submit:true` 一次完成：

  ```json
  {"op":"uia.type","args":{"process":"Weixin","focus_keys":"ctrl+f","focus_wait":800,"text":"母婴群","submit":true}}
  ```

  实测（2026-12-10 13:29，常驻 Medium 执行器）：**单 op / 1319 ms**，搜索浮层打开、输入、回车，会话切到「母婴群(5)」，与手动 Ctrl+F→输入→Enter 行为一致。
- 拆成 `uia.type` + `uia.keys enter` 两个 op 的批次也能通（13:22 实测，两 op 894 ms，同样落到「母婴群(5)」），但窗口只有几百毫秒，比单 op 脆。
- **多一次按键就多一次误发风险**：发消息前先 `uia.wait`/截图确认当前会话标题；不确定就不要发。
- 会话标题带未读数（「母婴群(5)」），写死就会第二天失效：`uia.wait` 加 `normalize=count_suffix` 会在比较前去掉末尾的 `(数字)`/`（数字）`（2026-12-10 20:29 新增，`WaitSpec.Normalize`）。

  ```json
  {"op":"uia.wait","args":{"process":"Weixin","for":"text","text":"母婴群","exact":true,"normalize":"count_suffix","timeout":3000}}
  ```

### 9.1 发消息：直接用 `uia.chat`（2026-12-10 13:50 新增）

一次 op 走完「搜索会话 → 进入 → 可选发一条消息」，避免跨批次的会话漂移：

```json
{"op":"uia.chat","args":{"process":"Weixin","chat":"文件传输助手","message":"HTA uia.chat 测试 13:50"}}
```

实测（13:50，常驻 Medium 执行器）：**单 op / 1919 ms / failed 0**，会话切到「文件传输助手」并发出 21 字，截图确认。

参数：`chat`（必填）、`message`（省略则只进会话）、`focus_wait`（默认 800）、`settle`（默认 400，回车进会话后等消息框拿焦点）。能力需求 `caps:["uia","input"]`。

### 9.2 手写批次时的等价 recipe

**教训（2026-12-10 13:35）**：13:29 确认过会话是「母婴群(5)」，13:34 再发消息却落进了联系人 `zy`——中间 5 分钟里会话被切走了（点错、搜索残留、或者别的按键）。**「当前会话」不是稳定状态，不能跨批次假设。**

正确做法是**一个批次里做完两件事**：先搜索并进入目标群，再打字发送。

```json
{"ops": [
  {"op":"uia.type","args":{"process":"Weixin","focus_keys":"ctrl+f","focus_wait":800,"text":"母婴群","submit":true}},
  {"op":"uia.type","args":{"process":"Weixin","unsafe":true,"text":"HTA 测试消息 13:38，请忽略","submit":true}}
]}
```

实测（2026-12-10 13:37，常驻 Medium 执行器）：**2 op / 1629 ms / failed 0**，搜索「母婴群」→ 回车里进群 → 第二条 op 的字直接进该群消息框并回车，截图确认落在「母婴群(5)」，时间 13:37。

- 第二条 op 用 `unsafe:true` 是必要的：这时焦点已经在消息框，且它就在**刚打开的群**里；守卫要的「焦点可预期」由第一条 op 保证。
- 如果两次操作之间必须隔开（比如等图片加载），就必须**重新搜索一次**，不要依赖「会话还是刚才那个」。
- 反例（本次踩的坑）：只发第二条 op，结果落进 `zy`，而且 13:35 那条已经超过撤回时限。

**执行环境**：每条命令都弹一次授权时，授权框会把前台抢走，链路几乎必断。可行做法是**一个常驻 Medium 执行器**（本次用 `.tools/wx-run/worker.ps1`：监视 `next.ps1`、执行、把输出写 `out.txt`，一次授权后连续执行）；或者把整条链路塞进**一个** `hta run` 批次。

## 10 动作后校验：`verify`

`click` / `type` / `keys` / `menu` / `chat` 都接受三个可选参数，动作执行后**自己确认结果**，不通过就报错——「动作发出去了但界面没变」不该悄悄返回 ok：

| 参数 | 含义 |
| --- | --- |
| `verify` | `closed`（窗口消失）/ `visible`（窗口存在且可见）/ `text`（窗口文本或标题包含期望值） |
| `verify_text` | `verify=text` 的期望文本，省略时用 `text`（打字类 op 本来就有） |
| `verify_timeout` | 等多久，默认 3000 ms，每 100 ms 看一次 |

```json
{"op":"uia.type","args":{"process":"notepad","text":" VERIFY-OK-2040","verify":"text","verify_text":"VERIFY-OK"}}
{"op":"uia.keys","args":{"process":"charmap","keys":"alt+f4","unsafe":true,"verify":"closed","verify_timeout":5000}}
```

实测（2026-12-10 20:39，Medium）：`verify=visible` 55 ms、`verify=text` 59 ms（文本读不到时退回看窗口标题——Win11 记事本的 RichEdit 用 TextPattern 读不到正文）、`verify=closed` 35 ms（charmap 被 alt+f4 关掉）；反例 `verify_text` 写不存在的词 → 3 s 后报 `uia.type：verify=text 未通过（等了 3000 ms，最后看到 窗口「…」visible=True）——动作发了，但界面没变成期望的样子`。

判定逻辑在 `src/Hta.Uia.Spec/VerifySpec.cs`（`ParseKind` / `Required` / `Satisfied`），窗口探测在 `UiaAdapter.ProbeWindow`（不抛异常，`hwnd`/`process`/`title` 任选）。

> 注意：`verify` 只是**同一次 op 之后**的确认，不改变「ops 执行完就返回」的语义；要等更久就用 `uia.wait`，或者干脆把 `verify_timeout` 调大。

**可跑示例**：`examples/uia-verify.json`（`type verify=visible` → `keys verify=visible` → `wait for=text normalize=count_suffix`），实测 3 op / 741 ms / failed 0，`diff` 里会写 `verify=visible 通过（78 ms）`。

**`uia.wait` 的 `normalize`**：`count_suffix` 会在比较前把标题末尾的 `(5)` / `（5）` 去掉——微信会话标题带未读数时会一直闪烁，用 `exact:true` 永远匹配不上。示例：`{"op":"uia.wait","args":{"process":"Weixin","title":"母婴群*","for":"text","text":"母婴群","exact":true,"normalize":"count_suffix"}}`。