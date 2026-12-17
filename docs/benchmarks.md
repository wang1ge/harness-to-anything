﻿# 任务基准：138 条主基准 + 62 条加宽，验证「装完真能干」

单元测试证明每个 op 的参数解析、边界与报错是对的；**任务基准证明一整套 op 串起来能把一件真事干完**。两者缺一不可：没有测试，改一行就可能悄悄改坏语义；没有基准，测试全绿也可能在真实 Office 文件上翻车（比如透视表之后插图表、或 Word 连开两个文档）。

基线目录：`examples/benchmarks/`，运行器：`scripts/bench.ps1`，产物：`artifacts/bench/`。
> **跑基准前先确认工位没锁屏**（2026-12-13 03:50 实测）：`9-uia-notepad` / `25-uia-notepad-copypaste` 会因为
> 「前台是 LockApp、切不过去」失败，`8/23/24/10` 四条会报 clipboard.write：打不开剪贴板（Win32 错误 5）
> ——锁屏后默认桌面临时切到 Winlogon，OpenClipboard 一律拒绝访问。**解锁后 2026-12-13 13:17 复跑已恢复 34/34**（`scripts/verify-all.ps1` 全程 114.8 s、exit 0、fail 0；基准 90.6 s / 22 985 token）。

## 1 一百三十八条任务

Excel（32 条）：

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 01 | 数据清洗 | `dedupe`/`filter` 的参数语义；op 之间能否串起来 | 去重后 4 行；筛选「活跃」后可见 2 行；文件落盘 |
| 02 | 报表排版 | 样式类参数是否是人类描述层面写得对的 | 表头加粗带底色；>300 的单元格有填充；首行冻结 |
| 03 | 透视表 + 图表 | 透视表区域当数据源；图表标题与系列数 | J1 起是计数矩阵；柱状图 2 个系列 |
| 04 | 公式 → PDF | `"=..."` 就是公式、重算后值才可读、导出通道选择 | SUM/AVERAGE/COUNTIF = 55 / 13.75 / 2；PDF 落盘 |
| 11 | 排序 + 自动筛选 + COM 探可见单元格 | `sort` 拒绝含公式区域；`visibleRows` 是「去表头」行数；`com` 能否做交叉验证 | 按金额降序；筛选后可见 5 行；clear 后全部可见 |
| 12 | 条件格式三条规则 | `between` 要 value+value2；`clear` 真把规则删干净；公式规则带相对行号 | >=90 绿 / <60 红 / 60–89 黄；Count 依次 3、0、1 |
| 13 | 工作表增改名、列宽、冻结、合并、下拉校验、定义名称 | 改名先按 sheet 取旧表；`widths` 对象写法与 autofit 互斥；`validation` 三项清单 | 工作表 `[数据, 统计]` 且活动表是「统计」；`Names.Count=1`；合并区 `$A$6:$C$6` |
| 14 | 一张表插三种图 | `at` 是左上角锚点；饼图必须 `byColumns` 才是一个系列多扇区；COM 能反查图表对象 | `ChartObjects.Count=3`；ChartType 依次 51 / 5 / 4 |
| 15 | 40 行数据 + 整列公式 | 一次写 41x4 的尺寸校验；公式以 `=` 开头写入后必须 `calc` 才有 `Value2` | D2 重算后 = 60（B2-C2）；40 行公式全部有值 |
| 16 | `excel.com` 写属性并回读 | `steps` 逐级走 + `set`；拒绝名单之外的一般属性都能改 | A1 加粗后读回 true；B1 百分比格式读回 `0.00%` |

| 27 | 批注 / 超链接 / 页面设置 + 图表外观 | 新增的 `comment`/`hyperlink`/`print` op 的 COM 路径；`chart` 的 `style`/`legend`/`data_labels` | 批注正文读回；超链接地址读回；图例在底部（-4107）且首个系列有数据标签。插图与页面设置受环境限制，见文末说明 |
| 54 | 图片插入 + 形状计数 | `picture` 的 `at` 锚点与 `width` 缩放；Excel 包没有 `new`，新建只能 `open{create:true}`；`save` 不传 path 才是就地保存 | 图片落在 C2 起；`Shapes.Count=1`；文件落盘 |
| 65 | 存盘后重开再追加 | 重开工作簿时 `open` 不覆盖旧内容；追加落到 A4 而不是 A1 | 重开后 A1 仍是旧值，新增行在 A4 |
| 66 | 一表多种格式 | `format` 的 bold/bg/align/border/wrap/number_format 组合；`width{autofit}`；`freeze`；`name{refers_to}`；`print{print_area}`；`com` 读回 | B2 数字格式读回 `#,##0.00`；冻结/定义名称/打印区域都生效；文件落盘 |
| 67 | 条件格式（公式规则） | `condformat` 的 `formula` 规则带相对行号，覆盖整列数据区 | 三条规则并存；命中数与数据一致 |
| 81 | 下拉校验 / 合并 / 批注 / 超链接 | `validation{type:"list",source:"甲,乙"}`（参数是 **source**，不是 values）；`merge` 带值；`comment`/`hyperlink` 写完能用 `com` 读回 | C2 有列表校验；合并区 A5:C5；B2 批注正文读得回 |
| 83 | 筛选 + 排序 | `by:"金额"` 认表头文字（也可写列字母 C），先排后筛序号不乱；`filter{field:2}` 是区域内列序号（1 起）；`filter{clear:true}` 才清得掉 | 按金额降序；筛后可见 3 行；清除后恢复 6 行 |
| 84 | 饼图 + 折线图 | `chart` 的 type 映射（pie=5、line=4）；两个图表的 `at` 锚点不能重叠，否则 ChartObjects 数对不上 | ChartObjects.Count=2；ChartType 依次 5 / 4 |
| 85 | 两列去重 + 透视表 | `dedupe{keys:"地区,品类"}` 认表头文字（也可 "A,B"）；`pivot{values:"单量",agg:"sum"}`——values 是字符串、聚合用顶层 agg | 去重后 5 行；透视表按地区汇总 |

Word（21 条）：

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 05 | 会议纪要 | 多段写入、查找、导出 PDF | 纪要段落齐全；PDF 落盘 |
| 06 | 模板填充 | `all:true` 全量替换、连续两个文档不串 | 4 个占位符全部替换；填充稿落盘 |
| 17 | 查找 / 只替换第一处 / 全部替换 / 大小写敏感 | `Find.Execute` 的 MatchCase 与 Replace 模式（1=只第一个、2=全部） | `all=false` 只换第一处；`case=true` 找不到 acme |
| 18 | 模板占位符填充 → PDF | replace 连续多次都是全量；export 的 path 可省略扩展名 | 4 个 `{{...}}` 全被替换；docx 与 pdf 都存在且 pdf 非空 |
| 19 | 追加到末尾 / 插到开头 + 字数统计 | `at=end/start` 对应 `Content.InsertAfter/InsertBefore`；`words` 走 ComputeStatistics | 正文以「【封面】」开头；`words>0`；PDF 生成 |
| 35 | 全文替换 + 导出 | `find` 的 replace 默认全部替换；三处「甲方」一次换完 | 正文无「甲方」、有 3 处「乙方」；PDF 落盘 |
| 36 | 长文档分页与检索 | 6 段长文写入；`find` 在长文里定位；PDF 页数 | 「雪豹协议」出现；PDF > 5 KB |
| 37 | 另存副本 | `save` 的 path 与 `export` 是两条路；原文档不动 | 37-copy.docx 落盘且与原文件同大小量级；PDF 落盘 |
| 57 | 开头插入 + 字数统计 | `at:"start"` 对应 `Content.InsertBefore`；`info` 的 `words` 走 ComputeStatistics | 正文以新增段落开头；`words>0`；文件落盘 |
| 58 | 大小写敏感查找 | `find` 的 `case:true` 只命中精确大小写的那一处；`replace` 默认全量 | 只替换 1 处，另一种写法原样保留 |
| 59 | 另存 + 导出双产物 | `save{path}` 与 `export{path}` 互不影响 | `59-copy.docx` 与 `59.pdf` 都存在且非空 |
| 68 | 存盘后重开再追加 | 关掉再开的文档 `info.path` 是否还是原文件；追加落到末尾而不是新文档 | 重开后正文含旧内容 + 新段落；文件被改动 |
| 69 | 混合大小写替换 | `case:false` 一次换掉 `Acme`/`ACME`/`acme`，`case:true` 只动精确写法 | 全量模式 3 处全换；敏感模式剩下的写法不变 |
| 86 | 多段写入 + 统计 | `write` 的 `\r\n` 落成多段；`info.words` 走 ComputeStatistics；save 给 path 是另存 | 三段成篇；words > 0；文件落盘 |
| 87 | 连续两次替换 | 第一次全量（`all` 缺省真）、第二次 `all:false` 只换第一处；替换在第一次结果上继续 | 三处甲方→乙方，仅第一处再变丙方 |
| 88 | 另存 + 导出 PDF | `save{path}` 换落点且 `info.path` 跟着走；`export` 是另一条通道，不改 path | 88-copy.docx 与 88.pdf 都在 |
| 89 | 两次追加顺序 | `write{at:"end"}` 是 InsertAfter，连续两次追加的先后不能颠倒 | 正文顺序：开头 → 第一次 → 第二次 |
| 90 | 中文标点 + 长段落 | 全角标点与 `\t` 原样保留；约 1 200 字长文不截断；长文 words 计数 | 标点制表符保留；words > 100；PDF 落盘 |
| 120 | 从零建文档 + 制表符列 | `open{create:true}` 新建；`write` 的 `\t` 与 `\r\n` 原样保留；`save{path}` 另存 | 文件与 PDF 落盘；列对齐保留 |
| 121 | 词替换 + 计数校验 | `replace{all:true}` 全量替换；`read` 取全文后能数字符串出现次数 | 「旧版流程」0 次、「新版流程」4 次；副本落盘 |
PowerPoint（20 条）：

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 07 | 演示稿 | 版式、占位符编号、导出 | 4 页；第 4 页占位符 2 被填充 |
| 20 | 连加 4 页（含空白页）+ 指定位置插页 + 删页 | `add_slide` 的 layout 与 index；`delete_slide` 的越界校验 | 最终 4 页；`index=2` 插到第 2 页 |
| 21 | 三种版式 | layout 名 → ppLayout 常量（1/2/12）；fill 的 placeholder 序号 | 3 页；空白版式下 fill 能落到文本框 |
| 22 | 导出 PDF | PowerPoint 导出在不同版本签名不同，适配器按 `ExportAsFixedFormat`→`SaveCopyAs`→`SaveAs` 逐级回退 | 3 页全部导出且字节数 > 5 KB |
| 38 | 删页 | `delete_slide` 的序号语义（1 起）与剩余页数 | 4 页删第 2 页后剩 3 页 |
| 39 | 按序号与名字填占位符 | `fill` 两种定位方式；序号从 1 起 | 标题页与正文页都写上指定文字 |
| 40 | 空白版式加文本框 | `blank` 布局没有占位符，`fill` 要自动新建文本框 | 新页有文本框且文字读得回 |
| 60 | 三页另存副本 | `save{path}` 另存后 `info` 仍指向新文件；页数不变 | `60-copy.pptx` 落盘；3 页 |
| 61 | 按名字填占位符 | `fill{placeholder:"title"/"body"}` 名字定位（不依赖序号） | 标题页与正文页都读到指定文字 |
| 70 | 三种版式混排 | `add_slide` 的 layout 只有 `title`/`blank`，其余名字落 2 号（标题+内容）；`fill` 按序号 | 5 页；第 3、5 页标题读到指定文字 |
| 71 | 另存副本 + 导出 PDF | `save{path}` 只换落点不改页数；`export` 走 ExportAsFixedFormat 回退链 | `71-copy.pptx` 落盘；`71.pdf` > 5 KB |
| 91 | 封面 + 议程 | `fill` 的序号定位（标题 1、正文 2）；`read` 取全文；`export` 出 PDF | 两处文字读回；PDF 落盘 |
| 92 | 指定位置插页 | `add_slide{index:2}` 是「插到第 2 页」，原有 3 页依次后移 | 4 页；第 2 页正是新页 |
| 93 | 连删两页 | 删除后序号前移：删第 2 页后原第 3 页变成第 2 页，第二次要删新的第 2 页 | 5 页 → 3 页；剩页顺序正确 |
| 94 | 同一占位符连填两次 | `fill` 是「设成」不是「追加」；第二次覆盖第一次 | 标题只留最后一次的文字 |
| 95 | 导出两次 | `export` 允许覆盖同名产物；两次导出都成功且字节数 > 0 | 两个 PDF 都在且非空 |
| 96 | 先存再另存 | `save{path}` 后 `info.path` 跟着换；再另存一次仍能写 | 原文件与副本都在；页数不变 |
| 97 | 长正文一页 | 十行正文挤进一个 body 占位符；`read` 全量读回 | 十行都在；PDF 落盘 |
| 98 | 空白页 + 标题页混排 | `layout:blank` 没有占位符，`fill` 要自动建文本框；`title` 页仍按序号填 | 两页文字各自读回 |
| 99 | 八页长文档 | 8 次 `add_slide` + 8 次 `fill` 的循环稳定性；最后一次 `export` | 8 页；页数与文字都正确 |

剪贴板（9 条）+ UIA（21 条）+ 跨包（2 条）：

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 08 | 剪贴板往返 | `write`/`read` 的 seq 语义 | 两次读回与写入一致；seq 单调递增 |
| 23 | Unicode / emoji / 长文本 | CF_UNICODETEXT 不走 ANSI 转换 | 中文/emoji/换行一字不差；`formats` 含 unicode-text |
| 24 | formats / changed / 空位图 | `seq`（GetClipboardSequenceNumber）是判断「剪贴板真的变了」的可靠信号 | 内容不变时 `changed=false` 且 seq 不变；文本时不硬失败 |
| 09 | UIA 写记事本并读回 | 真实 GUI：输入、等待、读取 | 文本进窗口；`wait` 命中文本；`read` 拿到正文 |
| 25 | UIA + 剪贴板复制/粘贴 | `uia.copy/paste` 依赖「窗口在前台 + Ctrl+C/V」；`clipboard.read` 是唯一能证明复制真发生的信号 | copy 后剪贴板有刚打的字；改剪贴板后 paste 贴回新内容 |
| 10 | 跨包流水线 | Excel → PDF → 剪贴板 | B6 汇总值正确；PDF 路径进剪贴板且指向真实文件 |
| 41 | 菜单全选 + 复制 | 走菜单（`selectall`）而不是快捷键；复制后剪贴板才是证据 | 剪贴板内容等于记事本原文 |
| 42 | 全选后整段覆盖 | 先 `ctrl+a` 再输入，旧内容不留 | 新文本出现、旧文本消失 |
| 43 | 连续两次写读 | `seq` 单调、内容各自独立 | 两次读回分别等于两次写入 |
| 44 | Unicode 边界 | emoji / 全角 / 组合字符不经 ANSI 转换 | 逐字相等 |
| 62 | 千字长文本往返 | 1 000 字以上的单次写入不受长度截断 | 读回长度与内容一致 |
| 63 | formats 清单 | `format:"formats"` 只列格式名、不取内容 | 含 `unicode-text` |
| 76 | 多行与制表符 | 换行、`\t` 原样往返（表格类粘贴的底座） | 两行两列制表符文本一字不差 |
| 77 | 全角标点与 emoji 长串 | 全角/中文标点/emoji 混排；2 000 字长串不截断 | 逐字相等；长串读回长度一致 |
| 52 | 前台开关 + 窗口状态 | `uia.window` 的 `foreground`；最小化时 `keys` 会先还原窗口；`type` 默认仍抢前台 | 输入成功、`wait` 命中新文本 |
| 56 | 点击菜单项选全选 | `uia.click` 走 UIA Invoke（不抢前台）；菜单项按名字模糊匹配 | 剪贴板内容等于原文 |
| 73 | 窗口状态查询 | `uia.window` 的 `foreground`/`visible`/`minimized` 三个字段；输入前后窗口状态不变 | 输入成功；`window` 两次都可读 |
| 74 | 全选覆盖 + 复制 | `keys ctrl+a` 后再 `copy`，复制到的是新内容；`clipboard.read` 是唯一证据 | 两次复制内容分别对应两次输入 |
| 75 | 等待元素出现 | `uia.wait{for:"exists",min:1}` 在新窗口上等到 Document 才动手 | 等待命中；随后输入与读取成功 |
| 100 | 控件树 + 按类型查找 | `tree{depth:4}` 的层级；`find{type:"Document"}` 不靠名字找控件；`window` 与输入前后 | Document 找到；输入读回；窗口字段可读 |
| 101 | 等文本出现 | `uia.wait{for:"text",text:"…"}` 的轮询语义（不是 sleep） | 1 秒内命中；随后读取成功 |
| 102 | 全选覆盖 + 末尾追加 | `keys ctrl+a` 覆盖、`ctrl+end` 定位末尾再输入 | 旧内容消失；新内容在末尾 |
| 103 | 走菜单新建标签页 | Modern 记事本的菜单项叫「新建标签页」（不是「新建」）；`uia.menu{path}` 的路径分段 | 菜单命中；新标签页出现 |
| 104 | 中文 + emoji 复制粘贴 | `uia.copy/paste` 的键盘路径与 `clipboard.read` 交叉验证 | 剪贴板与窗口正文都含 emoji |
| 105 | 千字长文一次输入 | `uia.type` 长文本不被截断；`read` 长度对得上 | 读回长度 > 900 |
| 122 | 三次输入累积 + 整段覆盖 | `type` 在已有内容后是追加（光标在末尾）；`keys ctrl+a` 后再 `type` 才是替换 | 三次后含 C3；覆盖后只剩 OVERWRITE-122 |
| 123 | 剪贴板长文 → 粘贴 → 复制回 | `paste` 走 Ctrl+V（不是给控件赋值）；`copy` 走 Ctrl+C | 窗口与剪贴板都含尾部标记 |
| 128 | 多行文本一次输入 | `\r\n` 落成真换行、不被吞；全选复制是第二证据 | 三行都进窗口，剪贴板三行齐全 |
| 129 | 按标题定位 + 名字通配 | `window{process}` 报 pid/标题；`find{name:"*129*"}` 的通配匹配 | 找到控件并读回正文 |
| 130 | 清空后追加 + 从头插入 | `keys backspace` 清空、`ctrl+home` 定位开头；`type` 落在光标处 | 旧标记消失；HEAD 在开头 |
| 138 | 自己拉起记事本再复用 | `uia.launch` 的归属语义：本来没开就 `reused:false` 拉起（pid 记进 `_launched`），第二次调用 `reused:true`；收尾只关自己拉起的，用户开着的窗口一律不动 | 首次 `reused:false`、第二次 `reused:true`；写入 34 字后能找到 Document 控件；跑完桌面不留记事本 |
| 26 | 跨办公包 | 同一进程先后驱动 Word 与 PowerPoint（各自独立 ROT 附着），互不干扰 | docx/pptx 与两份 pdf 全部存在；正文与 PPT 文字都读得回 |

浏览器（20 条；**必须在 Medium 会话跑**，Low 下浏览器进程起得来但页面是死的）：

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 28 | 表单闭环 | `fill`/`select`/`click` 用 **CSS 选择器**定位（不依赖快照 ref 编号）；`click` 走真实鼠标事件；`text` 的 `contains` 当断言用；`navigate` 认本机相对路径 | 正文出现「HTA 28 / us」；`eval` 能数出页面里的 input |
| 29 | 多标签 | `new_page`/`switch_page`/`close_page` 的会话重连；按 **URL** 认页面（`/json/list` 会把最新开的排前面，按 index 会挑错）；切页后 `text`/`eval` 跟着换上下文 | 三个 `text` 分别命中第二页 / 登录页 / 第二页；关页后 `pages` 只剩 1 |
| 45 | eval 改 DOM 再断言 | `eval` 返回值与副作用；改完的 DOM 能被 `text` 看到 | 正文出现注入的标记文本 |
| 46 | 文件上传 | `upload` 的 ref 指向文件输入控件；页面 `files[0].name` 回读 | 页面回显 upload-sample.txt |
| 53 | 状态与标签页 | `status` 报当前页与连接方式；`new_page`/`switch_page`/`close_page` 全按 URL 片段认页 | 切页后正文跟着换；`pages` 数量正确 |
| 55 | 本地文件下载 | `file://` 页面上的链接走本地复制兜底（不必起 http 服务）；`limit` 截断并回 `truncated` | 落盘字节数等于 `limit` |
| 64 | 附着已开的浏览器 | `attach{endpoint}` 连外部实例（launch 之后再 attach 会关掉自己那个）；`status`/`pages` 认 `debugPort` | 6 op 全过；页面正文命中标记文本 |
| 78 | 表单三件套 | `fill` 的参数是 **text**（不是 value，value 也认）；`select` 用 option 的 value；`click` 点按钮后页面脚本回写结果 | 回显「张三 / sh / 同意」 |
| 79 | eval 等异步渲染 | `eval` 里的 `async/await` 走 CDP `awaitPromise`，可以轮询等元素出现，不必 sleep 固定秒数 | 等到 `READY-79` 并返回 |
| 106 | 正文截断上限 | `text{max:300}` 只取前 300 字，不把整页塞进上下文 | 长度 ≤ 300；命中标记词 |
| 107 | 两个下拉 + 文本域 + 按钮 | `select` 两次（不同 select）、`fill` 文本域、`click` 后页面脚本回写、`eval` 返回对象 | 回显里三个值都对 |
| 108 | 关当前页 | `close_page` 缺省关当前活动页；关完 `pages` 只剩 1 | 页数从 2 变 1 |
| 109 | 直接 URL 下载 | 只给绝对 `url` 时**完全绕过浏览器**（扩展会劫持下载），由适配器用 HttpClient 取 | 落盘字节数等于 `limit`；`how=http` |
| 110 | 同 URL 二次导航 | `navigate` 到同一地址会真的重新加载（页面脚本从头跑） | 页面计数器回到 0 |
| 124 | eval 返回数组与对象 | 返回值经 CDP 序列化仍是 JSON 结构（数组/对象直接用） | links 长度 5；meta 三字段可读 |
| 125 | 表单校验失败路径 | 原生 `required` 拦住提交（submit 事件不触发，`invalid` 事件触发）；填值后再提交成功 | 先提示「请填写姓名」，后「提交成功：张三」 |
| 126 | 三标签往返切换 | 按 URL 片段定位页（`/json/list` 按最近活跃排序，index 不可靠） | 每次切换后 text 命中各自标记 |
| 127 | 完整下载（limit 0） | `limit` 缺省/0 都是全量；小文件仍要走完落盘判定 | 字节数 = 262 144；truncated=false |
| 131 | eval 里写 cookie/storage | `eval` 在页面上下文执行，能落 cookie 与 localStorage 并读回 | cookie 含 hta=131；ls=v131 |
| 132 | select 按 value 选中 | 设值后 dispatch `change`，页面监听器能收到 | 回显「选中：上海（sh）」 |
## 1.2 Photoshop（`ps`）二十条（2026-12-13 加）

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 32 | 海报合成 | COM 通道建文档 + JSX 通道画字；`fill` 选区/`canvas` 扩画布与 `place` 置入能串起来 | 360×260 文档；两层以上；PNG 落盘且非空 |
| 33 | 调色并另存 | `adjust` 走 ActionManager（PS 22.1 没有 `layer.adjust*` 的 ExtendScript 入口）；`save` 与 `export` 是两条通道 | PSD + PNG 双落盘；调色不报错 |
| 34 | 往返闭环 | 建 → 改 → 存 → 关 → 再开会读；`close` 不带 `save` 时丢弃改动 | 重开后图层数与文字内容不变；PSD 字节数 > 0 |
| 47 | 选区与羽化 | `selection.action=rect` + `feather` 半径 + `fill target=selection` 的先后关系 | 选区填充后 PNG 落盘且非空 |
| 48 | 旋转与编组 | `transform.action=rotate` 的角度；`layer.opacity`；`group` 合并图层 | 图层组存在、opacity 读回 90 |
| 49 | 置入选区缩放 | `place` 的 `width`/`x`/`y` 与 `canvas` 改画布尺寸的先后顺序 | 文档 520×400；置入层存在 |
| 50 | 图像翻转与调色后另存 | `image.action=flip`、`adjust` 的 desaturate/brightness 组合；`save` 与 `export` 分开 | PSD + PNG 双落盘 |
| 51 | eval 改图层名 | `eval` 里拿 JSX 的 `app.activeDocument.layers[0]` 改 `name`；改完 `layer` 按名字定位 | 图层名读回 `via-eval` |
| 72 | 选区修饰链 | `selection` 的 rect/feather → fill → expand → fill → invert → none 顺序语义；**反选后不立刻 fill**（空选区会让 PS 弹「未选择任何像素」模态框） | PSD + PNG 双落盘；全链 11 op 不中断 |
| 80 | 导出 JPG 质量 | `export` 的 `format`/`quality` 落到 SaveAs JPEG 的质量参数上；同一文档导两档质量 | 两张 JPG + 一个 PSD 都落盘 |
| 82 | 图层顺序与可见性 | `layer{move,direction:"top"}` 把底层提到顶；`layer{visible:false}` 后 `layers` 读回 visible | PSD + PNG 落盘；三层顺序可读 |
| 111 | 存 PSD 再重开 | `save{saveas}` 写出的 PSD 能被 `open` 读回；换文档后 `layers`/`export` 指向新文档 | 重开后图层在；导出 PNG 落盘 |
| 112 | 改名 / 隐藏 / 不透明度 | `layer{action:rename/visible/opacity}` 按**图层名**定位，不靠活动层 | `layers` 里名字与 visible/opacity 对得上 |
| 113 | 裁剪画布 | `canvas{crop}` 的 x/y/width/height 是从左上角切的像素矩形 | 导出图为 300×200 |
| 114 | 复制文档再改副本 | `canvas{duplicate}` 复制整份文档；后续编辑落在副本上 | `info.documents=2`；导出成功 |
| 115 | 椭圆选区填色 | `selection{ellipse}` + `fill{target:"selection"}`；`fill` 缺省就是按选区 | 导出图中间有椭圆色块 |
| 116 | 按百分比缩放图层 | `transform{action:"resize",percent}` 与 `width/height`（目标像素）语义不同 | 缩放后 bounds 变大 |
| 117 | 置入 PNG 再平移 | `place` 的 width 等比缩放、x/y 定位；`transform{translate}` 是像素位移 | 图层 `logo-117` 存在；导出落盘 |
| 118 | 带样式文字再改写 | `text` 的 font/size/color/align 组合；`text{action:"set"}` 按图层名改写不新建 | 图层仍在；`layers` 读回 |
| 119 | 色相 + 色调分离 | `adjust` 的 hue（三参数）与 posterize（levels）；活动层是文字层时自动落到像素层（回写 `adjustedLayer`），`eval` 用 `colorSamplers` 采底色做断言 | JPG 落盘；底色与 #2288cc 距离 ≥ 40 |

二十条都不做像素级比对（Photoshop 的合成结果受版本、字体、GPU 影响），只验「文档结构 + 文件真存在且非空」。

每条任务的第一行是注释，写着验收标准与考察点；任务文件是普通能力包脚本，和用户手写的一样，参数全用示例级写法（中文标题、`"A1:C8"` 这种区域串）。

## 1.1 宏（`exec.script`）两条（2026-12-12 加）

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 30 | Excel 管道宏 | 一条调用内 6 步；`${src.rows}` 整串占位要保留数组与数字类型（`[object]` 会写成字符串）；`id` 变量跨步引用 | A6:C9 读回与 A1:C4 原数据一致；文件落盘 |
| 31 | Word→Excel 宏 | 跨应用：`word.read` 的 `text` 直接进 `excel.write`；嵌套 args 里的中文不转义 | Excel A1 等于 Word 正文；两份文件都落盘 |

## 1.3 跨应用编排（`exec.script` 脚本与配方）五条（2026-12-13 加）

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 133 | Excel 汇总 → Word 报告 | `exec.script` 把 `excel.read` 的行用 `${data.rows[0][0]}` 插进 `word.write`；`apps` 白名单只声明真用到的两个包；产物一个脚本全出 | docx 里有表格里的数字；两个文件都落盘 |
| 134 | Excel → 剪贴板 → Word 桥 | 三段式串联里 `clipboard.write` 也只出现在 `apps` 里；中间结果不靠外部文件 | 剪贴板与 docx 正文都是同一句汇总 |
| 135 | 网页抓文本 → Word | `browser.eval`（参数名是 `expression`，destructive 档，要 `--allow-destructive`）+ `word.save`；`file://` 本地页当数据源 | docx 含页面里的标题文字 |
| 136 | Excel 汇总 → PPT 两页 → PDF | `ppt.export` / `ps.export` 的导出参数叫 **`out`**（`word.export` 才叫 `path`）；多页 `fill` 按页号落内容 | pptx 两页都有插值；PDF 非空 |
| 137 | PS 出图 → Word 引用 | `ps.new/fill/text/export` 出 PNG 后 `word.write` 用 `${png.bytes}` 报字节数；PS 侧导出参数同样是 `out` | PNG 与 docx 都落盘，正文带字节数 |

五条都在 `examples/scripts/` 有对照脚本（`quarterly-report.json`、`clipboard-bridge.json`、`web-to-doc.json`），基准与示例共用同一套写法。

## 1.4 Excel 加宽（`examples\bench-excel`，32 条，2026-12-14 加）

独立的一套，**不进上面那 138 条**：改 Excel 包时只跑它（约 32 秒），不用等整轮 4~5 分钟。运行器是
`scripts\bench-excel.ps1`（包装 `bench.ps1 -Dir examples\bench-excel -Out artifacts\bench-excel`）：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench-excel.ps1        # 全部 32 条
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench-excel.ps1 21,26  # 只跑指定几条
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench-excel.ps1 -Out artifacts\bench-x   # 换个产物目录
```

| # | 任务 | 考察点 | 验收 |
|---|---|---|---|
| 21 | 跨工作簿汇总 | 两次 `excel.open` 切活动簿；外部引用公式**必须带单引号** `=SUM('[21-detail.xlsx]Sheet1'!B2:B6)`——不加引号的 `[书.xlsx]Sheet1!` 写法 Excel 报 `0x800A03EC`；`calc` 之后 `expect cell equals` 才读得到值 | 汇总 B2 == 840；两个 xlsx 与 PDF 都落盘 |
| 22 | 透视表 + `excel.com` | `rows`/`cols`/`values` 都是逗号分隔字符串、`agg` 单个值；`com` 的 `{"get":"Item","args":[1]}` 形状读 `PivotTables`/`DataFields` 数量 | 读回区域里有 `["华东",1000]` 这一行（华东 Q1 求和）；透视表与值字段数量读得到。**不按 H3/I3 固定单元格断言**：紧凑布局上方会多一行「求和项:金额」 |
| 23 | 写入尺寸守卫（负向） | 任务根上写 `"expectError":"尺寸必须一致"`：本该报错却成功也算 FAIL（`bench.ps1` 新增 `Get-TaskExpectError`）；同请求后续 op 仍会跑 | 2x2 区域喂 3x2 的值被拒，`info` 照常返回 |
| 24 | 公式错误值 | `=` 开头才当公式；`calc` 之前 `Value2` 是公式文本；错误值不被吞成空；COM 读回来的错误码（`-2146826281`）译回 Excel 文字 | A1 含 `#DIV/0`、A2 含 `#N/A`、A3 == 2 |
| 25 | 打印设置 + Excel 导 PDF | `print` 的 `orientation`/`paper`/`fit_to_width`/`print_area`/`title_rows`/`center` 组合是否真被接受；`export_pdf engine=auto`（这台机器没有能静默出 PDF 的打印机，`engine=excel` 会弹「打印机设置」把 COM 卡死；原生按表导出在有静默打印机的机器上手工验） | xlsx 与 47 KB 的 PDF 都落盘 |
| 26 | 工作表全生命周期 | `sheet` 的 `add`/`rename`/`select`/`delete`/`list`；**`select`/`delete` 的目标表写 `sheet` 或 `name` 都行**（适配器新增 `SheetTarget`，之前只认 `sheet`，写 `name` 会静默操作活动表）；删表时 `DisplayAlerts` 已压 0，不弹确认框 | 最终只剩 `Sheet1` 与「报表」，且 `报表!A1 == 交付` |
| 27 | 图表 + `com` 读回 | `chart` 的 `type`/`at`/`title`/`width`/`height` 是否真落到 `ChartObject`；`com` 的 `["ActiveSheet","ChartObjects","Count"]` 与 `[...,{"get":"Item","args":[1]},"Chart","HasTitle"]` 两条链 | 图表对象 1 个、`HasTitle` 为真；xlsx 与 PDF 都落盘 |
| 28 | 样式全家桶 | `format`（`bold`/`size`/`color`/`bg`/`align`/`number_format`/`wrap`）、`condformat`（`rule greater`+`fill`）、`comment`、`hyperlink`、`validation`（`type list`+`source`）、`width`（`autofit`）一次性叠加；`export_pdf engine=auto` | A2 == 华东；14 个 op 全部 ok，样式写坏通常在读回时先炸 |
| 29 | 排序 + 去重 + 筛选 | 先去重（`keys:"姓名"`）后排序（`by:"分数", desc`），再筛选（`field` 是 1 基列号，`criteria ">60"`）——顺序反了结果不同 | 去重后 5 行、筛选后 3 行，分数列递减 |
| 30 | 合并单元格 + 名称 + 图片 | `merge` 前只往左上角写、写满整片会被尺寸守卫拒；`name` 的 `refers_to` 要带表名；`picture` 用相对 PNG | 合并区 A1:C1、名称 `数据区` 存在、64×64 图片落位 |
| 31 | 另存覆盖守卫（负向） | `save` 到已存在路径且没 `overwrite` → 「目标已存在：…（要覆盖请加 `"overwrite": true`）」 | 第二次 `save` 被拒，第一次的 xlsx 内容不变 |
| 32 | 200 行批量写入 | 一次 `write` 200 行（`A1:C201`）；`freeze`/`width`/`read` 在大区域上仍成立 | `C201 == 2000`；xlsx 与 PDF 都落盘 |
| 33 | 批注 + 数据有效性联动 | `validation action=add` 加下拉与输入提示、`action=read` 读回 `has/type/formula1/in_cell_dropdown`、`action=delete` 清掉；`comment` 的 `add/read/delete` 与中文正文往返 | `has` 先 true 后 false；两个批注读回的文字与写进去的一字不差 |
| 34 | 带网络标记的工作簿原地编辑 | `34-excel-motw.pre.ps1` 先复制 `src\Hta.Excel\blank.xlsx` 并写 `Zone.Identifier`（ZoneId=3）；`excel.open unblock=true` 去掉标记后正常打开，返回 `unblocked:true`；之后 write/save/export 都成功 | 不 unblock 时 Excel 进受保护视图（COM 里没有这份簿）；unblock 后写读存全通 |
| 35 | 表格对象（ListObject） | `excel.com` 的 `call` 支持位置参数：`ListObjects.Add(1, "A1:C5", false, 1)` 直接用字符串区域引用建表，不必先拿 COM 对象；再用 `ListObjects.Count` / `Item(1).Range.Address` / `Item(1).ListColumns.Count` / `HeaderRowRange.Cells(1,1).Value2` 读回结构 | 表数 1、地址 `$A$1:$C$5`、3 列、表头「地区」 |
| 36 | 保护工作表往返 | `com` 调 `Protect("pw123")` / `Unprotect("pw123")`；`ProtectContents` 先 true 后 false；保护期间不试写（写受保护表会抛 `0x800A03EC`，负向另开任务） | 两次读回都对，取消保护后写读照常 |
| 37 | 结构自省（已用区域/末行） | 陌生工作簿先问三件事：`UsedRange.Rows.Count`、`Cells(1048576,1).End(-4162).Row`、`Cells(1,1).Value2`。**`Cells` 只传一个参数会变成 A1**，`End(xlUp)` 出来就是 1 | 行数 8、末行 8、末格 70、表头「序号」 |
| 38 | 冻结窗格读回 | `freeze` 的返回值只是适配器说法；再用 `com` 读 `ActiveWindow.FreezePanes` / `SplitRow` / `SplitColumn` 证明真冻在窗口上。B2 → 行列都 1；换 A2 后 `SplitColumn` 回 0、`SplitRow` 仍 1 | 三处读回都对；xlsx 落盘 |
| 39 | 指定区域重算 | `calc range` 只算该区域并直接回 `scope=range` 与结果；不带 range 时 `scope=book`。写进去的是公式（`com` 读 `Range("C2").Formula`），`read` 回的是算完的值（写入即自动重算） | C4=11、C2=3；PDF 落盘 |
| 40 | `com` 拒绝名单（负向） | 根上 `expectError:"excel.com 不允许"`；`call Quit` 在调 COM 前就被拒，同一请求后面的 `read`/`save` 照常执行 | 按预期失败；A1 仍读到 ok、xlsx 落盘 |
| 41 | 隐藏工作表 | `sheet` 只管增删改选，隐藏要走 `com` 的 `Visible`（0=隐藏、-1=显示）；隐藏后 `Worksheets.Count` 不变，活动表仍是原来那张 | `Visible` 0→-1 双向读回；2 张表、Sheet1 数据仍在 |
| 42 | 页眉页脚 | `com` 的 `set` 作用在最后一个 `get` 上：`ActiveSheet.PageSetup` 之后 set `CenterFooter`/`LeftHeader`；`&P`/`&N` 是 Excel 的页码占位符，读回原样保存 | 两处读回文字一致；PDF 落盘 |
| 43 | 条件格式读回 | `condformat` 返回 `count` 只是适配器说法；再用 `com` 读 `Range("B2").FormatConditions.Count` 与 `Item(1).Type`（1=xlCellValue）；`clear:true` 后条数归零 | 条数 1→0、Type=1；B4 数值 380 仍在 |
| 44 | 表格汇总行 | `ListObjects.Add` 建表后 set `ShowTotals=true`，`TotalsRowRange.Address` 应是第 7 行 `$A$7:$C$7`；关掉后 `Range.Address` 回到 `$A$1:$C$6` | 两处地址都对；xlsx 落盘 |
| 45 | 图表数据标签 | `chart` 自己的 `dataLabels` 只在创建时管；用 `com` 打开 `SeriesCollection(1).HasDataLabels` 后读回 true，`ChartObjects.Count` 仍是 1 | 标签 true；xlsx 与 PDF 落盘 |
| 46 | 保护工作簿结构 | `Workbook.Protect("pw123", true)`（第二参 Structure）→ `ProtectStructure=true`；`Unprotect` 后回到 false，再新增工作表、写读都成功——保护不等于锁死 | 保护前后读回、解锁后新增表与写读全通 |
| 47 | 按表头排序往返回读 | `sort` 的 `by` 直接给表头文字（`金额`），`desc:true/false` 都支持；表头不动，「首行是谁」用 `read A2:C2` 读回验证 | 降序首行 1500、升序首行 600；xlsx 落盘 |
| 48 | 命名区域 + `=SUM(名字)` | `name` 定义「销售额」指向 `=明细!$C$2:$C$8`，再直接写 `=SUM(销售额)`——名字公式与区域引用等价；`calc` 后读值 | 合计 6700 |
| 49 | 打印设置回读 | `print` 的 `print_area`/`title_rows`/`orientation:"landscape"`/`center` 是否真落到 `PageSetup`；**PageSetup 的属性只能用 `get` 读**（`call` 取 `PrintTitleRows` 报 `0x800A03EC`） | PrintArea `$A$1:$C$8`、PrintTitleRows `$1:$1`、Orientation 2、CenterHorizontally true |
| 50 | 自动筛选往返 | `filter` 的 `field` 是 1 基列号、`criteria` 精确匹配；`ActiveSheet.FilterMode` 先 true 后 false；`visible` 含表头 | 可见 4 行（3 条数据）、清筛选后 FilterMode=false |
| 51 | 跨表汇总 | 明细表列求和：`=SUM(数据!C2:C8)`（中文表名不加引号也能解析）；`sheet add` 后新表成活动表，`read` 要显式给 `sheet` | A2 == 6700、汇总表读回「合计」 |
| 52 | 定义名称的列出与删除 | `name` 的 `action` 三值：`list` 遍历 `Names` 并跳过 `_FilterDatabase` 这类隐藏名、`delete` 按名字精确删；以前 `action` 是摆设（只认 define），这轮补上 | list 2 → 删一个 → 1；xlsx 落盘 |

写作教训（按条补，遇到新的坑继续加）：

- `expect` 认 `file_exists`、`cell`（`equals`/`matches`）、`data_contains`、`data_matches`（对整段 `data` 序列化后做包含/正则，2026-12-14 补进文档）；其它形式会被判 `skipped: 无法识别的 expect 形式` 且**不算失败**——别拿 `{"text":…}` 当断言。
- 负向任务（就是要报错的）必须在根上写 `expectError`；否则要么永远红、要么被人删掉。`bench.ps1` 的判定：报错命中片段 → PASS 并备注「按预期失败：…」；本该失败却成功 → FAIL「预期失败（含「X」），实际成功了」。
- **别给 `export_pdf` 传 `engine=excel` 跑无人值守的批**：默认打印机是 `Microsoft Print to PDF`（端口 `PORTPROMPT:`）时 Excel 会弹「打印机设置」模态框，整条任务挂到超时；基准统一用 `engine=auto`（LibreOffice）。
- `expect` 的 `data_contains` 是**字面包含**、不解释正则；要匹配 `\s` 这类模式必须写 `data_matches`（写反了报「输出里没有「…」」，看着像数据不对，其实是断言选错）。`export_pdf` 的 `path` 是必填参数，漏了报「缺少参数 path」。
- **错误值不是字符串**：`Range.Value2` 对 `#DIV/0!` 回的是 HRESULT 数字 `-2146826281`，直接进 JSON 等于没读。`ExcelErrors`（`src\Hta.Core\ExcelErrors.cs`）在 `read`/`calc`/`expect cell` 三处统一译回 `#DIV/0!`、`#N/A` 等 8 个标准值；断言照 Excel 显示的文字写。
- **清产物按正文里的 `artifacts\<目录>\` 前缀**：`bench.ps1` 现在按任务正文里出现过的 `artifacts\<目录>\` 逐个清同名前缀，否则上一次留下的工作簿会让这一轮报「此名称已被使用」「区域无效：A1:C7」——只有重复跑才会出现。

- **`name` 的 `action` 以前是摆设**：`DefineName` 根本不看 `action`，`list`/`delete` 明写在 `pack.json` 里却从没实现（2026-12-14 补上，`NameOp`）。`list` 会把 Excel 自己维护的 `_FilterDatabase` 一起列出来，适配器跳过 `_` 开头的名字。
- **打开工作簿后活动表是最后一张**，不是第一张。读 `PageSetup`/`FilterMode` 这类「活动表」属性前先 `excel.sheet {action:"select"}`，否则读到的是「汇总」页的设置。
- **`excel.com` 读到 null 会报错**（如未设 `PrintArea` 时读它：`路径断在 …：返回了 null`）。这是设计，空值不要用 `com` 断言，改用「先设再读」。
## 1.5 每包加宽（`examples\bench-wide`，30 条，2026-12-14 加）

同样独立：**不进 138 条那套**，也不和 Excel 那 32 条混（Excel 改得多，单独一套跑得快）。
一套 30 条覆盖 Word / PPT / 剪贴板 / UIA / 浏览器各 6 条，整轮 **约 30 秒**：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench-wide.ps1          # 全部 30 条
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench-wide.ps1 301,306  # 只跑指定几条
```

| 组 | 编号 | 考察点 |
|---|---|---|
| Word | 301–306 | 全量替换（`ALPHA`→`BETA` 5 处、find 变 `found:false`）；大小写敏感 + 中英标点 + emoji；打开不存在的文件（负向）；12 段累积写入与 `info.words`；`save` + 带 `path` 另存；`export` 不带扩展名自动补 `.pdf`；`replace` 未命中返回 `replaced:false` |
| PPT | 311–316 | 内置空白稿自带 1 页，追加后总页数 = 1+N；三种版式 `title`/`blank`/`title_content`；删中间页后页码重排；空白页 `fill` 走文本框（`via:"textbox"`，`applied` 仍为 `true`）；`export` 补扩展名 + 覆盖；删超范围页（负向）；emoji/全角往返 |
| 剪贴板 | 321–326 | 文本往返；制表符/换行/emoji；`format=formats` 列出格式；`wait=true timeout=400` 等不到变化（负向）；`format=xml` 不支持（负向）；1206 字长文本 |
| UIA | 331–336 | `uia.launch` 拉起记事本（`reused:false`）→ 输入 → 读回；`tree depth=2` 与 `find`；`keys ctrl+a` 后重输；`wait` 等不到控件超时（负向）；emoji 输入；`window` 的 `visible`/`hwnd` |
| 浏览器 | 341–346 | 本地页 `text` + `snapshot` + `click` 后读回；`fill`/`select` 后用 `eval` 读 DOM；多标签 `new_page`/`pages`/`switch_page`/`close_page`；`eval` 返回对象；点不存在的选择器（负向）；两个标签的正文互不串 |

写这套时定下的几条规矩（照抄能省一轮返工）：

- **断言**：这台机器上的 `expect` 除 `file_exists` / `cell` 外，还认 `data_contains`（子串，大小写不敏感）与 `data_matches`（正则）——
  它们比对的是这一步返回的 `data` 序列化后的 JSON 文本，所以断言里要写 `"replaced":true`、`"slides":4` 这种带引号的片段；
  `\uXXXX` 与 `\t` 之类转义会先还原再比（中文/emoji 直接写原字就行）。
- **负向任务**：根上写 `"expectError":"片段"`，命中算 PASS；在 `bench.ps1` 眼里「本来就该失败」和「真的坏了」是分开的。
- **`select`/`click` 的选择器**：`fill` 的 `ref` 可以是 `css:#id`（`fill`/`select` 都收 `selector`），`click` 也收 `selector`；
  点不到时报「页面上找不到 <选择器>」。
- **`pages` 的序号是 `/json/list` 的顺序**（最近激活的在前）：`new_page` 之后新页是 **1 号**，切回老页要用 **2**。
  `close_page` 现在会等目标真的从列表里消失（最多 1.5 秒）再返 `remaining`，紧接着的 `pages` 不会再多数一张。
- **`.pre.ps1` 必须存成 UTF-8 带 BOM**：`bench.ps1` 用 `powershell -File` 跑钩子，PS 5.1 没 BOM 就按 GBK 读，中文全变乱码，
  页面里的标记自然读不到。任务 JSON 反过来要**不带 BOM**（首行是 `//` 注释）。
- **浏览器任务**各用独立 `profile`（`artifacts\tmp\browser-profile-<编号>`），结尾 `browser.close`；UIA 任务靠运行器自带的
  `Reset-Notepad` 清场，不需要钩子。
## 2 怎么跑

```powershell
# 1) 打包（改了 src 的包代码就必须重跑；bench 只加载这里的包）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\pack.ps1

# 2) 指到打包输出
$env:HTA_APPS = (Resolve-Path 'src\Hta.Cli\bin\Debug\net10.0-windows\apps').Path

# 3) 跑全部（或 -Only 03）
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench.ps1 -Only 03
```

要点：

- **必须 Medium**。Low 完整性下 Office 起不来、UIA 拿不到窗口，脚本一开跑就会打印黄字警告（8、23、24 三条走剪贴板的全在沙箱里跑得通）。
- **常驻守护进程（默认开）**：整个基准跑在一个 `hta serve --http --port 9325` 里，任务直接 `POST /rpc` 交给它执行（`scripts\bench.ps1` 里的 `Invoke-RunDirect`，协议与 `hta run --via-http` 完全一致：头 `X-HTA-Token`、体 `{command:"run",token,ops,opts}`）；加 `-NoDirect` 就退回每条起一个 `hta run --via-http` 客户端。每条 `hta run` 单起进程要 1.5–2 秒（.NET 启动 + 加载包），26 条就是 40 多秒白等；守护进程把这份开销摊到一次，Excel/Word/PPT 的 COM 连接也一直热着。走 HTTP 不走命名管道，是因为沙箱里的进程连不上管道、但都能连 127.0.0.1。已经在跑的守护进程会被复用（跑完不停它），自己起的跑完会关掉。**基准不预热**（不带 `hta serve --prewarm`）：一预热就会在按下回车后把 Excel/Word/PowerPoint 全启动一遍，后面还未必用得上；不预热时每个组的第一条任务多花 1–2 秒冷启动，整轮下来更省内存、也不会让人以为"怎么什么都没干桌面就多出三个窗口"。`-NoServe` 回到每条任务单起进程，`-Port` 换端口。
- **耗时的两种口径**：`latest.json` 的 `wallMs`（以及 summary 里的"实际耗时"）是**从脚本开始到全部任务跑完的墙上时间**，包含起守护进程、分组清场、最后收尾——这才是"按回车到看到结果"的时长；`totalMs` 与表格里每条任务的 ms 只是各任务自己花掉的时间，加起来会明显小于实际耗时，不能当计时器用。跑完会多打一行把差额拆开：起守护进程 / 钩子 / 重置 Office / 收尾 / 逐条准备 / 其它——「逐条准备」是清旧产物、关本条任务的文档、核对产物有没有跑偏的总和（钩子与重置也发生在这一段里），最后「其它」是没归进别的类的零碎时间。
- **三条让墙钟时间下来的改动**（2026-12-11 晚，65.2 秒 → 待实测）：①基准直接调 `hta.exe`，不再走 `scripts\hta.cmd` —— 那个 cmd 包装器每次都要 `xcopy` 一遍二进制（约 0.3–0.5 秒），27 条就是十几秒；包装器本来做的三件事（设 `HTA_HOME`/`DOTNET_*`、复制到 `%LOCALAPPDATA%\hta\bin` 规避 Low 标签、只在字节一致时才用复制件）改由脚本里的 `Resolve-HtaExe` 一次做完。②钩子在基准进程里直接 `& <钩子>` 跑，不再每个钩子起一个 PowerShell（5 个钩子省 2–3 秒；钩子脚本里别调 `exit`）。③探测守护进程先 `TcpClient` 探端口，通了才起 `hta ping` —— 客户端连不上时要等 2–3 秒才报错，实测每次跑基准白等 2.5 秒。④任务不再经 `hta run` 客户端，基准自己 POST 给守护进程（27 条省约 8 秒）；⑤`Close-TaskDocuments` 只探这条任务声明用到的应用（每次都 `GetActiveObject` + 读属性是跨进程调用，三个应用全探一遍约 0.3 秒/条）。注意：用 `edit` 改这个脚本会丢 BOM，改完必须补回（`[IO.File]::WriteAllText($p,[IO.File]::ReadAllText($p,[Text.Encoding]::UTF8),(New-Object Text.UTF8Encoding($true)))`），否则 PowerShell 5.1 按 GBK 解析、满屏 `Unexpected token`。
      - **按应用分组跑（默认开）**：同一批应用的任务连着跑，Office 进程只起一次。分组的键是这条任务用到的应用集合（从 ops 的 `app.op` 前缀算，比如 `excel`、`clipboard+excel`、`ppt+word`），跨组时才重置——下一组用不到的 Office 应用被优雅 `Quit` 再强杀，用得到的留着复用。想回到"每条任务前都清空 Office"的老行为，加 `-NoGroup`。
- **浏览器组（28/29/45/46/53/55/64/78/79 九条）**：浏览器只能在 Medium 下真跑（Low 下进程起得来但页面是死的）。每条任务用自己的 `--user-data-dir`（`artifacts\tmp\browser-profile-<编号>`），组前组后 `Reset-Browser` 只杀命令行里带 `browser-profile-` 前缀的 `msedge.exe`/`chrome.exe`，不碰用户自己开的浏览器。`switch_page`/`close_page` 一律按 URL 认页面——`/json/list` 会把最新开的排前面，按 index 认会切错页。64 号特殊：它要连的是**外部**实例，所以由自己的 `.pre.ps1` 用独立 profile（`browser-profile-64c`）起一个 headless Edge 并暴露 9338，跑完 `.post.ps1` 按命令行里的 profile 名杀干净。
- **分组之后的隔离**：①每条任务跑完只关掉它自己的文档（Excel Workbook / Word Document / PPT Presentation），实例留着——这样"没先 `open` 就写"的下一条会当场失败，而不是把数据写进上一条的工作簿；②Word/PPT 关完文档后如果一份不剩，会把该应用整个重置（剩 0 个文档的 PowerPoint 会掉出 ROT，下一条 `ppt.open` 报「检测到 PowerPoint 已在运行，但它没有登记进 ROT」）；③开跑前删掉它自己编号的旧产物、杀掉标题以它编号开头的窗口、清掉记事本的会话恢复状态（见下条）；④跑完核对 `<Out>` 下 `NN-*` 的修改时间，发现别的编号的文件被动过就在备注里写「串任务：…」并把该条算作失败。
- **重置不会把后面的任务带坏**：分组要杀 Office 时，守护进程手里的 COM 对象就成了"死对象"（Excel 抛 `COM object that has been separated…`，Word/PPT 抛 `0x800706BA RPC 服务器不可用`）。三个适配器现在都认这类错误：丢掉缓存的 RCW、重新附着一次（没有就拉起），再重跑那条 op，所以一次重置只影响正在跑的那条。这也是真实使用中"用户中途手滑关掉 Excel/Word"该有的行为，`src/Hta.Core/ComErrors.cs` 的 `IsStale` 同时认 `InvalidComObjectException` 与 `CO_E_OBJNOTCONNECTED`。
- `--allow-write` 必需（基准要落盘），`--allow-destructive` 用于删除旧产物。
- 需要前置/善后动作的任务可以放同名钩子：`09-uia-notepad.pre.ps1` / `.post.ps1`（先开记事本、跑完兜底关掉）。09 的关窗特意不放在任务里：文本未保存时 `alt+f4` 会弹「是否保存」，`verify=closed` 等 3 秒必然失败。

- **任务编号必须按整串数字取**：清场函数 `Close-TaskDocuments` 与杀窗口都用 `<编号>-` 前缀匹配，而早期取编号写的是 `BaseName.Substring(0, 2)`——120/121 号任务于是按 `12-` 匹配，永远配不上 `120-new.docx`，那两份 Word 文档一直开着，跑到五十几号时还挂在桌面上（2026-12-13 修成 `[regex]::Match($BaseName, '^\d+')`，两处 `'^\d\d-'` 也改成 `'^\d+-'`）。
- **记事本会「继续上次会话」**：Windows 11 记事本默认恢复上次未保存的内容。基准里 103 号写「旧页内容-103」再强杀记事本，下一条 UIA 任务启动记事本时那段文字又被恢复出来，看着像「103 的页面开了好多遍」。`Reset-Notepad` 现在除了杀进程，还删 `%LOCALAPPDATA%\Packages\Microsoft.WindowsNotepad_8wekyb3d8bbwe\LocalState\{TabState,WindowState}\*.bin|*.tmp`；每条 UIA 任务前后都调一次（$null = Reset-Notepad，不接住返回值会在输出里多一行 0）。

## 3 当前结果

2026-12-14 01:41（Medium，新套件 `examples\bench-wide` 满 30 条）**30/30**、29.5 秒（任务累计 21.0 秒）、13 074 token：
浏览器 6 条 7.4 秒、剪贴板 6 条 0.7 秒、PPT 6 条 5.4 秒、UIA 6 条 4.2 秒、Word 6 条 5.5 秒（最慢 311 版式 3 521 ms）。
这一套把「每包再加深」补上（Word/PPT/剪贴板/UIA/浏览器各 6 条，见 §1.5），顺带补了三处能力与一个坑：
①`expect` 除 `file_exists`/`cell` 外新增 `data_contains`/`data_matches`，比的是这一步 `data` 的 JSON 文本，
并先还原 `\uXXXX`/`\t` 等转义——之前断言里写真实制表符永远匹配不上（302 号因此首跑红）；
②`bench.ps1` 现在会把 op 级 `expect` 的 `fail:` 判成任务失败（以前只看 `ok`，断言红了也报 PASS）；
③PPT `fill` 在空白版式上新建文本框时 `applied` 仍为 `true` 并带 `via:"textbox"`（原来返回 false，像是没写进去）；
④`browser.close_page` 等目标真的从 `/json/list` 消失再返 `remaining`——`Target.closeTarget` 是异步的，
紧接着 `pages` 会多数一张（343 号首跑就是这么红的）。单元测试 257 项全绿。
2026-12-15 01:42（Medium，三基线评测与脚本 BOM 修复之后跑 `scripts\verify-all.ps1` 全流程）**7/7 关全绿**、354.8 秒；其中基准 **138/138**、308.2 秒（任务累计 173.7 秒）、90 392 token；292 项测试全绿。
2026-12-14 22:00（Medium，`scripts\verify-all.ps1` 全流程）**7/7 关全绿**、341.8 秒；其中基准 **138/138**、294.5 秒（任务累计 161.5 秒）、90 374 token，
PS 组 20 条全绿（111/112 各约 3.0 秒）、60/71/96 三条 PPT 另存全绿。
这一轮先修掉了「上一轮收尾弹出 PS 保存确认框、把下一轮 PS 组整个卡死」：`PhotoshopAdapter.DisposeAsync`
不再直接 `Quit`，改用 `DoJavaScript` 关掉全部文档（`SaveOptions.DONOTSAVECHANGES`）再退；
`bench.ps1` 另加 `Reset-StalePs`，开工前按进程清掉残留实例（模态框状态下连 `GetActiveObject` 都不返回）。
单测随之到 **287 项**（提交 `218ca9f`、`3f18d58`）。
2026-12-14 21:29（Medium，修完 ppt.save 的另存为与批跑器 PS 清场之后复跑全量）**138/138**、331.0 秒（任务累计 173.2 秒，钩子 113.2 秒）、90 388 token。
三条 PPT 另存（60/71/96）都转绿；PS 组 20 条全绿（111/112 各 3.3 秒、137 PS 出图→Word 24.3 秒）。
上一轮 PS 的模态框卡死整轮：137 留下未保存文档，跨组重置时 `Quit` 弹出「要在退出之前存储…吗?」，
COM 通道随即堵死（111/112 各超 300 秒）。批跑器改成 ps 单独一支——先 `DoJavaScript` 按
`SaveOptions.DONOTSAVECHANGES` 关掉所有文档，再走强杀，不调 `Quit`。

2026-12-14 01:03（Medium，冷启动复跑 Excel 加宽套件，修「旧文件窗口反复弹」之后）**12/12**、14.6 秒（任务累计 10.7 秒）、6 720 token；
热机复跑 12/12、14.3 秒。这一轮先杀光 EXCEL、清掉恢复记录再跑，窗口时间线里没有前置任务的窗口，跑完 EXCEL 进程 0。
修的是两处会让旧工作簿"又弹出来"的地方：①`WaitForRot` 拿 ROT 实例时不看 pid（ROT 是全机器一张表，同时有两个 EXCEL 时
会附到先登记的那个），现在按 `Hwnd → GetWindowThreadProcessId` 核对；②`LaunchAndAttach` 用任务文件带起的簿被
`FindOpen` 当成"用户本来开着"，从不登记归属、收尾不关，现在 `IsFromOurLaunch` + `TrackOwned` 记进 `_openedBooks`。
另加 `CloseOwnBooksInOtherInstances` 兜底关掉第二个实例里的同名簿，`DiscardLaunch(proc?.Id, before)` 收掉本次新起的
所有 EXCEL。`bench.ps1` 新增 `Reset-OfficeRecovery`：按「路径里带 artifacts/bench」清 Excel/Word/PowerPoint 的
`Resiliency\DocumentRecovery` 与 `*.xlsb`/`*.asd`，用户自己的恢复记录不动。单元测试 254 项全绿。
2026-12-14 00:41（Medium，Excel 加宽套件扩到 **12 条**）**12/12**、23.2 秒（任务累计 7.6 秒）、6 723 token。
新增 27–32：图表 + excel.com 读回 ChartObjects、样式全家桶（format/condformat/width/freeze 四 op 连着改）、
排序+去重+筛选、合并+名称+图片、另存覆盖守卫（负向，expectError:"目标已存在"）、200 行批量写入。
2026-12-14 00:05（Medium，独立的 Excel 加宽套件 `scripts\bench-excel.ps1`）**6/6**、10.8 秒（任务累计 6.8 秒）、3 120 token。
新增：21 跨工作簿汇总 4 803 ms / 22 透视表 + `excel.com` 386 ms / 23 写入尺寸守卫 82 ms（按预期失败）/
24 公式错误值 146 ms / 25 打印设置 + 导 PDF 1 004 ms / 26 工作表全生命周期 247 ms。顺手修了三处：
①`bench.ps1` 认任务根上的 `expectError`（负向任务才判得出来，见 §1.4）；②Excel 的 `sheet` 真实现了 `list`
（pack 说明里早写了、适配器却没有，26 号一跑就报「action 只能是 add / rename / delete / select」）；
③`select`/`delete` 的目标表原来只认 `sheet`，写 `name` 会静默操作**活动表**——26 号第一版因此把「报表」删掉、
后面读不回来，新增 `SheetTarget` 让 `sheet`/`name` 等价。另记一条 Excel 脾气：跨工作簿外部引用必须写成
`=SUM('[21-detail.xlsx]Sheet1'!B2:B6)`，不加单引号的 `[书]表!区域` 一律报 `0x800A03EC`。

2026-12-13 23:22（Medium，全量 138 条，`uia.launch` 与每请求收尾落地之后）**138/138**、261.5 秒（任务累计 131.1 秒）、89 929 token。
这一轮加的是「谁拉起的谁关」：`uia.launch` 让 UIA 任务能从零开始（本来开着就 `reused:true` 复用、不关；
没开就自己拉起并记名单），`IAppAdapter.EndOfRun(bool)` 在**每个请求结束**时收掉本次拉起的窗口/文档——
守护进程里适配器常驻，原来的 `DisposeAsync` 只在 app-host 退出时跑一次，所以基准跑完桌面上会留下
2 个记事本、两份 Word 文档。顺带把 Office 的「只关本次打开的工作簿/文档」（用户的实例和文档不动）也挂上去。
中途踩的两个坑：①第一版 `Close(0)` 会让 Word 弹「保存对此文件所做的更改?」把请求挂死（用户报「卡在这里了」），
修法是关之前先 `Com.Set(_doc, "Saved", true)` 并把 `DisplayAlerts` 压到 0；②`exec.script` 内部用 `RunAsync` 跑每一步，于是第 1 步 `excel.open` 打开就被收尾关掉、第 2 步报「当前没有打开的工作簿」（首跑 131/138），
改成 `RunCoreAsync` + 引擎深度计数只认最外层。修完 138 条全过：138 号 775 ms、133 Excel→Word 4 136 ms、
134 剪贴板桥 3 618 ms、135 网页→Word 1 635 ms、136 Excel→PPT 2 587 ms、137 PS 出图→Word 4 229 ms；
跑完 `notepad` 进程数为 0，没有残留窗口。单元测试 250 项全绿。

2026-12-13 22:23（Medium，全量 137 条，清残余之后）**137/137**、255.1 秒（任务累计 138.9 秒）、89 498 token。
这一轮用的是修完编号与记事本状态的批跑器：120/121 的 Word 不再留着，103 的旧页内容不再被后面的 UIA 任务继承
（跑完桌面上没有残留的 Word 文档与记事本）。137 号 PS 出图→Word 也从 5 190 ms 降到 3 795 ms。
2026-12-13 22:16（Medium，`-Only 103,104,105,120,121,57`，清残留之后）**6/6**、31.8 秒。
这一轮修的是"跑完留在桌面上"的两类残留：①任务编号取的是前两个字符（`Substring(0, 2)`），120/121 号按 `12-`
清场，两份 Word 文档一直不关——改成整串数字；②Windows 11 记事本"继续上次会话"会把 103 号写下的「旧页内容-103」
恢复给后面每条 UIA 任务——新增 `Reset-Notepad` 清 `TabState`/`WindowState`。修完单跑这 6 条全过，
跑完另起记事本读到的是空文档（`uia.read` 的 `value` 为 `""`）。

2026-12-13 22:00（Medium，全量 137 条，编排落地之后）**137/137**、实际耗时 235.5 秒（任务累计 158.2 秒）、89 986 token。
本批新增 133–137 五条跨应用编排（一条 `exec.script` 打完全程）：133 Excel→Word 5 335 ms、134 剪贴板桥 4 796 ms、
135 网页→Word 1 780 ms、136 Excel→PPT→PDF 3 465 ms、137 PS 出图→Word 5 190 ms。这一轮同时验证了
`recipe` 的 `steps` 能一把跑完、配方默认参数能被调用方 `args` 覆盖、`apps` 白名单只放行声明的包。
（跑这一轮前 $env:HTA_HOME 指 `.tools\hta`，7 个包里有 6 个带配方：browser 7、ps 4、excel 3、word 2、ppt 2、clipboard 1。）

2026-12-13 18:21（Medium，全量回归，COM 重试落地之后）**132/132**、255.1 秒（任务累计 172.2 秒）、86 850 token，
`D:\Downloads` 零新增。上一轮唯一失败的 10 号这次一次过（4.5 秒）。改的是 `src\Hta.Core\Com.cs`：
晚期绑定的每次 `InvokeMember` 遇到 `RPC_E_CALL_REJECTED` / `RPC_E_SERVERCALL_RETRYLATER` / `RPC_E_SERVERCALL_REJECTED`
（`ComErrors.IsBusy`）就按 100/200/300/400 ms 退避重试，最多 5 次；`Create`（CoCreateInstance）与 `GetActiveObject`
也一样。这类错误表示"对端忙、本次调用没有执行"，和"连接断了要换实例"（`IsStale`）是两回事，所以分开判、分开治。

2026-12-13 17:39（Medium，`-Only 55,109,127`，下载目录修复之后）**3/3**：55 = **1 521 ms**、127 = **1 112 ms**、109 = **2 010 ms**，
跑完 `D:\Downloads` 零新增。**根因修掉**：Edge 忽略 `Browser.setDownloadBehavior` 的 `downloadPath`，把文件写进用户默认下载目录
（注册表 `User Shell Folders` 的 `{374DE290-...}`，本机是 `D:\Downloads`）；适配器现在同时盯目标目录和默认目录，
默认目录里的文件稳定后 `File.Move` 搬回 `path`，HTTP 先取到成品时把默认目录里的重复副本删掉。
之前"浏览器管道始终不落盘 / 被扩展劫持"的结论是错的：那两次复用的 `path` 里本来就有同名旧文件，被跳过了。
17:43 之后全量回归 `131/132`（10 号 `excel.open` 报 RPC_E_CALL_REJECTED，重启守护进程后单跑 **PASS**，是陈旧 COM 连接），
`D:\Downloads` 仍零新增。

2026-12-13 17:27（Medium，`-Only 55,109,127`，`wait` 默认值定为 500 后）**3/3**：55 = **2 236 ms**（原 6 934）、
127 = **1 066 ms**、109 = **800 ms**。`browser.download` 的 `wait`（浏览器安静多少毫秒就转 HTTP 直取）默认 500、最小 200：
当时以为这台机器的浏览器管道永远不落盘，`wait` 就是这条路的固定开销（17:39 的复现证明不是）。HTTP 直取失败时仍会回到浏览器继续等到 `timeout`。

2026-12-13 17:22（Medium，`-Only 55,109,127`，`wait` 默认 3000 时）**3/3**：55 = 3 953 ms、109 = 1 966 ms、127 = 3 542 ms。
2026-12-13 17:08（Medium，全量回归，PS 改 `adjust` 之后）：`通过 132/132，实际耗时 239.3 秒（各任务累计 165.2 秒），总 token 87 002`。
比 16:28 那轮慢 50 秒，主要是下载三条约 6 秒/条与 PS 九条的重跑，机器负载也高一些；口径取两轮区间（190–239 秒）。

2026-12-13 17:03（Medium，`-Only 111..119,55,109,127`）**12/12**：PS 九条全过（119 改 8 op / 4.1 秒，多了 `ps.eval` 采样断言）；
下载三条当时都是 `how=http`，据此误判成"浏览器管道不落盘"——17:34 的复现实验否掉了这个结论（文件被写到了默认下载目录）。

2026-12-13 16:28（Medium，执行器里跑全量；**132 条**：补 Word 2 / UIA 5 / 浏览器 6）：

```
通过 132/132，实际耗时 189.7 秒（各任务累计 122.5 秒），总 token 86 802
```

本批 120–132 首轮 12/13：128 的 `uia.wait{for:"text"}` 在「46 个 Text 控件、没有一个是正文控件」时永远等不到
（Modern 记事本的正文不在 Text 里），改成「全选复制 + clipboard.read」当第二证据；125 的 required 校验
不会触发 `submit` 事件，要看 `invalid` 事件才好断言。

2026-12-13 16:13（Medium，执行器里跑全量；**119 条**：补 PPT 9 / UIA 6 / 浏览器 5 / Photoshop 9）：

```
通过 119/119，实际耗时 157.9 秒（各任务累计 101.7 秒），总 token 79 029
```

本批新增里首轮只有 3 条失败，且都不是产品缺陷：
103 号把 Modern 记事本的菜单项写成「新建」（真名是「新建标签页」）；
109 号浏览器下载被「捕获下载」类扩展劫持（改成只给 `url` 时由适配器直接 HttpClient 取，46 秒 → 0.4 秒）；
119 号在文字层为活动图层时跑「色相/饱和度」会报 PS 错误 8800（把调整放到建文字层之前）。

2026-12-13 15:50（Medium，执行器里跑全量；**90 条**：补 Excel 3 / Word 5）：

```
通过 90/90，实际耗时 103.2 秒（各任务累计 68.6 秒），总 token 61 293
```

本批 83–90 里 83/85 首轮失败都是「参数写法与文档不一致」，顺手把产品补成了文档写的样子：
`excel.sort{by:"金额"}` 与 `excel.dedupe{keys:"地区,品类"}` 现在认**表头文字**（以前只认列字母，
报错「列说明只能是字母或数字」）；`excel.pivot` 的文档改成真实用法（`values` 是字符串、聚合用顶层
`agg`，别写成 `[{field,agg}]` 对象）。

2026-12-13 15:37（Medium，执行器里跑全量；**82 条**：补 UIA 3 / 剪贴板 2 / 浏览器 2 / Photoshop 2 / Excel 1）：

```
通过 82/82，实际耗时 107.2 秒（各任务累计 72.4 秒），总 token 57 804
```

其中 73–82（本批新增）首轮 8/10，两条失败都不是产品缺陷而是用例写错：
78 号把 `fill` 的参数写成了 `value`（真名是 `text`，适配器已同时接受两者），81 号把
`excel.validation` 的列表来源写成 `values`（真名 `source`）。改完 78/81 重跑 2/2，全量 82/82。
另外给 `browser.fill` 补了一处稳健性：握手时发 `Emulation.setFocusEmulationEnabled`，
`Input.insertText` 打不进去时退回 `el.value = t` + `input`/`change` 事件，返回值的 `how` 标明走了哪条路
（`insertText` / `js`）——无头窗口没有真键盘焦点时以前会静默填进空串。

2026-12-13 15:13（Medium，执行器里跑全量；**72 条**：补 Excel 3 / Word 2 / PPT 2 / Photoshop 1）：

```
通过 72/72，实际耗时 96.6 秒（各任务累计 67.0 秒），总 token 43 106
```

其中 65–72（本批新增）逐条：65=165 ms、66=538 ms、67=273 ms、68=397 ms、69=315 ms、
70=352 ms、71=382 ms、72=2 063 ms。66 号第一次写成 `ActiveWindow` 报 `0x80020006 未知名称`，
改成 `ActiveSheet` 才对——`excel.com` 的 `steps` 从 `Application` 起点走，`ActiveWindow` 不是它的成员。

2026-12-13 14:53（Medium，执行器里跑全量；**64 条**：补 PS 5 / UIA 2 / 浏览器 3 / 剪贴板 2 / Word 3 / PPT 2 / Excel 1）：

```
通过 64/64，实际耗时 94.8 秒（各任务累计 63.2 秒），总 token 38 448
```

其中 52–64（本批新增）逐条：52=1 017 ms、53=845 ms、54=3 315 ms、55=6 863 ms、56=971 ms、
57=3 262 ms、58=339 ms、59=807 ms、60=1 563 ms、61=313 ms、62=153 ms、63=3 ms、64=450 ms。

2026-12-13 13:37（Medium，执行器里跑全量；**46 条**：补 Word 3 / PPT 3 / UIA 2 / 剪贴板 2 / 浏览器 2）：

```
PASS  35-word-replace-all       7 op      347 ms     404 tok
PASS  36-word-long-doc          8 op      464 ms     490 tok
PASS  37-word-saveas            5 op      300 ms     392 tok
PASS  38-ppt-delete-slide       9 op      537 ms     592 tok
PASS  39-ppt-fill-placeholders  8 op      358 ms     448 tok
PASS  41-uia-menu-select-all    6 op    2,692 ms     762 tok
PASS  45-browser-eval-dom       7 op      909 ms     691 tok
PASS  46-browser-upload         7 op      681 ms     730 tok
通过 46/46，实际耗时 69.3 秒（各任务累计 43.5 秒），总 token 29 263
```

> 41 号第一轮失败过：uia.menu 在 ["编辑","全选"] 上找不到「全选」。原因是 WinUI 记事本的 MenuBarItem 走
> ExpandCollapsePattern.Expand() 不保证真弹出 flyout（uia.find 能查到「全选」就在 MenuFlyoutItem 里）。
> 修法：uia.menu 在子级找不到时再 Invoke 一次父项，并以 120 ms 间隔重试最多 1.2 秒（src\Hta.Uia\UiaAdapter.cs）。
> 其余五条新任务一次过。
2026-12-13 02:01（Medium，执行器里跑 `scripts\run-bench-full.ps1`；加了三条 Photoshop 之后的第一次全量）：

```
PASS  28-browser-form            9 op   2,004 ms     946 tok
PASS  29-browser-tabs           12 op     662 ms    1279 tok
PASS  32-ps-poster               6 op   3,327 ms     461 tok
PASS  33-ps-adjust-save          7 op   2,601 ms     571 tok
PASS  34-ps-roundtrip           10 op   3,354 ms     803 tok
通过 34/34，实际耗时 62.3 秒（各任务累计 40.7 秒），总 token 22 979
```

> 与 31 条那轮（60.5 s / 21 154 tok）相比：多出的三条 PS 任务累计 9.3 秒 / 1 836 token，墙钟只涨了约 1.8 秒——PS 组里前一条已经把 Photoshop 拉起来，后两条是热复用。PS 任务全部走 `--keep-open`，收尾不杀 Photoshop，下一轮直接 attach（冷启动那次约 10–17 秒，算在组内第一条头上）。

2026-12-12 00:11（Medium，`powershell -NoProfile -ExecutionPolicy Bypass -File scripts\bench.ps1 -TimeoutSec 360`；补上浏览器两条之后的第一轮全量）：

```
PASS  28-browser-form            9 op   1,596 ms     945 tok
PASS  29-browser-tabs           12 op     648 ms    1279 tok
PASS  08-clipboard               6 op     161 ms     445 tok
PASS  23-clipboard-unicode       7 op       1 ms    1183 tok
PASS  24-clipboard-formats       8 op       4 ms     593 tok
PASS  10-cross-package           8 op   1,966 ms     574 tok
PASS  25-uia-notepad-copypaste   8 op     621 ms     489 tok
PASS  01-excel-clean             6 op   1,068 ms     408 tok
PASS  02-excel-format            8 op     397 ms     498 tok
PASS  03-excel-pivot-chart       6 op     793 ms     440 tok
PASS  04-excel-formula-pdf       8 op     393 ms     556 tok
PASS  11-excel-sort-filter      11 op     177 ms     832 tok
PASS  12-excel-condformat       12 op     185 ms     745 tok
PASS  13-excel-structure        21 op     285 ms    1132 tok
PASS  14-excel-chart-types      11 op   1,027 ms     714 tok
PASS  15-excel-bigdata           8 op     194 ms     647 tok
PASS  16-excel-com-roundtrip    10 op     160 ms     644 tok
PASS  27-excel-extras          13 op   1,089 ms     834 tok
PASS  07-ppt-deck              10 op   2,235 ms     754 tok
PASS  20-ppt-six-slides         13 op     574 ms     819 tok
PASS  21-ppt-layouts            11 op     393 ms     651 tok
PASS  22-ppt-export              8 op     492 ms     592 tok
PASS  26-cross-office           12 op   4,090 ms     804 tok
PASS  09-uia-notepad             6 op     303 ms     832 tok
PASS  05-word-minutes            7 op   3,292 ms     418 tok
PASS  06-word-template           8 op     478 ms     538 tok
PASS  17-word-replace-rules     13 op     364 ms     691 tok
PASS  18-word-template-fill     10 op     452 ms     716 tok
PASS  19-word-append             7 op     355 ms     433 tok

通过 29/29，实际耗时 39.4 秒（各任务累计 23.8 秒），总 token 20 206

> 2026-12-12 00:35 补一轮回归（加 MCP 服务端之后）：同样是 **29/29**，墙钟 43.9 秒（累计 24.9 秒）、20 229 token。两轮差 4.5 秒全落在「重置 Office + 收尾」与机器冷热上，任务内部 25.5 秒与 23.8 秒同量级——**说明 MCP 那条 stdio 路径没有拖慢 op 执行**，也再次说明墙钟别拿来比小幅优化。
  多出来的时间：起守护进程 0.5 秒，钩子 4.9 秒，重置 Office 1.9 秒，
  逐条准备 8.9 秒（含上面单列的钩子与重置），其中任务内部 24.4 秒；收尾 0 秒，其它 5.7 秒
```

2026-12-12 13:49（Medium；加完 2 条宏基准、`--keep-open`、报错 hint 与 `hta apps --ops` 之后的全量）：

```
通过 31/31，实际耗时 60.5 秒（各任务累计 35.9 秒），总 token 21 154
30-macro-excel-pipe    2 op     235 ms     428 tok
31-macro-word-excel    2 op   3,970 ms     484 tok
```

> 与上一轮 29/29 的差别：多两条宏（各 1 条命令即完成 6 步/5 步），墙钟从 39.4 秒涨到 60.5 秒，主要是分组重置与两条宏自己的 Word/Excel 冷启动；任务内部累计 35.9 秒对 23.8 秒，差额基本来自 31 号的 Word 起停。墙钟别拿来比小幅优化（老规矩）。

浏览器两条排在表头，是因为分组按应用集合排序（`browser` 字典序最前），不是它们跑得最快。它们自己只花 2.2 秒，却把总 token 从 18 007 拉到 20 206——快照与多标签的返回体偏大，这是浏览器包的固有成本。

2026-12-12 14:22（Medium；批次 A 宏收尾——`onError`/`continueOnError`/`${id.rows[0][1]}` 下标引用/嵌套 3 层 + `bench.ps1 -Only` 多值之后的全量）：

```
通过 31/31，实际耗时 55.0 秒（各任务累计 34.8 秒），总 token 21 153
30-macro-excel-pipe    2 op   4,236 ms     433 tok
31-macro-word-excel    2 op   3,699 ms     486 tok
```

> 与 13:49 那轮同量级（60.5 s / 21 154 tok 对 55.0 s / 21 153 tok，差额在钩子 5.4 s 与 Word 冷启动）；宏的失败策略与下标引用改动不改变原两条基准的 op 数与 token 量级。

改浏览器包之后第一次跑 29 条挂了两个坑，都记在 §4：任务钩子 `.pre.ps1` 少写 BOM 会让页面变乱码；`switch_page` 按 index 会挑错页（`/json/list` 把最新开的排前面），基准已改成按 URL 认页面。

#### 23:46（Medium，补完 C 档之后的 27 条回归）

```
PASS  08-clipboard              6 op     204 ms     469 tok
PASS  23-clipboard-unicode      7 op       4 ms    1183 tok
PASS  24-clipboard-formats      8 op       4 ms     593 tok
PASS  10-cross-package          8 op   2,253 ms     575 tok
PASS  25-uia-notepad-copypaste  8 op     637 ms     489 tok
PASS  01-excel-clean            6 op   1,052 ms     408 tok
PASS  02-excel-format           8 op     400 ms     498 tok
PASS  03-excel-pivot-chart      6 op     913 ms     440 tok
PASS  04-excel-formula-pdf      8 op     417 ms     556 tok
PASS  11-excel-sort-filter     11 op     207 ms     832 tok
PASS  12-excel-condformat      12 op     195 ms     745 tok
PASS  13-excel-structure       21 op     297 ms    1133 tok
PASS  14-excel-chart-types     11 op   1,038 ms     714 tok
PASS  15-excel-bigdata          8 op     204 ms     647 tok
PASS  16-excel-com-roundtrip   10 op     136 ms     644 tok
PASS  27-excel-extras          13 op   1,048 ms     835 tok
PASS  07-ppt-deck              10 op   2,304 ms     754 tok
PASS  20-ppt-six-slides        13 op     741 ms     819 tok
PASS  21-ppt-layouts           11 op     271 ms     650 tok
PASS  22-ppt-export             8 op     447 ms     591 tok
PASS  26-cross-office          12 op   4,192 ms     804 tok
PASS  09-uia-notepad            6 op     344 ms     832 tok
PASS  05-word-minutes           7 op   3,280 ms     418 tok
PASS  06-word-template          8 op     526 ms     538 tok
PASS  17-word-replace-rules    13 op     372 ms     691 tok
PASS  18-word-template-fill    10 op     465 ms     716 tok
PASS  19-word-append            7 op     300 ms     433 tok

通过 27/27，实际耗时 36.6 秒（各任务累计 22.3 秒），总 token 18 007
  多出来的时间：起守护进程 0.5 秒，钩子 4.9 秒，重置 Office 2.5 秒，
  逐条准备 9.2 秒（含上面单列的钩子与重置），其中任务内部 22.9 秒；其它 3.1 秒
```

这一轮是补完 C 档（浏览器包、`Policy.AtLeast` 授权修复）之后的回归：**27/27 全过**，说明 Core 侧改的授权上限没有影响 Excel/Word/PPT/UIA/剪贴板任何一条路径。36.6 秒比 44.3 秒还低，主要是机器刚跑过热身、Office 进程与文件缓存都热着——**同一台机器上这个数会晃 8 秒左右，别把 36.6 当稳定指标**；要比较改动收益仍然看「任务内部」那一段（这轮 22.9 秒，与上轮 27.7 秒同量级）。

### 更早的记录（保留是为了对照）

#### 21:35（Medium；任务直发守护进程、只探本任务用到的应用之后）

```
PASS  08-clipboard               6 op       18 ms     473 tok
PASS  23-clipboard-unicode       7 op        2 ms    1189 tok
PASS  24-clipboard-formats       8 op        3 ms     598 tok
PASS  10-cross-package           8 op    2,269 ms     577 tok
PASS  25-uia-notepad-copypaste   8 op      698 ms     491 tok
PASS  01-excel-clean             6 op    1,470 ms     409 tok
PASS  02-excel-format            8 op      679 ms     499 tok
PASS  03-excel-pivot-chart       6 op    1,023 ms     441 tok
PASS  04-excel-formula-pdf       8 op      667 ms     557 tok
PASS  11-excel-sort-filter      11 op      311 ms     833 tok
PASS  12-excel-condformat       12 op      353 ms     746 tok
PASS  13-excel-structure        21 op      697 ms    1134 tok
PASS  14-excel-chart-types      11 op    1,231 ms     715 tok
PASS  15-excel-bigdata           8 op      362 ms     648 tok
PASS  16-excel-com-roundtrip    10 op      243 ms     645 tok
PASS  27-excel-extras           13 op    1,471 ms     835 tok
PASS  07-ppt-deck               10 op    2,458 ms     754 tok
PASS  20-ppt-six-slides         13 op      782 ms     820 tok
PASS  21-ppt-layouts            11 op      514 ms     651 tok
PASS  22-ppt-export              8 op      651 ms     592 tok
PASS  26-cross-office           12 op    4,780 ms     805 tok
PASS  09-uia-notepad             6 op      367 ms     832 tok
PASS  05-word-minutes            7 op    3,572 ms     417 tok
PASS  06-word-template           8 op      434 ms     538 tok
PASS  17-word-replace-rules     13 op      470 ms     692 tok
PASS  18-word-template-fill     10 op      596 ms     716 tok
PASS  19-word-append             7 op      493 ms     434 tok

通过 27/27，实际耗时 44.3 秒（各任务累计 26.6 秒），总 token 18 041
  多出来的时间：起守护进程 0.6 秒，钩子 5.8 秒，重置 Office 2.2 秒，
  逐条准备 12.4 秒（含上面单列的钩子与重置），其中任务内部 27.7 秒；其它 3.6 秒
```

同一天墙钟：103.5 秒（20:20，每任务一个 `hta run` 客户端）→ 65.2 秒（拆账、直调 `hta.exe`、钩子进程内、端口探活）→ 56.5 秒（任务走 `--via-http` 交给守护进程，省掉每条 1.5 秒的客户端启动）→ **44.3 秒**（基准自己 `POST /rpc` 直发、`HttpClient` 长活、只探本条任务用到的应用）。任务本身也顺带从 29.8 秒降到 26.6 秒：不再每条 `hta run` 重新建立 COM 附着，冷启动只在每组第一条付一次。

剩下的 18 秒里，**6 秒是记事本钩子，2 秒是分组重置 Office，4 秒是逐条准备**（清旧产物、关本条文档、核对产物）；任务本身 26.6 秒是真实 COM 操作，要再快只能改基准的写法（并行、常驻记事本、砍任务），都有代价，先停在这里。

#### 18:02（Medium，`scripts\bench.ps1` 直接跑；修完「受保护视图」与附着轮询的 500 ms 节拍后）：

```
PASS  01-excel-clean             6 op    3,270 ms     403 tok
PASS  02-excel-format            8 op    3,647 ms     492 tok
PASS  03-excel-pivot-chart       6 op    3,963 ms     434 tok
PASS  04-excel-formula-pdf       8 op    4,013 ms     551 tok
PASS  05-word-minutes            7 op    3,411 ms     417 tok
PASS  06-word-template           8 op    3,022 ms     538 tok
PASS  07-ppt-deck               10 op    2,377 ms     754 tok
PASS  08-clipboard               6 op      161 ms     466 tok
PASS  09-uia-notepad             6 op      600 ms     832 tok
PASS  10-cross-package           8 op    4,061 ms     576 tok
PASS  11-excel-sort-filter      11 op    3,675 ms     826 tok
PASS  12-excel-condformat       12 op    3,352 ms     739 tok
PASS  13-excel-structure        21 op    3,658 ms    1128 tok
PASS  14-excel-chart-types      11 op    7,486 ms     716 tok
PASS  15-excel-bigdata           8 op    7,178 ms     650 tok
PASS  16-excel-com-roundtrip    10 op    7,023 ms     648 tok
PASS  17-word-replace-rules     13 op    3,326 ms     693 tok
PASS  18-word-template-fill     10 op    3,620 ms     718 tok
PASS  19-word-append             7 op    3,455 ms     436 tok
PASS  20-ppt-six-slides         13 op    1,650 ms     821 tok
PASS  21-ppt-layouts            11 op    1,528 ms     652 tok
PASS  22-ppt-export              8 op    3,485 ms     594 tok
PASS  23-clipboard-unicode       7 op      166 ms    1182 tok
PASS  24-clipboard-formats       8 op      170 ms     591 tok
PASS  25-uia-notepad-copypaste   8 op      843 ms     488 tok
PASS  26-cross-office           12 op    6,987 ms     806 tok
PASS  27-excel-extras           13 op    8,105 ms     837 tok

通过 27/27，总耗时 94.2 秒，总 token 17 988
```

- **总耗时从 208 秒降到 94.2 秒**：原来那 5 条 30 秒的任务（12/14/15/16/27）现在 3.3–8.1 秒，其它任务不变。
- 根因不是 Office 的模块版本（`hta doctor` 报的 `EXCEL.EXE 16.0.20326.20232 / XLINTL32.COMMON.DLL 16.0.20326.20022` 是另一件事）：单独测 `New-Object -ComObject Excel.Application` + `Workbooks.Open` 只要 **2.1 秒 + 0.47 秒**。慢在我们自己的附着路径：

  1. **受保护视图**：`ShellExecute` 带文档启动时，Excel 偶尔把工作簿丢进 PV 实例。那种实例要 **11.8 秒**才让出对象模型，PV 里的工作簿又不在 `Workbooks` 里。现在启动等待和 ROT 轮询里都会认 PV 窗口标题（`ExcelLaunch.IsProtectedViewTitle`），一看到就弃掉这次启动、改用 COM 打开（0.47 秒，且不进 PV）。
  2. **窗口探测节拍**：`WaitForRot` 原来每 2 秒才试一次窗口附着，Excel 忙（`RPC_E_CALL_REJECTED`）时一次失败就白等 2 秒，实测空转 10 秒。现在 500 ms 一次，忙就下一轮。

- `HTA_TRACE=1` 现在对 out-of-proc 也有效（工作进程把 trace 写到 stderr，宿主原样转发），不必再 `HTA_APP_INPROC=1` 才能看见附着过程。
- 14/15/16/27 还是比别的 Excel 任务慢一倍多（7–8 秒）：这几条都是「冷启动 + 多图/多格式」，`excel.open` 正常 1.7 秒出窗口、剩下是 COM 往返，属于可接受范围。

2026-12-11 16:28（Medium，普通 PowerShell，`scripts\bench.ps1` 直接跑；`.tools\hta\apps` 里的 excel 已刷新到 25 op）：

```
通过 27/27，总耗时 208 秒，总 token 18 000
最慢的 5 条（`excel.open` 单独占 29.7 秒）：12-condformat、14-chart-types、15-bigdata、16-com-roundtrip、27-extras
```

- 这一轮 27 号的 13 个 op 全部真跑：`excel.print` 714 ms 正常设置页面（本机有打印机），`chart` 的 `style`/`legend`/`data_labels` 也验到了。
- 5 条 30 秒的任务和 15:25 那轮**完全同一批**，两次都卡在 `excel.open`（同一任务里其它 op 都是毫秒级），说明不是随机冷启动，而是可复现的附着等待。逐条 op 的耗时可以从 `artifacts/bench/_raw/<任务>.out.txt` 里 `results[].ms` 读到。
- 其余 11 条 Excel 任务与 Word/PPT/UIA/剪贴板都在 1–5 秒内，没有退化。

2026-12-11 15:25（Medium，普通 PowerShell，`scripts/verify-all.ps1` 一键跑）：

```
PASS  01-excel-clean             6 op    3,516 ms     403 tok
PASS  02-excel-format            8 op    3,508 ms     493 tok
PASS  03-excel-pivot-chart       6 op    3,756 ms     434 tok
PASS  04-excel-formula-pdf       8 op    4,399 ms     551 tok
PASS  05-word-minutes            7 op    4,601 ms     419 tok
PASS  06-word-template           8 op    3,641 ms     541 tok
PASS  07-ppt-deck               10 op    3,153 ms     755 tok
PASS  08-clipboard               6 op      176 ms     466 tok
PASS  09-uia-notepad             6 op      768 ms     832 tok
PASS  10-cross-package           8 op    4,255 ms     576 tok
PASS  11-excel-sort-filter      11 op    4,137 ms     826 tok
PASS  12-excel-condformat       12 op   31,191 ms     750 tok
PASS  13-excel-structure        21 op    3,850 ms    1127 tok
PASS  14-excel-chart-types      11 op   31,949 ms     716 tok
PASS  15-excel-bigdata           8 op   31,430 ms     650 tok
PASS  16-excel-com-roundtrip    10 op   31,737 ms     650 tok
PASS  17-word-replace-rules     13 op    4,140 ms     694 tok
PASS  18-word-template-fill     10 op    4,216 ms     718 tok
PASS  19-word-append             7 op    3,846 ms     436 tok
PASS  20-ppt-six-slides         13 op    1,749 ms     821 tok
PASS  21-ppt-layouts            11 op    2,064 ms     652 tok
PASS  22-ppt-export              8 op    3,859 ms     594 tok
PASS  23-clipboard-unicode       7 op      271 ms    1182 tok
PASS  24-clipboard-formats       8 op      185 ms     591 tok
PASS  25-uia-notepad-copypaste   8 op      921 ms     489 tok
PASS  26-cross-office           12 op    7,445 ms     806 tok
PASS  27-excel-extras           13 op   32,432 ms     838 tok

通过 27/27，总耗时 227 秒，总 token 18 010
```

- 04 这次走的是 Excel 通道（Medium）；27 用时 32 秒，和 12/14/15/16 一样是 Excel 冷启动的 31 秒档。
- 27 的两处环境跳过在 Medium 下依然存在：本机没打印机（`print` 软跳过）、Low 才会卡的插图这次也不在基准里。
- 09/25 的收尾钩子改成「先 CloseMainWindow 再强杀」：新版记事本被强杀会把未保存标签塞进会话恢复，下次打开又冒出来，看着像没关干净。

更早的 Medium 基线（2026-12-11 11:55，26 条，不含 27）：

```
PASS  01-excel-clean             6 op    3,818 ms     403 tok
PASS  02-excel-format            8 op    4,748 ms     493 tok
PASS  03-excel-pivot-chart       6 op    4,573 ms     423 tok
PASS  04-excel-formula-pdf       8 op    4,476 ms     551 tok
PASS  05-word-minutes            7 op    4,062 ms     418 tok
PASS  06-word-template           8 op    3,676 ms     540 tok
PASS  07-ppt-deck               10 op    2,638 ms     754 tok
PASS  08-clipboard               6 op      186 ms     466 tok
PASS  09-uia-notepad             6 op      781 ms     834 tok
PASS  10-cross-package           8 op    4,534 ms     576 tok
PASS  11-excel-sort-filter      11 op    4,144 ms     828 tok
PASS  12-excel-condformat       12 op   31,197 ms     750 tok
PASS  13-excel-structure        21 op    4,277 ms    1128 tok
PASS  14-excel-chart-types      11 op   32,039 ms     682 tok
PASS  15-excel-bigdata           8 op   31,724 ms     651 tok
PASS  16-excel-com-roundtrip    10 op   30,988 ms     649 tok
PASS  17-word-replace-rules     13 op    3,578 ms     694 tok
PASS  18-word-template-fill     10 op    3,727 ms     718 tok
PASS  19-word-append             7 op    3,705 ms     436 tok
PASS  20-ppt-six-slides         13 op    1,659 ms     820 tok
PASS  21-ppt-layouts            11 op    1,973 ms     652 tok
PASS  22-ppt-export              8 op    3,768 ms     594 tok
PASS  23-clipboard-unicode       7 op      185 ms    1182 tok
PASS  24-clipboard-formats       8 op      179 ms     591 tok
PASS  25-uia-notepad-copypaste   8 op      951 ms     489 tok
PASS  26-cross-office           12 op    5,944 ms     805 tok

通过 26/26，总耗时约 262 秒，总 token 约 17 000
```

- 12/14/15/16 各 31 秒是 **Excel 冷启动**：`hta run` 默认走 out-of-proc（`WorkerAdapter` → `hta --app-host` 子进程），子进程没有预热，`HTA_ATTACH_MS`（默认 25 秒）等不满 ROT 就回退 `CoCreateInstance`，合计约 30 秒。同一条任务 `HTA_APP_INPROC=1` 冷跑只要 6.9 秒、温跑 0.07 秒。~~改法（未做）：app-host 启动时先对 excel/word/ppt 各做一次预热。~~ **这条 2026-12-11 18:02 已查清并修掉**：真正的等待是「受保护视图 + 2 秒一次的窗口探测」，与预热无关，见上面 18:02 那一段。
- 全部 26 条合计每次约 17 000 token 的 op 元数据开销——这就是「AI 指挥 Office」的固定成本量级（平均每条约 650 token）。
- 两次连续全量跑都是 26/26；哪几条慢取决于冷启动落在谁头上，不是某条任务本身的问题。
- 2026-12-11 新增第 27 条（Excel 批注/超链接/页面设置 + 图表外观），并已在本机（**Low 完整性**）跑通：`PASS 27-excel-extras 13 op 118,309 ms`，即 **27/27**。它牺牲了两步：插图在 Low 下 Excel 导入图片会弹模态框卡死 COM；页面设置因本机**没有打印机**取不到 `PageSetup`（op 现在软跳过并说明原因）。两者在普通桌面上都能正常工作。同一天 `build.ps1 -Test` 是 183 项全通过。

**2026-12-11 15:21 在 Low 沙箱里的全量跑（15/27）**：

```
PASS 01/02/03/04  PASS 08  PASS 10-16  PASS 23/24  PASS 27    ← Excel + 剪贴板
FAIL 05/06/17/18/19/26  op word.open：当前进程是低完整性：Word 无法创建临时文件（会弹「Word 无法创建工作文件」）。请用 scripts\hta.cmd 在普通 PowerShell 里运行（Medium）。
FAIL 07/20/21/22       op ppt.open：当前进程是低完整性：PowerPoint 无法创建临时文件。请用……（Medium）。
FAIL 09/25             op uia.tree/type：进程 notepad 没在运行（先把它打开）——Low 下记事本起不来。
通过 15/27，总耗时 1,442.9 秒，总 token 15098
```

这说明三件事：① Word/PPT/UIA 在 Low 下**拒绝得干净、不会挂**（每条 <200 ms 报清楚原因），比过去卡 90 秒好；② Excel 全 11 条 + 剪贴板 4 条在 Low 下可跑，但每条 Excel 要 ~119 秒（冷启动），全量耗时 24 分钟；③ 04 走的是 `engine:"libreoffice"`（Low 下 auto 改道），30043 字节、3.3 秒——见 `docs/excel-slice.md` 的说明。**Medium 里的 26/26 基线以 11:55 那一轮为准**；本轮 12 条失败全是环境限制，不是代码回归。

## 4 五个环境坑（已修在适配器/基准里）

**受保护的视图 / 半死实例**。Excel 崩溃过一次之后，下一次带文档启动可能进「受保护的视图」或者弹「文档恢复」窗格：窗口在、对象模型不可用，`GetActiveObject` 也一直不登记。旧版本会对着这种实例死等 90 秒，然后附着到一个正在退出的 RCW 上，报 `COM target does not implement IDispatch`。现在的处理：

- 附着前先读一次 `Version` 探活（`ExcelAdapter.IsAlive` / `WordAdapter.Healthy`），不健康就当没有；
- `Workbooks` 取不到时丢掉实例、新起一个再试（`ExcelAdapter.WorkbooksOf`）；
- 轮询里发现窗口标题带「恢复」就提前放弃等待，改走 `CoCreateInstance`；
- **看到「受保护的视图」就弃掉这次启动**（`ExcelLaunch.IsProtectedViewTitle` 认中/繁/英标题，启动等待与 ROT 轮询都会查）：PV 实例要 11.8 秒才给对象模型，里面的工作簿还不在 `Workbooks` 里；弃掉后改用 `Workbooks.Open`，实测 0.47 秒且不进 PV；
- 窗口附着从 2 秒一次改成 500 ms 一次（Excel 忙时 `RPC_E_CALL_REJECTED` 只当"下一轮再试"），原来一次失败就白等 2 秒；
- `HTA_TRACE=1` 现在对 out-of-proc 也生效：工作进程把 trace 写到 stderr，宿主原样转发（否则只有 `HTA_APP_INPROC=1` 才看得见）；
- 我们自己 `Quit` 的实例，8 秒内没退干净就强制结束，避免下一条命令附着到它身上。

**刚插入的图表不能立刻取 `ChartTitle`**。`ChartObjects.AddChart2` 返回的 Shape 里，`Chart`/`ChartTitle` 是异步初始化的：不等就取，会随机抛「该对象无标题」或「该对象不再有效」（加 trace 一慢就消失，是典型时序竞态）。`Chart()` 现在的做法是先等 250 ms、标题写入失败时删掉重插整张图（最多 3 轮），并且由基准 03/14 反复跑验证。

**便携版 LibreOffice 起不来 → 后来能用了**。仓库里的 `.tools/libreoffice`（26.8）一度在「per-user 安装」这一步就失败（弹「安装无法完成」），所以 `export_pdf` 的 `engine=auto` 曾经固定「先用 Excel 的 `ExportAsFixedFormat`、失败再退 LibreOffice」。2026-12-11 实测 `.tools/libreoffice` 已经可用（`hta pdf` 3.6 秒出稿），于是 auto 的语义补成：**低完整性下直接走 LibreOffice**（Excel 导出会卡打印机对话框），Medium 下仍优先 Excel（快且支持 `scope=sheet`）。`engine=excel` 可以强制走 Excel。

**基准钩子脚本必须带 BOM**。`examples\benchmarks\28-browser-form.pre.ps1` 少写 UTF-8 BOM 时，PowerShell 5.1 按 GBK 读脚本，写出来的 HTML 全是乱码（`title` 里塞进整段正文），浏览器那边看到的是 0 字正文——报的是「正文里没找到…」，看着像浏览器的问题，其实是钩子的编码问题。所有 `.ps1`（基准钩子、`scripts\*`）都用 `[IO.File]::WriteAllText($p,$text,(New-Object Text.UTF8Encoding($true)))` 写。

**多标签要按 URL 认页面**。`Page.getTargets` 走的是 `/json/list`，顺序会把最新打开的排在最前，所以 `switch_page` 传 index 很容易切到刚开的那个标签页（表现为「切过去还是登录页」）。基准的 29 现在写 `"page": "browser-second.html"` / `"browser-login.html"`；op 本身仍然支持 index 与 `#ref`，只是对"页面会变顺序"的场景别用。

## 5 判读与扩展

- 结果在 `artifacts/bench/summary.md`（表格，多一列「组」）与 `latest.json`（机器可读，多了 `group`/`grouped` 字段）；每条任务的原始 stdout/stderr 在 `artifacts/bench/_raw/`。
- 分组跑的总耗时不能直接和历史逐条跑的对比：前者省掉的是重复冷启动。要比就把 `-NoGroup` 一起跑一遍，两个数才是"分组省了多少"。
- FAIL 行的备注会带首个 `status=error` 的 op 与报错原文，先照着这条去看 `_raw/<任务>.out.txt`。
- 加一条新任务：在 `examples/benchmarks/` 里新建 `NN-名字.json`，首行写注释说明验收与考察点；需要准备环境的再加 `NN-名字.pre.ps1`。
- 这些文件都是**真实脚本**，可以直接当示例抄；`hta run` 手跑一条也一样跑得通。

## 6 还没做

- 基准目前只覆盖「一条命令干完一件事」。多轮对话、失败重试、长任务（几万行数据）还没有基准。
- 29 条离「每包 20–30 条真实任务」还差得远；下一步继续按包补条数，并把「AI 不看文档、只看 `hta apps` 能不能写出正确脚本」也纳入评测。
- 没有做多机对比（不同 Office 版本、没有 Office 的机器）。
