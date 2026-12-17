# `hta pack`（2026-12-11）

> 一句话：**包是带签名的安装单元**——装之前把「它能干什么」打给用户看，装的时候验签、查扩权，装完按目录隔离。

## 1. 子命令一览

```bat
hta pack dir                       :: 打印已装包目录
hta pack list                      :: 已装包 + 配方/注意/边界
hta pack install <包.htapkg|目录> [--force] [--allow-unsigned] [--allow-sandbox-change] [--user-isolation]
hta pack install-remote <id> [--version 0.1.0] [--remote 名字] [--force]
hta pack remove <id> --yes [--purge-user]
hta pack keygen [--name dev] [--plain]
hta pack protect [--name dev]
hta pack sign <目录> [--key dev]
hta pack trust <公钥文件|base64>
hta pack verify <包|目录>
hta pack keys
hta pack revoke <keyId> [--reason 说明]
hta pack unrevoke <keyId>
hta pack index <目录> [--key dev] [--out 索引路径]
hta pack remote add <名字> <目录|http 地址>
hta pack remote list | remove <名字>
hta pack search [词] [--remote 名字]
```

不带子命令时打印用法并返回 1；不认识的子命令报「pack 不认识 {sub}。可用：list / install / remove / dir / keygen / protect / sign / trust / verify / keys / revoke / unrevoke / index / remote / search / install-remote」。


## 2. 安装

```bat
hta pack install artifacts\packs\excel-0.1.0.htapkg --force
```

安装流程与输出：

1. 解包（`ResolvePackageRoot`，归档包解到临时目录）→ 读 `hta.app.json`；
2. **验签**：有 `signature.json` 就验，输出「签名有效（keyId …，N 个文件）」；
3. 打印能力清单：`excel 0.1.0：Excel COM adapter (25 ops) …`，随后逐条 `配方：` / `注意：` / `边界：`，以及 `fs 允许目录：…`、`net 允许地址：…`；
4. **扩权检查**：新包比旧包多出能力（如 fs/process）时拒绝：「excel 的这次升级会扩权（…），已拒绝。确认要放宽就加 --allow-sandbox-change」；加了旗标则 stderr 提示「[hta] 注意：已确认扩权（…）」；
5. 同名包已存在且没加 `--force` 时报「excel 已经装过了（…）。加 --force 覆盖」；
6. 落地到包目录，打印「已安装 excel 0.1.0 → …」。

旗标：

| 旗标 | 作用 |
| --- | --- |
| `--force` | 覆盖已存在的同名包（不加以「已经装过了」拒绝） |
| `--allow-unsigned` | 允许没有签名的**归档包**（开发期） |
| `--allow-sandbox-change` | 明确同意扩权（新增 fs/process 等能力） |
| `--user-isolation` | 装完顺带跑用户隔离配置（`EnsureUserIsolation`） |

- 目录安装（而不是 `.htapkg`）时，没签名只警告「包没有签名，开发期放行」，不拦。
- 归档包没签名则明确拒绝，除非 `--allow-unsigned`。
- `--force` 之前请确保没有进程正跑着该包（Office 适配器 dll 被占用时安装会失败）。

## 3. 签名与信任

```bat
hta pack keygen --name dev        :: 生成 dev.pk8 / dev.pub，打印 keyId
hta pack protect                  :: 把历史上明文落盘的私钥原地加密（已加密的跳过）
hta pack sign src\Hta.Excel       :: 给目录写 signature.json
hta pack trust .tools\hta\keys\dev.pub
hta pack verify artifacts\packs\excel-0.1.0.htapkg
hta pack keys                     :: 本地私钥的保护状态 + 信任列表
```

- 私钥默认在 `%HTA_HOME%\keys\<name>.pk8`，公钥同目录 `.pub`。
- **私钥默认用 Windows DPAPI（当前用户作用域）加密**，文件以 `hta-dpapi-v1:` 开头，明文 base64 不会再落盘；同时尽力把 `keys\` 目录 `icacls` 收紧成只有当前用户可读（受限环境里会打印一条补救命令，加密本身不受影响）。
- DPAPI 只挡「别的账户 / 别的机器 / 备份与同步盘 / 误发文件」；同一用户下的进程仍能解——它挡不住本机恶意程序，那属于进程隔离的话题（见 `app-packs.md` §4.5）。
- **跨机搬私钥不算迁移**：把 `.pk8` 拷到另一台机器会报「私钥解密失败」，要么在那边重新 `keygen` 并重新 `trust`，要么用 `hta pack keygen --plain` 明确生成明文密钥（会打印警告），再手工搬。
- 旧版明文私钥继续能读能签；想统一加密就 `hta pack protect`（可加 `--name dev` 只处理一把）。
- `sign` 输出「已签名 …（keyId …，N 个文件）」；`verify` 输出「签名有效：…，N 个文件」；失败抛验签错误。
- `trust` 接受文件路径或 base64 公钥，输出「已信任 … → …」。
- `keys` 先列本地私钥（「DPAPI 加密」或「明文！跑 hta pack protect 加密」），再列信任的签名者，每行「指纹  公钥文件路径」；已被吊销的 key 后面标「已被吊销（时间 原因）」。

## 4. 吊销

```bat
hta pack revoke 3f2a1c9b8e7d6051 --reason "私钥泄漏"
hta pack unrevoke 3f2a1c9b8e7d6051
```

- 吊销记录写在 `%HTA_HOME%\keys\revoked.json`，与信任列表分开：**移除信任只影响新安装时找不找得到 key，吊销拦的是所有带这个 keyId 的东西**（安装、`pack verify`、远端索引都查）。
- `revoke` 输出「已吊销 {keyId}（时间 原因）」，重复吊销同一 id 返回旧记录、不改时间；`--reason` 会原样出现在验签报错里（「签名者 … 已被吊销（时间 原因）」），写清楚为什么停用。
- `unrevoke` 删记录，输出「已撤销吊销 {keyId}」；本来没吊销时返回非 0。
- keyId 至少 8 位 hex，短了报「keyId 太短」——防止手滑把空串吊销掉。

## 5. 索引与远端分发

本地目录或一个静态 HTTP 目录就能当「包商店」，不需要任何服务端：

```bat
hta pack index artifacts\dist --key dev          :: 扫 *.htapkg，写签名 index.json
hta pack remote add local artifacts\dist         :: 登记远端（也收 http(s)://…/）
hta pack remote list
hta pack search excel                            :: 列出 [远端] id 版本 大小 摘要 描述
hta pack install-remote excel                    :: 下载 → 比大小/摘要 → 照常验签安装
```

- `index.json` 每个包记 `id/version/description/file/sha256/size`，签名覆盖字段固定顺序的规范化文本（不是整个 JSON），所以手改条目必被发现：「索引签名无效（内容与签名对不上，可能被改过）」。
- 远端索引**必须签名**：没 keyId/signature 报「索引没有签名」；签名者不在信任列表报「不受信任」；被吊销报「已被吊销」。
- `install-remote` 先下载到临时目录、比索引写的大小与 sha256，不符就删掉重来：「下载的 … 摘要不符：索引写 …，实际 …（可能被换过）」；通过后走与 `install` 完全相同的验签、扩权检查流程。
- `search` 会标「（已安装 x.y.z）」；`--remote` 只查一个远端，名字不认识时列出已登记的。
- 远端配置在 `%HTA_HOME%\remotes.json`；`remote add` 只收绝对路径或 http(s)（相对路径报「远端地址要写绝对路径或 http(s) 地址」）。

## 6. 卸载与列表

```bat
hta pack list
hta pack remove excel --yes
```

- `list` 每行「id 版本 层级 描述」，随后缩进打印该包的配方/注意/边界；空时「（没有安装任何应用包，目录：…）」。
- `remove` 不给 `--yes` 报「删除 … 需要加 --yes」；不存在的 id 报「没有安装 …。已安装：…」。

## 7. 坑位

- **装了不等于生效**：`hta apps`/`hta help` 读的是安装目录；改源码后必须重新 `pack.ps1` + `install --force`。
- 低完整性会话里 `install` 可能失败于「没有权限：Access to the path '…\Temp\hta-pack-…' is denied」——这说明当前进程写不了临时目录，不是包坏了；把 `TEMP`/`TMP` 指到可写目录或用 Medium 会话。
- 包目录里的适配器 dll 被正在运行的 Office/app-host 锁住时，`--force` 覆盖失败；先退出相关进程。
- 验签只认**信任列表里的 key**；自己 `keygen` 的 key 要先 `trust` 才能装带签名的包。
- 从远端装同名同版本的包也要 `--force`（本地已经有一个时不加就报「已经装过了」）；索引签名用的 key 与包签名用的 key 可以不是同一个，两把都得在信任列表里。
- `Compress-Archive` 只肯写 `.zip`：手工打包时先压成 zip 再改名 `.htapkg`，或者直接用 `scripts\pack.ps1` 生成的归档。