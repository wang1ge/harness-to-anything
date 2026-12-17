# `hta client`（2026-12-11）

> 一句话：**给每个调用方发一个 token + 一份权限画像**——有了它，管道/HTTP 就不再是「单一全权 token」，而是按客户端收窄。

## 1. 用法

```bat
hta client list
hta client add <名字> [--apps excel,word] [--allow read|mutate|destructive]
hta client rotate <名字>
hta client rm <名字>
```

## 2. 三个子命令

### `list`

没有登记时：

```
(还没有登记客户端，当前是单 token 全权模式；用 hta client add <名字> --apps excel --allow read 收紧)
```

有登记时打印 `{"clients":[{"name":"mcp","apps":["excel"],"allow":"read"}]}`。

### `add`

```bat
hta client add mcp --apps excel --allow read
```

- token **只打印这一次**到 stdout（其余说明走 stderr），丢了只能 `rm` 后重加。
- `--apps` 省略 = 不限制包；`--allow` 省略 = 跟随服务端上限。
- stderr 提示形如「客户端 mcp 已登记（apps=excel，allow=read）。token 只显示这一次，交给对应客户端：」。

### `rm` / `remove`

```bat
hta client rm mcp
```

不存在时报「没有叫 mcp 的客户端」并返回退出码 1；成功打印「已删除 mcp」。


### `rotate`（2026-12-14）

```bat
hta client rotate mcp
```

换一枚新 token，`apps`/`allow` 原样保留。**旧 token 立刻失效**：`serve` 每一次请求都会重读 `clients.json`（`WireRouter.CurrentClients`），所以不用重启；文件读坏了或读出来是空表时仍然用上一份，不会因为读失败就放宽成单 token 模式。新 token 只打印一次，其余说明走 stderr：

```
客户端 mcp 换了新 token，旧 token 立刻失效（正在跑的 serve 每次请求都会重读 clients.json，不用重启）。
新 token 只显示这一次：
<64 位 hex>
```

名字不存在时打印「没有叫 mcp 的客户端」并返回退出码 1。

## 3. 生效方式

- 客户端把拿到的 token 放进请求（`--token` 或 `HTA_TOKEN`），或 HTTP 的 `X-HTA-Token` 头。
- `clients.json` 每次请求都重读（`WireRouter.CurrentClients`），`hta client add / rotate / rm` **立刻生效，不用重启 serve**；文件读坏或读成空表时退回上一份，不会放宽。
- 有 `clients.json` 时，未登记的 token 一律被拒：「token 未登记。运行 hta client add <名字> 生成一个，或用 hta client list 查看」。
- 权限取两者更小：客户端画像的 `allow` 与服务端 `--allow` 上限。

## 4. 坑位

- 一旦有了 `clients.json`，**老的单一 token 就不再生效**（它不在名单里）；升级前先给自己登记一个。
- `apps` 名单是「能加载的包」，不是「能用的 op」；op 级授权仍由 tier 与 `--allow-*` 决定。
- token 存在 `clients.json` 里是明文（本机文件权限保护），别把它贴进日志或提交进仓库。