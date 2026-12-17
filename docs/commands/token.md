# `hta token`（2026-12-14）

> 一句话：**看或换「服务端那一枚 token」**——只在没有 `clients.json` 的单 token 模式下才是真正的门禁；登记过客户端以后，真正管事的是 `hta client` 发的那些 token。

## 1. 用法

```bat
hta token show
hta token rotate
```

`show`/`get` 读 `%HTA_HOME%\token` 打印到 stdout；文件不存在时报：

```
还没有 token 文件（C:\Users\<你>\AppData\Local\hta\token）。跑一次 serve 会自动生成。
```

`rotate`/`new` 生成新的一枚（24 字节随机、URL 安全 base64），覆盖写回 `%HTA_HOME%\token`，然后：

```
服务端 token 已换新。没有 clients.json 时所有调用方都用这一枚；正在跑的 serve 手里还是旧的，要重跑一次 serve 才生效。
```

新值只在 stdout 打印这一次，stdout 就是 token 本身（方便 `hta token rotate > token.txt`）。

## 2. 什么时候该换

- **怀疑旧 token 泄漏**：换掉以后，所有还在用旧值的管道/HTTP 调用方立刻被拒。
- **换机器/换人**：直接删掉 `%HTA_HOME%\token` 再跑一次 `serve` 也行，效果一样。
- 已经登记过客户端（`clients.json` 存在）时，服务端这枚 token **根本不在名单里**，换它对已登记的调用方没影响——这时该换的是具体客户端：`hta client rotate <名字>`（见 [`client.md`](client.md)，那条立刻生效、不用重启）。

## 3. 生效范围与坑

- `serve` 启动时把 token 读进 `WireRouter`，**正在跑的那一份不会被热更新**：`rotate` 之后要重跑 `hta serve`。管道/HTTP 客户端下一次连上来用的是它们自己手里的 token，所以重跑 serve 前它们会一直被旧值拒。
- 文件是明文，靠 `%LOCALAPPDATA%` 的用户 ACL 保护；别把它提交进仓库或塞进日志。`clients.json` 里的客户端 token 同样是明文。
- `rotate` 不检查 serve 是否在跑，也不会通知它；要是想「换完立刻全员掉线」，就换完手工重启一次 serve。
- 这套 token 是**能力门禁**，不是身份认证：它回答「你有权调这些 op 吗」，不回答「你是哪个进程」。要后者用 `hta serve --caller-check require`（见 [`serve.md`](serve.md) §4）。

## 4. 实现位置

- `src/Hta.Core/Clients.cs`：`Clients.RotateServerToken()`（写 `HtaPaths.TokenFile`）、`Clients.Rotate(name)`（客户端画像）。
- `src/Hta.Cli/Program.cs`：`CmdToken`（`show`/`get`、`rotate`/`new`），dispatch 在 `"client" => CmdClient(rest)` 后面。
- 测试：`token rotate：服务端那枚写进 token 文件，两次不一样`。
