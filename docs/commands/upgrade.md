# `hta upgrade` —— 在线升级

```powershell
hta upgrade --check                      # 只查：装的是哪版、源上是哪版、有没有新的
hta upgrade                              # 有新版就下载、校验、安装
hta upgrade --check --from D:\feed        # 从本地目录（或 http 地址）当源
hta upgrade --force                       # 同版本也重装（修坏了的时候用）
hta upgrade --allow-unsigned              # 源上的发布说明没有签名时放行（只该用在自建源）
```

## 源里有什么

`--from` 指向一个目录或 `https://…` 基址，里面两样东西：

```json
// release.json
{
  "schema": 1,
  "product": "hta",
  "version": "0.9.0",
  "file": "hta-0.9.0-win-x64.zip",
  "sha256": "…64 位小写十六进制…",
  "size": 246853,
  "releasedAt": "2026-12-06T00:00:00+08:00",
  "notes": "给人看的更新说明",
  "minVersion": "0.0.0"
}
```

- `hta-0.9.0-win-x64.zip` 就是 `scripts\publish.ps1` 出来的发布目录打包；
- `release.json.sig` 可选：`hta pack` 的私钥对 `release.json` 原文签的 ECDSA 签名，`hta pack trust` 里信任的公钥能验；
- 没有签名时默认拒绝，`--allow-unsigned` 才放行，并会在输出里明说「没验签名」；
- `minVersion` 是能直接升到这一版的最低版本，低于它要先用旧源逐级升（当前只做提示）。

## 它做了什么

1. 取 `release.json`，验产品名、版本号、包名与摘要格式；
2. 下包（本地路径直接读）→ 校验 `sha256` 与 `size`，对不上立刻停；
3. 解压到临时目录（顶层如果是单个目录，自动剥掉这一层）；
4. 把现有 `%LOCALAPPDATA%\hta\app` 改名为 `app.bak`；
5. 新文件铺进去，逐个核对大小与哈希，写 `install.json`；
6. 成功 → 删 `app.bak`；失败 → 删新目录、把 `app.bak` 改回来。

失败回滚是**整目录级别**的：不会出现一半新一半旧的安装。

## 版本判定

- 装过：读 `%LOCALAPPDATA%\hta\install.json`；
- 没装过、或清单在但 `hta.exe` 已经被人手工删了：当成 `0.0.0`（否则会一直说「已是最新」，想重装都装不上）；
- 版本比较按数字段比，`0.9.0-beta` 比 `0.9.0` 旧。

`--check` 输出：

```json
{"installed":"0.8.0","available":"0.9.0","newer":true,"size":246853,
 "releasedAt":"2026-12-06T00:00:00+08:00","notes":"…"}
```

`--json` 对 `--check` 与升级本身都生效。

## 常见报错

| 报错 | 意思 |
| --- | --- |
| 没有签名 | 源上缺 `release.json.sig`；自建源加 `--allow-unsigned`，正式源该补签名 |
| 摘要不符 | 包被改过或传坏了，重新发布 |
| 已经是最新版本（0.9.0 ≥ 0.9.0） | 同版本；要重装加 `--force` |
| 新版要求至少 … | `minVersion` 没满足，先升到中间版本 |

## 和 MSI 的关系

MSI（`scripts\build-msi.py`）只管**首次安装与卸载**；版本升级走 `hta upgrade`，两者装到同一个位置（`%LOCALAPPDATA%\hta\app`），互不冲突。MSI 装完再 `hta upgrade` 一次就能到最新版。

## 实现位置

- 版本比较、清单、下载、校验、回滚：`src\Hta.Core\Upgrade.cs`；
- 命令：`src\Hta.Cli\Program.cs` 的 `CmdUpgrade`；
- 用例：`tests\Hta.Tests\Program.cs` 的 `UpgradeTests`（版本比较、发布说明校验、本地源端到端、签名往返、清单过期）。
