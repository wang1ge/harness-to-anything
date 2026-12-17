# `hta call`（2026-12-11）

> 一句话：**临时试一个 op**，不写文件、不留任务脚本——查参数、验证某个 COM 成员、看返回结构时最快。

## 1. 用法

```bat
hta call <app.op> ["<argsJson>"] [旗标]
```

```bat
hta call excel.info
hta call excel.read "{\"range\":\"A1:C10\"}"
hta call clipboard.write "{\"text\":\"hello\"}" -w --pretty
```

无参数时打印用法：「用法: hta call <app.op> [argsJson]」。

## 2. 参数

- 第一个位置参数是 `<app.op>`，例如 `excel.open`、`uia.tree`。
- 第二个位置参数（可选）是 args 的 JSON 对象；不是合法 JSON 时报「参数不是合法 JSON：…」。
- 不给 args 等价于 `{}`。
- 全局旗标同 [`run.md`](run.md)：`--allow-write` / `--allow-destructive` / `--dry-run` / `--keep-open` / `--via-*` / `--url` / `--token` / `--pretty` / `--no-spill`（`--apps` 在这里不生效；大结果默认落盘，见 [`run.md`](run.md) §4）。

## 3. 输出

与 `run` 同构，只是 `results` 里只有一条：

```json
{
  "ok": true,
  "results": [ { "i": 0, "status": "ok", "op": "excel.info", "data": { "book": "工作簿1", "sheets": ["Sheet1"] }, "ms": 412 } ],
  "cost": { "ms": 412, "ops": 1, "failed": 0, "layer": "L0", "estTokens": 96 }
}
```

退出码：成功 0；op 失败 2；用法错误 1。

## 4. 什么时候用它、什么时候别用

| 场景 | 建议 |
| --- | --- |
| 试某个参数拼得对不对 | `hta call` |
| 试 `excel.com` 的一条成员链 | `hta call excel.com '{"steps":[...]}'`，先看能不能取到 |
| 要连着做好几步 | 写任务文件用 `hta run` → [`run.md`](run.md)，别连环 call（每 call 都是一次附着） |
| 要复现基准里的失败 | 用 `bench.ps1 -Only NN` 跑原文件，环境更接近 |

## 5. 坑位

- args 走**命令行**，Windows 下引号要转两层：`cmd` 里 `\"`，PowerShell 里用单引号包整体再转内部双引号。
- 中文参数在旧控制台可能乱码；`chcp 65001` 或把脚本存 UTF-8 再跑。
- 与 `run` 一样，相对路径以当前工作目录为基准。
- 想让它只打印某一层结果，用 `--pretty` 配合 `| ConvertFrom-Json` 取字段，别用文本截取。