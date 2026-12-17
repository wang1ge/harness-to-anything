# `hta help`（2026-12-11）

> 一句话：**在写 `run` 文件之前先把 op 的 tier、layer、参数示例查出来**——比翻 `pack.json` 快，也比记文档可靠。

## 1. 用法

```bat
hta help                :: 命令总览 + 所有 app 的 JSON
hta help <app>          :: 该包全部 op 的清单
hta help <app.op>       :: 单个 op 的详情（含 example）
```

## 2. 三种输出

不带 topic：打印命令总览文本，再跟一段 `{"apps":[...]}`（与 `hta apps` 同源，只是轻量）。

`hta help excel`：

```json
{
  "app": "excel",
  "title": "Excel",
  "transport": "com",
  "version": "0.1.0",
  "ops": [ { "op": "excel.read", "tier": "read", "layer": "L0", "desc": "…" } ]
}
```

`hta help excel.read`（实测）：

```json
{"op":"excel.read","tier":"read","layer":"L0","desc":"读一块区域，返回行优先二维数组。range 如 A1:C10；sheet 缺省用活动工作表；book 缺省用活动工作簿","example":"{\"op\":\"excel.read\",\"args\":{\"range\":\"A1:C10\"}}"}
```

带 `params` 的 op 会多出 `"params": {…}` 字段。

## 3. 错误信息

- 未知包：「没有应用 {app}。可用：…」
- 未知 op：「{app} 没有 op {op}。可用：…」

两条都把**可用项列全**，直接照着改。

## 4. 坑位

- `example` 是**字符串**（里面装了一段 JSON），不是对象；脚本里要二次解析。
- `help` 只反映**已安装的包**，不读源码里的 `pack.json`。改完包没重装，这里看不出新增的 op。
- `layer` 是这条 op 的隔离要求（`L0`/`L1`/`L2`），与 `tier`（授权档）是两件事，别混。