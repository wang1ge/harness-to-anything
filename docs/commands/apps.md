# `hta apps`（2026-12-11）

> 一句话：**当前装了什么、装到哪一级、现在有没有在跑**——唯一一处把包的元数据与运行时状态合起来看的地方。

## 1. 用法

```bat
hta apps [--pretty]
```

没有额外参数。只加载已安装的包（`%HTA_HOME%\apps` 或 `HTA_APPS`），不启动任何应用。

## 2. 输出结构

```json
{
  "apps": [
    {
      "app": "excel",
      "title": "Excel",
      "transport": "com",
      "layer": "L0",
      "version": "0.1.0",
      "running": true,
      "targets": [ "12345: 工作簿1 - Excel" ],
      "error": null,
      "ops": [ "excel.open:read", "excel.write:mutate", "..." ],
      "grants": { "fs": [ "C:\\work" ], "net": [] },
      "caps": { "excel.com": [ "com" ], "excel.picture": [ "com", "fs" ] },
      "recipes": [ { "task": "去重", "ops": [ "excel.open", "excel.dedupe" ], "note": "..." } ],
      "gotchas": [ "..." ],
      "limits": [ "..." ]
    }
  ]
}
```

| 字段 | 含义 |
| --- | --- |
| `app` / `title` / `version` | 包标识 |
| `transport` | 附着方式（`com` / `uia` / `clipboard`） |
| `layer` | 隔离层（`L0`/`L1`/`L2`），由包声明 |
| `running` | 此刻有没有已附着/可附着的目标 |
| `targets` | 正在运行的目标窗口，形如 `PID: 标题`；0 个就是空数组 |
| `ops` | 全部 op，冒号后是 tier，一眼看出哪些要 `-w`、哪些要 `--allow-destructive` |
| `grants` | 这个包被授予的文件系统/网络范围，形如 `{"fs":["C:\\work"],"net":[]}`；包没声明授权时是 `null` |
| `caps` | 每个 op 声明的能力（`com`、`fs`、`uia`、`clipboard`、`input`…） |
| `recipes` / `gotchas` / `limits` | 包的 K 组自描述：典型配方、坑、边界；空时为 `null` |

## 3. 常用查看方式

```powershell
# 只看 Excel 的 op 与 tier
hta apps | ConvertFrom-Json | % apps | ? app -eq 'excel' | % ops

# 看哪些 op 需要 destructive 授权
hta apps | ConvertFrom-Json | % apps | % ops | ? { $_ -like '*:destructive' }

# 目标到底认没认上（UIA 场景最常看）
hta apps | ConvertFrom-Json | % apps | ? app -eq 'uia' | % targets
```

## 4. 坑位

- `ops` 里的 tier 来自 `pack.json`，改代码不改包不会变——怀疑「明明支持却报没有这个 op」时，先确认装的是新包（`hta pack list` 的版本 + `hta doctor` 的 op 数）。
- `running:false` 不等于包坏了：Office/UIA 只有在目标进程存在时才为 true。
- 低完整性会话里 Excel 可能在 `targets` 里出现又消失（进程被降权/崩溃），此时用 `scripts\hta.cmd`（Medium 副本）看更准。