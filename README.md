# hta — harness-to-anything

**English** · [简体中文](README.zh-CN.md)

**One JSON API for the Windows desktop.** `hta` lets an AI harness drive Excel, Word, PowerPoint,
Photoshop, browsers and any other Win32 app through a small, typed, permission-gated op set — instead
of guessing pixels or scraping a control tree.

```powershell
hta run task.json --allow-write      # a list of ops, one shot
hta call excel.write '{"range":"A1:B2","values":[["a",1],["b",2]]}' -w
```

```json
[
  { "op": "excel.open", "args": { "path": "report.xlsx" } },
  { "op": "excel.write", "args": { "range": "D2:D4", "values": [["=SUM(C2:C4)"]] } },
  { "op": "excel.calc", "args": { "range": "D2:D4" } },
  { "op": "excel.save", "args": {} },
  { "op": "excel.export_pdf", "args": { "path": "report.pdf" } }
]
```

## Why

A computer-use agent pays for the screen. Reading an Excel range through the object model costs a few
hundred tokens; seeing it costs tens of thousands — and the model still has to click the right cell.
`hta` keeps the *decisions* with the model and pushes the *mechanics* into deterministic ops:

| | screenshots | raw UI Automation | **hta** |
|---|---|---|---|
| average tokens per task | 9,301 | 287 | **792** |
| success on the 24-task suite | 4/6 | 3/4 | **24/24** |

Measured, not estimated — see [`docs/eval-three-baselines.md`](docs/eval-three-baselines.md). The
screenshot arm is ~11.7× more expensive per task than `hta` and fails a third of the time. Raw UIA is
cheap, but it cannot type into Word's editing surface and sees only a browser's chrome, not the page.

## What you can drive

Seven app packs ship in this repository, 91 ops total. Each op carries `tier` (read / mutate /
destructive), argument schema, example and a one-line description that `hta help` prints.

| pack | ops | highlights |
|---|---|---|
| `excel` | 25 | open/read/write/sort/dedupe/format/condformat/chart/pivot/filter/name/print/export_pdf, plus a guarded `com` escape hatch |
| `ps` | 18 | documents, layers, text, transform, selection, fill, place, canvas, adjustments, ExtendScript `eval` |
| `browser` | 17 | CDP over Edge/Chrome: navigate, form fill, tabs, eval, text extraction, screenshots |
| `uia` | 13 | generic UI Automation fallback: tree, find, click, type, read, keys, menu, wait, chat, launch |
| `word` | 8 | open/write/replace/find/read/save/export PDF |
| `ppt` | 8 | slides, text, shapes, images, notes, save/save-as, export |
| `clipboard` | 2 | read/write text with sequence numbers |

Applications talk to `hta` through one wire protocol over three transports: in-process, a named pipe
(`hta-v1`, for repeated calls that reuse warm Office processes) and HTTP (`POST /rpc`, for sandboxed or
remote clients). An MCP server (`hta mcp serve`) exposes the same surface as five tools.

## Install

Requirements: Windows 10/11 x64. Office / Photoshop / Edge / Chrome only matter for their own packs.
The release bundles its own runtime, so no separate .NET install is needed.

**From a release** — download from the Releases page and pick one:

| File | How |
| --- | --- |
| `hta-<version>.msi` | Double-click; installs into `%LOCALAPPDATA%\hta\app`, adds the user PATH entry, Start-menu shortcut and an uninstall entry. No admin rights. |
| `hta-<version>-win-x64.zip` | Unzip anywhere and run `hta.exe`, or `hta.exe install --source .` to put it on PATH. |

Both ship the CLI plus the 7 app packs under `apps\<id>\`. After installing, open a **new** terminal and
check:

```powershell
hta --version
hta apps          # 7 packs
hta doctor        # Office version, LibreOffice, daemon
```

Upgrading: uninstall the old MSI and install the new one (`msiexec /x` + `msiexec /i`), or unzip the new
zip over the old folder. Your state (`%LOCALAPPDATA%\hta\{apps,keys,audit.log,...}`) survives either way;
`hta uninstall --purge` removes it. Full walkthrough, paths and troubleshooting:
[`docs/install-from-release.md`](docs/install-from-release.md).

**From a build** (contributors):

```powershell
git clone <this repo>
cd hta
.\scripts\bootstrap.ps1          # fetches .NET SDK 10 into .tools\, then builds
.\scripts\hta.cmd doctor         # environment check
.\scripts\hta.cmd run examples\excel-basic.json --allow-write
```

**Building your own release** (MSI or zip):

```powershell
python scripts\build-msi.py --source artifacts\dist\hta-win-x64 --out artifacts\dist\hta-0.9.0.msi
```

`scripts\publish.ps1 -SelfContained` produces the directory both the zip and the MSI are built from;
`hta install`, `hta upgrade` and `hta autostart on` cover the same ground from the CLI.

## Documentation

| Start here | |
|---|---|
| [`docs/dev-setup.md`](docs/dev-setup.md) | build, test, run, troubleshoot |
| [`docs/commands/`](docs/commands/README.md) | every command, flag, exit code and environment variable |
| [`docs/app-packs.md`](docs/app-packs.md) | pack format, op metadata, signing, install |
| [`docs/adapter-authoring.md`](docs/adapter-authoring.md) | write your own adapter |
| [`docs/excel-com.md`](docs/excel-com.md), [`docs/word-ppt-verify.md`](docs/word-ppt-verify.md), [`docs/uia-adapter.md`](docs/uia-adapter.md), [`docs/browser.md`](docs/browser.md) | per-pack deep dives and COM/UIA quirks |
| [`docs/benchmarks.md`](docs/benchmarks.md) | 138 end-to-end tasks + 62 widened cases, with token costs |
| [`docs/eval-three-baselines.md`](docs/eval-three-baselines.md) | hta vs raw UIA vs screenshots: cost, success, curve |
| [`docs/product-design.md`](docs/product-design.md) | why the op model, and what is deliberately out of scope |

Examples live in [`examples/`](examples/README.md): `excel-basic.json`, `word-basic.json`,
`ppt-basic.json`, `uia-basic.json`, plus 200+ benchmark tasks across `examples/benchmarks`, `examples/bench-excel` and `examples/bench-wide`.

## Safety model

Desktop automation is destructive by nature, so the defaults are conservative:

- **Three tiers.** `read` runs freely; `mutate` requires `--allow-write`; `destructive` requires
  `--allow-destructive`. Refusals name the missing flag instead of failing silently.
- **Guarded escape hatches.** `excel.com` / `ps.eval` can reach anything the app can; they are tiered,
  allow-listed by member name, and refuse `Run`/`ExecuteExcel4Macro`/`Shell`/`SendKeys`/`Quit`.
- **Audit + panic.** Every op is written to `%HTA_HOME%\audit.jsonl`; `hta panic` makes all ops refuse
  until cleared.
- **Identity per client.** `hta client add` issues scoped tokens: a client sees only its packages and
  only up to its tier.
- **Path and capability guards** on file-writing ops; overwrite and dirty-document cases require
  explicit flags.
- **Optional user isolation**: ops can run as a separate local account so the agent never inherits your
  desktop session. See [`docs/user-isolation.md`](docs/user-isolation.md).

`hta` does not call cloud services. Model calls, if any, are made by the harness that drives it.

## Project status

`0.9.0` — a Windows-only preview that is already used daily. The test suite is 294 checks; CI builds
and runs it on every push. The op surface is stable enough to script against, but pins and breaking
changes are still possible before 1.0.

Known gaps: no Linux/macOS support; browser automation needs Edge/Chrome with CDP; some Photoshop
operations remain in `ps.eval`; the MCP server exposes ops but not the full CLI.

## Contributing

Issues and pull requests are welcome — see [`CONTRIBUTING.md`](CONTRIBUTING.md). Run
`scripts\verify-all.ps1` before a release-size change; `scripts\build.cmd -Test` before any commit.

## License

MIT — see [`LICENSE`](LICENSE).
