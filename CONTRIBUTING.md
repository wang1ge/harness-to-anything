# Contributing

Thanks for taking a look. This project drives real desktop applications, so the bar for tests and for
saying "done" is higher than for a library.

## Ground rules

- **Every change lands with a commit** that explains *why*, not only *what*. One logical change per
  commit; do not mix a refactor with a behaviour change.
- **Every change lands with a test or an updated test.** Bug fixes get a regression test that fails
  before the fix.
- **Nothing is "done" until the suite is green** locally: `scripts\build.cmd -Test`.
- Desktop-touching changes (Excel / Word / PowerPoint / Photoshop / UIA / browser) additionally need the
  relevant benchmark to pass — see below.
- Be honest in `docs/`: if a behaviour is a workaround, write it down next to the code that does it.

## Getting set up

```powershell
git clone https://github.com/wang1ge/harness-to-anything.git
cd hta
.\scripts\bootstrap.ps1        # .NET SDK 10 into .tools\, then build
.\scripts\test.ps1             # 294 checks
```

If you already have a .NET 10 SDK on `PATH`, set `HTA_SKIP_SDK=1` when calling `bootstrap.ps1`, or just
run `.\scripts\build.cmd -Test`; the scripts fall back to the system SDK when `.tools\dotnet` is absent.

Details, including the four environment variables the build scripts set for you and why, are in
[`docs/dev-setup.md`](docs/dev-setup.md).

## Test layers

| command | what it covers | time |
|---|---|---|
| `scripts\test.ps1` | 294 unit/integration checks, no desktop needed | ~40 s |
| `scripts\test.ps1 excel` | one suite (substring match on suite name) | seconds |
| `scripts\test-orch.ps1` | orchestration semantics: recipes, rollback, resume, per-app grants | ~2 s |
| `scripts\bench-excel.ps1 [n]` | 32 Excel end-to-end tasks | ~32 s |
| `scripts\bench-wide.ps1 [n]` | 30 widened tasks across Word/PPT/clipboard/UIA/browser | ~30 s |
| `scripts\bench.ps1` | 138 end-to-end tasks, all packs | 4–6 min |
| `scripts\verify-all.ps1` | build → test → pack → sign → install → self-check → 138 benches → op list | 25–30 min |

Benchmarks launch real applications and move the mouse and keyboard. Close unsaved work first; the
harness snapshots and restores what it can, but it cannot undo your own hand edits.

## Adding an op

1. Add the handler in the adapter (`src\Hta.<App>\<App>Adapter.cs`) and route it in `Dispatch`.
2. Add its metadata to the pack's `pack.json`: `tier`, `layer`, `desc`, `params`, `example`, `caps`,
   `paths`. The pack schema and the review checklist are in [`docs/app-packs.md`](docs/app-packs.md).
3. Add a unit test that at least asserts the source contract (routing, guard text) and, where possible,
   a driver-level test with a fake args object.
4. Add an end-to-end case under the matching `examples\bench-*\` directory and run that benchmark.
5. Update `docs\` for the package (`excel-com.md` for Excel, etc.) if there is a new quirk.

Ops that can execute arbitrary code, exit the host application, or click through security prompts are
not acceptable as first-class ops. If a capability needs raw access, put it behind a guarded escape
hatch (`excel.com`, `ps.eval`) with an explicit allow-list and a `destructive` tier.

## Coding conventions

- C# with nullable enabled; no `dynamic`, no reflection over COM unless the adapter already does.
- Comments explain *why*. A workaround carries the observed HRESULT or the failing scenario.
- PowerShell scripts must be saved as **UTF-8 with BOM** (Windows PowerShell 5.1 otherwise reads the
  Chinese comments as GBK and fails to parse), `.cmd` files as CRLF + ASCII, and JSON as UTF-8 without
  BOM. `scripts\test.ps1` enforces the BOM rule.
- Keep the op surface small. A new op is a permanent promise; `*.com`/`ps.eval` cover the long tail.

## Pull requests

- Target `master`, keep the diff focused, and describe the user-visible effect.
- Paste the commands you ran and their result (`294 PASS`, benchmark numbers) in the description.
- If your change touches the wire protocol, permission tiers, signing, or the install path, call that
  out explicitly — those need a second pair of eyes.

## Reporting bugs

Include: `hta doctor` output, the exact ops JSON, `%HTA_HOME%\audit.jsonl` tail, and the application
version. For COM failures the HRESULT matters (`0x800A03EC`, `0x8001010A`, …); for UIA failures a
`uia.tree` dump of the window does.
