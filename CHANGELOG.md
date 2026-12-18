# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project adheres to
[Semantic Versioning](https://semver.org/spec/v2.0.0.html) from 1.0 onward.

## [Unreleased]

### Added

- **Release bundles the app packs**: `scripts/publish.ps1` now builds the seven packs (`pack.ps1 -Release
  -NoSign`) and copies them under `apps\<id>\` next to the CLI, so a zip or MSI is usable right after
  installing — no separate pack download. `hta install` copies `apps\` into the state directory, drops
  packs the release no longer ships, and keeps them out of `install.json`.
- **`docs/install-from-release.md`**: end-user install guide (MSI / zip), install locations, verification,
  upgrade and uninstall, and troubleshooting; README links it from "Install".
- `hta upgrade` now appears in `hta --help`.

### Changed

- Release workflow publishes self-contained (`-SelfContained`), so the download needs no .NET runtime.
  The MSI is verified by an administrative install before upload.

## [0.9.0] — 2026-12-17

First public preview. Windows 10/11 x64 only.

### Added

- **One wire protocol, three transports**: in-process execution, a named pipe (`hta-v1`) for repeated
  calls that reuse warm Office processes, and HTTP (`POST /rpc`) for sandboxed or remote clients, plus
  an MCP server (`hta mcp serve`) exposing five tools.
- **Seven app packs, 91 ops**: Excel (25), Photoshop (18), browser via CDP (17), generic UI Automation
  (13), Word (8), PowerPoint (8), clipboard (2). Each op carries tier, layer, parameter schema, example
  and capability tags in its `pack.json`.
- **Permission model**: `read` / `mutate` / `destructive` tiers with explicit flags, per-client tokens
  scoped to packages and tiers, capability and path guards, an append-only audit log, and a `panic`
  kill switch.
- **Pack toolchain**: build, sign (ECDSA), verify, trust, revoke, install from a directory, URL, or
  remote index; adapters load in isolated assembly contexts.
- **Orchestration**: recipes with argument injection, per-app grants, rollback, resume-from-failure,
  idempotent steps, nesting limits; the runner daemon executes queued jobs from a shared queue.
- **Distribution**: `hta install` / `uninstall` / `upgrade` (signed release manifest, SHA-256 check,
  directory rollback), optional login autostart, and a user-level MSI built by `scripts/build-msi.py`.
- **Optional user isolation**: ops can run under a separate local account with its own desktop session.
- **Quality gates**: 294 unit/integration checks, 138 end-to-end benchmark tasks (plus 62 widened
  cases), `scripts/verify-all.ps1` running build → test → pack → sign → install → self-check → benches.
- **Measured baselines**: 24-task comparison of `hta` vs raw UI Automation vs screenshots, with token
  cost, success rate, and a cost/success curve (see `docs/eval-three-baselines.md`).

### Known limitations

- Windows only; no Linux/macOS support.
- Browser automation needs Edge or Chrome with a CDP endpoint.
- Some Photoshop operations remain reachable only through `ps.eval`.
- The MCP server exposes ops, not the full CLI surface.

[Unreleased]: https://github.com/wang1ge/harness-to-anything/compare/v0.9.0...HEAD
[0.9.0]: https://github.com/wang1ge/harness-to-anything/releases/tag/v0.9.0
