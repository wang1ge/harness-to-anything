## What changed

<!-- One paragraph. Link the task or issue if there is one. -->

## How it was verified

- [ ] `.\scripts\test.ps1` passes (all suites)
- [ ] New or updated tests cover the change
- [ ] If an op or pack changed: `.\scripts\pack.ps1` still signs, and the pack's `pack.json` params match the code

## Checklist

- [ ] Every op still refuses paths, and guarded escape hatches (`com`, `ps.eval`) still require an explicit permission
- [ ] No machine-specific values (user names, absolute paths, machine names, product keys) in code, docs or examples
- [ ] Docs updated where behaviour is visible to users (docs/commands, README)
- [ ] Commits are focused; the message says why, not only what
