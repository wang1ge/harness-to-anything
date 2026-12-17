# Security policy

## What counts as a vulnerability here

`hta` runs with your user's permissions and drives real applications, so the interesting failures are
not only memory bugs:

- Escaping the permission model: a `read`-tier op that mutates state, a `mutate` op that runs without
  `--allow-write`, or a refusal that can be bypassed by another spelling of the same op.
- Escaping a client scope: a token registered for `--apps excel --allow read` reaching Word or
  `destructive` practice.
- Guard bypasses in `excel.com` / `ps.eval` (member allow-list, path guards, the banned-member list).
- Path traversal or overwrite through `path`-typed arguments, template directories, pack installation,
  pack signature/trust handling, or the MSI's environment entry.
- Token, audit-log or panic-file weaknesses: token readable by other users, audit lines forgeable or
  droppable, `panic` not enforced for a transport.
- Denial of service that keeps a host application alive in a modal state the user cannot dismiss.

Bugs that merely make an app slow or crash an Office document are ordinary bugs — report them as
issues. Features that are documented as inherently unsafe (`ps.eval`, `uia` unsafe typing, isolation
mode) are not vulnerabilities by themselves, but escaping their guards is.

## Reporting

Please **do not** open a public issue. Use GitHub's *Report a vulnerability* (Security → Advisories)
for this repository, or contact the maintainer directly. Include:

- `hta --version`, Windows version, and the affected pack/op;
- a minimal ops JSON or command that reproduces it;
- what you expected the permission model to do, and what actually happened;
- the `audit.jsonl` lines around the event, with tokens redacted.

We aim to acknowledge within a few days and to ship a fix or a documented mitigation within 30 days for
confirmed issues. Credit is given in the advisory unless you ask otherwise.

## Supported versions

Only the latest release receives security fixes while the project is pre-1.0.
