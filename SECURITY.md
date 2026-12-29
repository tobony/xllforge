# Security policy

## Reporting a vulnerability

Please report security problems privately, not in a public issue:

1. Open <https://github.com/tobony/xllforge/security/advisories/new>
   (Security > Advisories > Report a vulnerability).
2. Describe the problem, the affected version or commit, and how to reproduce it.

You can expect a first answer within 7 days. xllforge is maintained by one
person, so fixes are made on a best-effort basis. A fix is published together
with an advisory that credits the reporter, unless you prefer otherwise.

## Supported versions

xllforge is pre-1.0. Only the latest commit on `main` and the latest release
receive fixes.

## Scope

In scope: the crates in this repository, the `cargo xllforge` tool, and the
install scripts that the tool puts into release packages.

Out of scope: Microsoft Excel itself, and add-ins that other people build with
xllforge. Report those to their vendors.

## What the project does

- Add-ins built with xllforge contain no third-party code besides the Rust
  standard library. The procedural macro's dependencies run at build time only.
- The runtime crates make no network connections and do not read or write files.
- Dependency versions are fixed in `Cargo.lock`, and updates are proposed
  automatically and pass CI before they are merged.
- GitHub Actions are pinned to commit hashes, and workflows run with read-only
  permissions unless a job needs more.
- Each release carries SHA-256 checksums and a CycloneDX SBOM.
- The repository is checked weekly by OpenSSF Scorecard.

Not yet in place: releases signed with a publicly trusted certificate, branch
protection on `main`, and an independent security audit.
