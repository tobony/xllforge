# The `cargo xllforge` tool

Creates, builds, checks, describes, packages, installs and signs add-ins in any cargo project.
Building, describing, installing and signing need Windows; `new` and `exports` work everywhere.

```text
cargo install --git https://github.com/tobony/xllforge cargo-xllforge
```

Run the same command with `--force` to update. Rust 1.88 or later is needed for the
tool; the libraries need 1.82.

## Which add-in is used

The tool asks `cargo metadata`, so custom library names and target directories work.
Without `-p <package>` it takes the add-in whose directory you are in, or the only
add-in of the workspace. An add-in is a package with `crate-type = ["cdylib"]`.
Output goes to `dist/` in the workspace root, named after the package.

## new

```text
cargo xllforge new <name> [--xllforge-path <dir>]
```

Creates the directory `<name>` with `Cargo.toml`, `build.rs`, `.gitignore` and a
`src/lib.rs` with one function: `cargo xllforge new demo` gives `=DEMO.ADD(2,3)`.
It uses `cargo new`, so inside a workspace the add-in becomes a member, and outside a
git repository one is created.

The dependencies point to GitHub. `--xllforge-path` makes them point to a local
checkout instead, for working on xllforge itself.

## build

```text
cargo xllforge build [--release] [--target x64|x86|all] [--no-intellisense] [-p <package>]
```

Writes `dist/win-x64/<name>.xll` for 64-bit Excel and `dist/win-x86/<name>.xll` for
32-bit Excel. The default is both. If a Rust target is missing, the message contains
the `rustup target add` command to run.

Next to each XLL it writes `<name>.intellisense.xml`, the descriptions for
[argument help while typing](INTELLISENSE.md). For this it loads the XLL, as `describe` does.
`--no-intellisense` skips that.

## describe

```text
cargo xllforge describe [<file.xll>] [--format json|markdown|intellisense] [-o <file>] [-p <package>]
```

Prints the functions that a built add-in registers: worksheet name, category, description,
and name and description of each argument. Without a file it takes the XLL in `dist/` that has
the bitness of the tool, usually `win-x64`. Build it first.

| Format | Use |
|---|---|
| `json` (default) | For other programs |
| `markdown` | A function reference for your users |
| `intellisense` | The file that `build` writes, see [INTELLISENSE.md](INTELLISENSE.md) |

The tool loads the XLL in a separate process and calls `xlAutoOpen` with a stand-in for
Excel. So the result is what Excel would receive, for functions of `#[xl_fn]`, for those
registered by hand and for the `diagnostics` functions. It does not need Excel. Use it only
with add-ins you trust, because their code runs.

## exports

```text
cargo xllforge exports dist\win-x86\demo.xll --require xlAutoOpen,xlAutoFree12 --forbid-decorated
```

Prints the exported names. `--require` fails if a name is missing. `--forbid-decorated`
fails for names such as `_xlAutoOpen@0`, which Excel does not find.

## package

```text
cargo xllforge package [--no-build] [--no-intellisense] [-p <package>]
```

Builds both targets in release mode, checks the exports and writes one zip per target
and `SHA256SUMS` to `dist/`. The zips contain the files `LICENSE`, `LICENSE.md`,
`LICENSE.txt`, `LICENSE-MIT`, `LICENSE-APACHE` and `NOTICE` that exist in the package
directory or the workspace root, and an installer for users without cargo: `install.cmd`,
`uninstall.cmd`, their PowerShell scripts and `README.txt`. See [INSTALL.md](INSTALL.md).
The descriptions of `build` are included, unless `--no-intellisense` is given.
`--no-build` uses the files already in `dist/`.

## install, uninstall

```text
cargo xllforge install [-p <package>]
cargo xllforge uninstall [-p <package>]
```

`install` copies the XLL in `dist/` that matches Excel to `%APPDATA%\<package>` and makes
Excel load it at every start, like `install.cmd` in a release. It does not build. Close
Excel first. `uninstall` undoes it.

## sign

```text
cargo xllforge sign --thumbprint <sha1>
cargo xllforge sign --pfx cert.pfx          (password in XLLFORGE_PFX_PASSWORD)
```

Signs every XLL in `dist/` and verifies the signatures. Options: `--timestamp-url
<url>`, and `--no-verify` for self-signed test certificates. Run `package --no-build`
afterwards. Details: [RELEASING.md](RELEASING.md).

## Version information

The crate `xllforge-build` puts name, version and company into the XLL. Windows shows
them under Properties > Details. `new` sets this up; in an existing add-in, add:

```toml
[build-dependencies]
xllforge-build = { git = "https://github.com/tobony/xllforge" }
```

```rust
// build.rs
fn main() {
    xllforge_build::VersionInfo::new()
        .company_name("Example Ltd")
        .legal_copyright("© 2026 Example Ltd")
        .embed();
}
```

| Method | Default |
|---|---|
| `product_name` | Package name |
| `company_name` | `authors` without mail addresses; left out if empty |
| `file_description` | `description`, or else the package name |
| `legal_copyright` | Left out |
| `original_filename` | `<package name>.xll` |

- The version is always the package version. Windows also stores it as numbers, without
  a suffix such as `-beta.1`, which sets the pre-release flag instead.
- `rc.exe` is not needed, and the crate has no dependencies.
- For targets other than Windows MSVC, `embed` does nothing.
- A file can have only one version resource. Do not combine this with another crate
  that adds one, such as `winresource`.
