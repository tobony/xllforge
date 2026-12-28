# xllforge

Build native Excel XLL add-ins in Rust.

xllforge turns Rust functions into worksheet functions for 32-bit and 64-bit
desktop Excel on Windows. The result is a single `.xll` file with no .NET runtime
and no COM registration.

**Scope:** synchronous worksheet functions (UDFs), MSVC targets, stable Rust.
**Out of scope:** async functions, RTD, ribbon, task panes, object handles.

## Status

Early development; nothing is released yet.

| Part | State |
|---|---|
| Unit tests, layout checks for both targets | Run on any OS |
| Undecorated export names, x64 and x86 | Checked with `lld-link` only, see [ABI notes](docs/ABI-NOTES.md) |
| Mock host tests | Written, not yet run on Windows |
| Tests in real Excel | Written, not yet run |
| `#[xl_fn]` macro | Planned |
| Signing and GitHub releases | Written, not yet run |

## Quick start

You need Windows, [Rust](https://rustup.rs) and the Visual Studio C++ build tools
with the Windows SDK. `rust-toolchain.toml` selects the toolchain and both targets.

```powershell
cargo xtask build --release      # dist\win-x64 and dist\win-x86
cargo xtask mock-test            # tests without Excel
```

In Excel, choose File > Options > Add-ins > Excel Add-ins > Go > Browse and pick the
`.xll` that matches the bitness of Excel (File > Account > About Excel). Then try:

```text
=XF.ADD(2,3)        5
=XF.HELLO("Rust")   Hello, Rust!
=XF.SEQ(3)          1, 2, 3 in a column
```

The add-in source is [examples/hello](examples/hello/src/lib.rs). Run
`cargo xtask help` for all commands.

## Documentation

- [Design contract](docs/DESIGN.md)
- [Testing](docs/TESTING.md)
- [Packaging, signing and releasing](docs/RELEASING.md)
- [ABI notes](docs/ABI-NOTES.md)

## License

Licensed under either of [Apache License 2.0](LICENSE-APACHE) or
[MIT License](LICENSE-MIT), at your option. See [NOTICE](NOTICE) for credits.

Microsoft and Excel are trademarks of the Microsoft group of companies. This project
is not affiliated with Microsoft.
