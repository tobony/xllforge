# Releasing

The commands below are for this repository. In your own add-in project, use
`cargo xllforge` instead of `cargo xtask`; see [TOOL.md](TOOL.md).

## Package

On Windows:

```text
cargo xtask package
```

This builds both targets in release mode, checks the exports and writes to `dist/`:

- `win-x64/xllforge-hello.xll` and `win-x86/xllforge-hello.xll`
- `xllforge-hello-<version>-win-x64.zip` and `...-win-x86.zip`, with the licences
- `SHA256SUMS` for the four files above

Use `-p <package>` for another add-in in the workspace.

The XLL links the Visual C++ runtime dynamically. A PC without `VCRUNTIME140.dll`
of the same bitness cannot load it. Test on a clean PC, or build with
`RUSTFLAGS=-Ctarget-feature=+crt-static`.

## Sign

Signing changes the XLL, so package again afterwards without rebuilding:

```powershell
cargo xtask package
cargo xtask sign --thumbprint <sha1>     # certificate in the Windows store or on a token
cargo xtask package --no-build
```

With a PFX file, use `--pfx <file>` and put the password in the environment variable
`XLLFORGE_PFX_PASSWORD`. The tool never prints or stores it. signtool accepts it only as an
argument, though, so other processes of the same user can see it while signtool runs.
Prefer `--thumbprint` on shared machines.

`sign` uses SHA-256 with an RFC 3161 timestamp, so the signature stays valid after the
certificate expires. It then verifies each file. It takes the newest signtool.exe of
the Windows SDK; set `SIGNTOOL` to use another. The timestamp server is DigiCert's
unless you pass `--timestamp-url`.

## Why Excel blocks downloaded XLLs

An XLL is native code with the full rights of the user, so Excel blocks XLLs from
untrusted locations by default. Windows marks downloaded files and mail attachments
with their origin (the "mark of the web"), and Excel checks that mark.

**Signing alone does not lift the block.** It shows who published the file and lets
users or administrators trust that publisher.

What users can do, after checking that the file is genuine:

- **One file:** right-click it, choose Properties, tick Unblock on the General tab. Or
  run `Unblock-File .\xllforge-hello.xll`. Unblock the zip *before* extracting it, or
  the extracted files may be marked too.
- **A publisher:** unblock the first file as above, then add the publisher as a
  [trusted publisher](https://support.microsoft.com/en-us/topic/87b3d5a3-b68c-4023-87c4-7cc78a44d7ed).
  Later add-ins signed with the same certificate then load. This needs a signed XLL.
- **A folder:** File > Options > Trust Center > Trust Center Settings > Trusted
  Locations. Every file in that folder is trusted, so keep it narrow.

Organisations can manage these settings by policy, which may override the user's.
Source: [Excel is blocking untrusted XLL add-ins by default](https://support.microsoft.com/en-us/topic/excel-is-blocking-untrusted-xll-add-ins-by-default-1e3752e2-1177-4444-a807-7b700266a6fb).

## Self-signed certificate, for local testing only

This tests the signing steps on your own machine. Never distribute files signed this
way, and never ask users to trust such a certificate.

```powershell
$cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject 'CN=xllforge local test' -CertStoreLocation Cert:\CurrentUser\My
# Verification fails unless the certificate is trusted. Windows asks for confirmation.
$file = Join-Path $env:TEMP 'xllforge-test.cer'
Export-Certificate -Cert $cert -FilePath $file
Import-Certificate -FilePath $file -CertStoreLocation Cert:\CurrentUser\Root

cargo xtask sign --thumbprint $cert.Thumbprint

# Clean up
Remove-Item "Cert:\CurrentUser\Root\$($cert.Thumbprint)", "Cert:\CurrentUser\My\$($cert.Thumbprint)", $file
```

## Publish

1. Run [all test layers](TESTING.md), including real Excel in both bitnesses.
2. Set `version` in the root `Cargo.toml` and commit, including `Cargo.lock`.
3. Push a tag `v<version>`. The release workflow fails if it does not match.

`.github/workflows/release.yml` tests, packages, signs and creates the GitHub Release
with both zips and `SHA256SUMS`. To check a download, run
`sha256sum --ignore-missing -c SHA256SUMS` or compare with `Get-FileHash`.

Signing runs only if both repository secrets exist; otherwise the release is unsigned:

| Secret | Content |
|---|---|
| `SIGNING_PFX_BASE64` | `[Convert]::ToBase64String([IO.File]::ReadAllBytes('cert.pfx'))` |
| `SIGNING_PFX_PASSWORD` | Password of the PFX |

The PFX is decoded to the runner's temporary directory and deleted after signing.
Publicly trusted certificates issued today usually keep their key on a hardware token
or in a cloud service and cannot be exported as a PFX. In that case replace the
signing step with the provider's own.
