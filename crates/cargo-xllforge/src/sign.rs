//! Authenticode signatures with signtool.exe of the Windows SDK.

use std::ffi::OsStr;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::Command;

use crate::Result;

/// Signs every XLL in `dist`. `program` is only used in messages.
pub fn sign(
    dist: &Path,
    program: &str,
    pfx: Option<String>,
    thumbprint: Option<String>,
    timestamp_url: &str,
    verify: bool,
) -> Result {
    let mut credentials: Vec<String> = match (pfx, thumbprint) {
        (Some(file), None) => vec!["/f".into(), file],
        (None, Some(sha1)) => vec!["/sha1".into(), sha1.replace(' ', "")],
        _ => return Err("sign needs exactly one of --pfx and --thumbprint".into()),
    };
    if credentials[0] == "/f" {
        // signtool accepts a PFX password only as an argument. It is never
        // printed: errors below name the file, not the command line.
        if let Ok(password) = std::env::var("XLLFORGE_PFX_PASSWORD") {
            credentials.extend(["/p".into(), password]);
        }
    }
    let files = signable_files(dist)?;
    if files.is_empty() {
        return Err(format!(
            "no .xll files in {}: run `{program} build --release` first",
            dist.display()
        ));
    }
    let signtool = find_signtool()?;
    for file in &files {
        let run = |step: &str, args: &[&OsStr]| {
            let status = Command::new(&signtool)
                .args(args)
                .arg(file)
                .status()
                .map_err(|e| format!("cannot run {}: {e}", signtool.display()))?;
            match status.success() {
                true => Ok(()),
                false => Err(format!("signtool {step} failed for {}", file.display())),
            }
        };
        let mut args: Vec<&OsStr> = ["sign", "/fd", "SHA256", "/td", "SHA256", "/tr"]
            .map(OsStr::new)
            .to_vec();
        args.push(timestamp_url.as_ref());
        args.extend(credentials.iter().map(OsStr::new));
        run("sign", &args)?;
        // /pa: the policy for files; /tw: a missing timestamp is a failure.
        // `--no-verify` exists for self-signed test certificates, whose chain
        // is untrusted by design. Never use it for a release.
        if verify {
            run("verify", &["verify", "/pa", "/tw"].map(OsStr::new))?;
            println!("signed and verified {}", file.display());
        } else {
            println!("signed (NOT verified) {}", file.display());
        }
    }
    Ok(())
}

pub fn signable_files(dir: &Path) -> Result<Vec<PathBuf>> {
    let mut files = Vec::new();
    for path in list(dir)? {
        if path.is_dir() {
            files.extend(signable_files(&path)?);
        } else if path.extension().is_some_and(|e| e == "xll") {
            files.push(path);
        }
    }
    Ok(files)
}

/// Sorted directory entries; empty when the directory does not exist.
fn list(dir: &Path) -> Result<Vec<PathBuf>> {
    if !dir.exists() {
        return Ok(Vec::new());
    }
    let mut paths = fs::read_dir(dir)
        .and_then(|entries| {
            entries
                .map(|e| e.map(|e| e.path()))
                .collect::<std::io::Result<Vec<_>>>()
        })
        .map_err(|e| format!("cannot list {}: {e}", dir.display()))?;
    paths.sort();
    Ok(paths)
}

/// `SIGNTOOL` if set, otherwise the newest x64 signtool.exe of the Windows SDK.
fn find_signtool() -> Result<PathBuf> {
    if let Some(path) = std::env::var_os("SIGNTOOL") {
        return Ok(path.into());
    }
    let base = std::env::var_os("ProgramFiles(x86)")
        .ok_or("signtool.exe not found: signing needs Windows with the Windows SDK")?;
    let bin = Path::new(&base).join(r"Windows Kits\10\bin");
    let version = |dir: &Path| -> Vec<u32> {
        let name = dir.file_name().unwrap_or_default().to_string_lossy();
        name.split('.').filter_map(|n| n.parse().ok()).collect()
    };
    list(&bin)?
        .into_iter()
        .filter(|dir| dir.join(r"x64\signtool.exe").exists())
        .max_by_key(|dir| version(dir))
        .map(|dir| dir.join(r"x64\signtool.exe"))
        .ok_or_else(|| {
            format!(
                "signtool.exe not found under {}: install the Windows SDK or set SIGNTOOL",
                bin.display()
            )
        })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn sign_needs_one_credential() {
        let sign = |pfx, thumbprint| sign(Path::new("dist"), "x", pfx, thumbprint, "", true);
        assert!(sign(None, None).is_err());
        assert!(sign(Some("a".into()), Some("b".into())).is_err());
    }
}
