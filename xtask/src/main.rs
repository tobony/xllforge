//! Build, check, package and sign XLLs. Run as `cargo xtask <command>`.

mod archive;
mod mock_test;
mod pe;

use std::ffi::OsStr;
use std::fs;
use std::path::{Path, PathBuf};
use std::process::{Command, ExitCode};

const USAGE: &str = "\
usage: cargo xtask <command>

  build [--release] [--target x64|x86|all] [-p <package>]
      Build an add-in and copy it to dist/win-<arch>/<package>.xll
  exports <file> [--require name,name,...] [--forbid-decorated]
      Print the exported names of a PE file and optionally check them
  mock-test [--release] [--target x64|x86|all]
      Run the hello add-in in xll-mock-host (Windows only)
  package [--no-build] [-p <package>]
      Release build for both targets, export checks, zip files, SHA256SUMS.
      --no-build packages the XLLs already in dist/ (use it after signing)
  sign --pfx <file> | --thumbprint <sha1> [--timestamp-url <url>] [--no-verify]
      Sign and verify dist/**/*.xll (Windows only). The PFX password is read
      from the environment variable XLLFORGE_PFX_PASSWORD

The default package is xllforge-hello, the default target is all.";

const DEFAULT_PACKAGE: &str = "xllforge-hello";
const ENTRY_POINTS: [&str; 6] = [
    "xlAutoOpen",
    "xlAutoClose",
    "xlAutoAdd",
    "xlAutoRemove",
    "xlAutoFree12",
    "xlAddInManagerInfo12",
];
const DEFAULT_TIMESTAMP_URL: &str = "http://timestamp.digicert.com";

type Result<T = ()> = std::result::Result<T, String>;

#[derive(Clone, Copy, Debug, PartialEq)]
enum Target {
    X64,
    X86,
}

impl Target {
    const ALL: [Target; 2] = [Target::X64, Target::X86];

    fn triple(self) -> &'static str {
        match self {
            Target::X64 => "x86_64-pc-windows-msvc",
            Target::X86 => "i686-pc-windows-msvc",
        }
    }

    fn dist_name(self) -> &'static str {
        match self {
            Target::X64 => "win-x64",
            Target::X86 => "win-x86",
        }
    }
}

/// Command-line arguments that are consumed as they are recognised.
struct Args(Vec<String>);

impl Args {
    fn flag(&mut self, name: &str) -> bool {
        let found = self.0.iter().position(|a| a == name);
        found.map(|i| self.0.remove(i)).is_some()
    }

    fn value(&mut self, name: &str) -> Result<Option<String>> {
        let Some(i) = self.0.iter().position(|a| a == name) else {
            return Ok(None);
        };
        if i + 1 >= self.0.len() {
            return Err(format!("{name} needs a value"));
        }
        self.0.remove(i);
        Ok(Some(self.0.remove(i)))
    }

    fn targets(&mut self) -> Result<Vec<Target>> {
        match self.value("--target")?.as_deref() {
            None | Some("all") => Ok(Target::ALL.to_vec()),
            Some("x64") => Ok(vec![Target::X64]),
            Some("x86") => Ok(vec![Target::X86]),
            Some(other) => Err(format!("unknown target {other:?}: use x64, x86 or all")),
        }
    }

    fn package(&mut self) -> Result<String> {
        Ok(self.value("-p")?.unwrap_or_else(|| DEFAULT_PACKAGE.into()))
    }

    fn finish(self) -> Result {
        match self.0.first() {
            None => Ok(()),
            Some(extra) => Err(format!("unexpected argument {extra:?}\n\n{USAGE}")),
        }
    }
}

fn main() -> ExitCode {
    match run(std::env::args().skip(1).collect()) {
        Ok(()) => ExitCode::SUCCESS,
        Err(message) => {
            eprintln!("error: {message}");
            ExitCode::FAILURE
        }
    }
}

fn run(mut args: Vec<String>) -> Result {
    if args.is_empty() {
        return Err(USAGE.into());
    }
    let command = args.remove(0);
    let mut args = Args(args);
    match command.as_str() {
        "build" => {
            let (release, targets) = (args.flag("--release"), args.targets()?);
            let package = args.package()?;
            args.finish()?;
            build(&package, &targets, release)
        }
        "exports" => {
            let require = args.value("--require")?.unwrap_or_default();
            let forbid_decorated = args.flag("--forbid-decorated");
            if args.0.is_empty() {
                return Err(USAGE.into());
            }
            let file = args.0.remove(0);
            args.finish()?;
            let require: Vec<&str> = require.split(',').filter(|n| !n.is_empty()).collect();
            let names = check_exports(Path::new(&file), &require, forbid_decorated)?;
            names.iter().for_each(|n| println!("{n}"));
            Ok(())
        }
        "mock-test" => {
            let (release, targets) = (args.flag("--release"), args.targets()?);
            args.finish()?;
            run_mock_tests(&targets, release)
        }
        "package" => {
            let no_build = args.flag("--no-build");
            let package = args.package()?;
            args.finish()?;
            if !no_build {
                build(&package, &Target::ALL, true)?;
            }
            make_package(&dist(), &package)
        }
        "sign" => {
            let (pfx, thumbprint) = (args.value("--pfx")?, args.value("--thumbprint")?);
            let url = args.value("--timestamp-url")?;
            let no_verify = args.flag("--no-verify");
            args.finish()?;
            sign(
                pfx,
                thumbprint,
                url.as_deref().unwrap_or(DEFAULT_TIMESTAMP_URL),
                !no_verify,
            )
        }
        "help" | "--help" | "-h" => {
            println!("{USAGE}");
            Ok(())
        }
        other => Err(format!("unknown command {other:?}\n\n{USAGE}")),
    }
}

fn root() -> PathBuf {
    let manifest_dir = Path::new(env!("CARGO_MANIFEST_DIR"));
    manifest_dir.parent().unwrap_or(manifest_dir).to_path_buf()
}

fn dist() -> PathBuf {
    root().join("dist")
}

fn target_dir() -> PathBuf {
    let from_env = std::env::var_os("CARGO_TARGET_DIR").map(PathBuf::from);
    root().join(from_env.unwrap_or_else(|| "target".into()))
}

fn read(path: &Path) -> Result<Vec<u8>> {
    fs::read(path).map_err(|e| format!("cannot read {}: {e}", path.display()))
}

fn write(path: &Path, data: &[u8]) -> Result {
    let parent = path.parent().unwrap_or(Path::new("."));
    fs::create_dir_all(parent)
        .and_then(|()| fs::write(path, data))
        .map_err(|e| format!("cannot write {}: {e}", path.display()))
}

/// Builds packages for one target and returns the artifact directory.
fn cargo_build(packages: &[&str], target: Target, release: bool) -> Result<PathBuf> {
    let cargo = std::env::var_os("CARGO").unwrap_or_else(|| "cargo".into());
    let target_dir = target_dir();
    let mut command = Command::new(cargo);
    command
        .current_dir(root())
        .args(["build", "--target", target.triple(), "--target-dir"])
        .arg(&target_dir);
    for package in packages {
        command.args(["-p", package]);
    }
    if release {
        command.arg("--release");
    }
    let status = command
        .status()
        .map_err(|e| format!("cannot run cargo: {e}"))?;
    if !status.success() {
        return Err(format!("cargo build failed for {}", target.triple()));
    }
    let profile = if release { "release" } else { "debug" };
    Ok(target_dir.join(target.triple()).join(profile))
}

/// File name cargo gives the cdylib of `package` (default library name).
fn dll_name(package: &str) -> String {
    format!("{}.dll", package.replace('-', "_"))
}

fn build(package: &str, targets: &[Target], release: bool) -> Result {
    for target in targets {
        let dll = cargo_build(&[package], *target, release)?.join(dll_name(package));
        let xll = dist()
            .join(target.dist_name())
            .join(format!("{package}.xll"));
        write(&xll, &read(&dll)?)?;
        println!("{}", xll.display());
    }
    Ok(())
}

/// Returns the exported names, or an error that lists every problem.
fn check_exports(file: &Path, require: &[&str], forbid_decorated: bool) -> Result<Vec<String>> {
    let names = pe::exports(&read(file)?).map_err(|e| format!("{}: {e}", file.display()))?;
    let missing = require
        .iter()
        .filter(|r| !names.iter().any(|n| n == *r))
        .map(|r| format!("missing export: {r}"));
    let decorated = names
        .iter()
        .filter(|n| forbid_decorated && pe::is_decorated(n))
        .map(|n| format!("decorated export: {n}"));
    let problems: Vec<String> = missing.chain(decorated).collect();
    if problems.is_empty() {
        return Ok(names);
    }
    Err(format!(
        "{}\n  {}\nexports found: {}",
        file.display(),
        problems.join("\n  "),
        names.join(", ")
    ))
}

fn run_mock_tests(targets: &[Target], release: bool) -> Result {
    if !cfg!(windows) {
        return Err("mock-test needs Windows: it runs xll-mock-host.exe".into());
    }
    let mut failed = 0;
    for target in targets {
        let dir = cargo_build(&[DEFAULT_PACKAGE, "xll-mock-host"], *target, release)?;
        // Kept out of dist/ so that a debug build never replaces a release build.
        let xll = dir.join(format!("{DEFAULT_PACKAGE}.xll"));
        write(&xll, &read(&dir.join(dll_name(DEFAULT_PACKAGE)))?)?;
        let output = Command::new(dir.join("xll-mock-host.exe"))
            .arg(&xll)
            .args(mock_test::arguments())
            .output()
            .map_err(|e| format!("cannot run xll-mock-host: {e}"))?;
        let stdout = String::from_utf8_lossy(&output.stdout);
        let mut checks = mock_test::check(&stdout);
        checks.push(mock_test::Check {
            name: "exit status".into(),
            want: "exit code: 0".into(),
            got: output.status.to_string(),
        });

        println!("\nmock-test {}", target.triple());
        for check in &checks {
            let verdict = if check.passed() { "PASS" } else { "FAIL" };
            println!("  {verdict}  {}", check.name);
            if !check.passed() {
                println!("        want {}\n        got  {}", check.want, check.got);
            }
        }
        let failures = checks.iter().filter(|c| !c.passed()).count();
        if failures > 0 {
            println!("--- stdout\n{stdout}");
            println!("--- stderr\n{}", String::from_utf8_lossy(&output.stderr));
        }
        failed += failures;
    }
    match failed {
        0 => Ok(()),
        n => Err(format!("{n} mock-test check(s) failed")),
    }
}

/// Checks the XLLs in `dist`, then writes one zip per target and SHA256SUMS.
fn make_package(dist: &Path, package: &str) -> Result {
    let version = env!("CARGO_PKG_VERSION");
    let mut sums = String::new();
    for target in Target::ALL {
        let name = target.dist_name();
        let xll = dist.join(name).join(format!("{package}.xll"));
        check_exports(&xll, &ENTRY_POINTS, true)?;
        let xll_data = read(&xll)?;
        sums += &format!("{}  {name}/{package}.xll\n", archive::sha256_hex(&xll_data));
        let mut entries = vec![(format!("{package}.xll"), xll_data)];
        for text in ["LICENSE-MIT", "LICENSE-APACHE", "NOTICE"] {
            let path = root().join(text);
            if path.exists() {
                entries.push((text.into(), read(&path)?));
            }
        }
        let zip_name = format!("{package}-{version}-{name}.zip");
        let zip_data = archive::zip(&entries)?;
        write(&dist.join(&zip_name), &zip_data)?;
        sums += &format!("{}  {zip_name}\n", archive::sha256_hex(&zip_data));
    }
    write(&dist.join("SHA256SUMS"), sums.as_bytes())?;
    print!("{sums}");
    Ok(())
}

fn sign(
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
    let files = signable_files(&dist())?;
    if files.is_empty() {
        return Err("no .xll files in dist/: run `cargo xtask build --release` first".into());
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

fn signable_files(dir: &Path) -> Result<Vec<PathBuf>> {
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

    fn temp_dir(name: &str) -> PathBuf {
        std::env::temp_dir().join(format!("xtask-{name}-{}", std::process::id()))
    }

    #[test]
    fn argument_parsing() {
        let mut args = Args(
            ["--release", "-p", "x", "--target", "x86"]
                .map(Into::into)
                .into(),
        );
        assert!(args.flag("--release"));
        assert!(!args.flag("--release"));
        assert_eq!(args.targets(), Ok(vec![Target::X86]));
        assert_eq!(args.package(), Ok("x".into()));
        assert_eq!(args.finish(), Ok(()));
        assert!(Args(vec!["--target".into()]).targets().is_err());
        assert!(Args(vec!["extra".into()]).finish().is_err());
    }

    #[test]
    fn export_checks_and_package() {
        let dist = temp_dir("dist");
        let good = pe::tests::fixture(true, &ENTRY_POINTS);
        let xll = |t: Target| dist.join(t.dist_name()).join("demo.xll");
        write(&xll(Target::X64), &good).unwrap();
        write(
            &xll(Target::X86),
            &pe::tests::fixture(false, &["_xlAutoOpen@0"]),
        )
        .unwrap();

        let error = make_package(&dist, "demo").unwrap_err();
        assert!(error.contains("missing export: xlAutoOpen"), "{error}");
        assert!(error.contains("decorated export: _xlAutoOpen@0"), "{error}");
        assert!(!dist.join("SHA256SUMS").exists());

        write(&xll(Target::X86), &pe::tests::fixture(false, &ENTRY_POINTS)).unwrap();
        make_package(&dist, "demo").unwrap();
        let sums = fs::read_to_string(dist.join("SHA256SUMS")).unwrap();
        assert_eq!(sums.lines().count(), 4);
        assert!(sums.contains(&format!(
            "{}  win-x64/demo.xll\n",
            archive::sha256_hex(&good)
        )));
        assert_eq!(
            signable_files(&dist).unwrap(),
            [xll(Target::X64), xll(Target::X86)]
        );
        fs::remove_dir_all(&dist).unwrap();
    }

    #[test]
    fn sign_needs_one_credential() {
        assert!(sign(None, None, "", true).is_err());
        assert!(sign(Some("a".into()), Some("b".into()), "", true).is_err());
    }
}
