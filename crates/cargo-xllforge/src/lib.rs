//! Library behind `cargo xllforge`. It is public so that the `xtask` of the xllforge
//! repository can reuse it; it is not a stable API.

#![forbid(unsafe_code)]

mod archive;
pub mod describe;
mod installer;
mod json;
mod pe;
mod project;
mod scaffold;
mod sign;

use std::fs;
use std::path::{Path, PathBuf};

pub use project::{Package, Project};

/// The shared commands, for the usage text.
pub const COMMANDS: &str =
    "  build [--release] [--target x64|x86|all] [--no-intellisense] [-p <package>]
      Build an add-in and copy it to dist/win-<arch>/<package>.xll, with the file
      <package>.intellisense.xml for argument help while typing
  describe [<file.xll>] [--format json|markdown|intellisense] [-o <file>] [-p <package>]
      Print the functions of a built add-in with their descriptions (Windows only).
      Default: the XLL in dist/, as JSON
  exports <file> [--require name,name,...] [--forbid-decorated]
      Print the exported names of a PE file and optionally check them
  package [--no-build] [--no-intellisense] [-p <package>]
      Release build for both targets, export checks, zip files, SHA256SUMS.
      --no-build packages the XLLs already in dist/ (use it after signing).
      Each zip contains install.cmd and uninstall.cmd for the users
  install [-p <package>]
      Install the XLL in dist/ that matches Excel for the current user, like
      install.cmd in a release (Windows only). Build it first
  uninstall [-p <package>]
      Undo install
  sign --pfx <file> | --thumbprint <sha1> [--timestamp-url <url>] [--no-verify]
      Sign and verify dist/**/*.xll (Windows only). The PFX password is read
      from the environment variable XLLFORGE_PFX_PASSWORD";

const NEW_COMMAND: &str = "  new <name> [--xllforge-path <dir>]
      Create an add-in in the directory <name>. --xllforge-path uses a local
      checkout of xllforge instead of the one on GitHub";

const ENTRY_POINTS: [&str; 6] = [
    "xlAutoOpen",
    "xlAutoClose",
    "xlAutoAdd",
    "xlAutoRemove",
    "xlAutoFree12",
    "xlAddInManagerInfo12",
];
const LICENSE_FILES: [&str; 6] = [
    "LICENSE",
    "LICENSE.md",
    "LICENSE.txt",
    "LICENSE-MIT",
    "LICENSE-APACHE",
    "NOTICE",
];
const DEFAULT_TIMESTAMP_URL: &str = "http://timestamp.digicert.com";

pub type Result<T = ()> = std::result::Result<T, String>;

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Target {
    X64,
    X86,
}

impl Target {
    pub const ALL: [Target; 2] = [Target::X64, Target::X86];

    pub fn triple(self) -> &'static str {
        match self {
            Target::X64 => "x86_64-pc-windows-msvc",
            Target::X86 => "i686-pc-windows-msvc",
        }
    }

    pub fn dist_name(self) -> &'static str {
        match self {
            Target::X64 => "win-x64",
            Target::X86 => "win-x86",
        }
    }
}

/// Command-line arguments that are consumed as they are recognised.
pub struct Args(pub Vec<String>);

impl Args {
    pub fn flag(&mut self, name: &str) -> bool {
        let found = self.0.iter().position(|a| a == name);
        found.map(|i| self.0.remove(i)).is_some()
    }

    pub fn value(&mut self, name: &str) -> Result<Option<String>> {
        let Some(i) = self.0.iter().position(|a| a == name) else {
            return Ok(None);
        };
        if i + 1 >= self.0.len() {
            return Err(format!("{name} needs a value"));
        }
        self.0.remove(i);
        Ok(Some(self.0.remove(i)))
    }

    pub fn targets(&mut self) -> Result<Vec<Target>> {
        match self.value("--target")?.as_deref() {
            None | Some("all") => Ok(Target::ALL.to_vec()),
            Some("x64") => Ok(vec![Target::X64]),
            Some("x86") => Ok(vec![Target::X86]),
            Some(other) => Err(format!("unknown target {other:?}: use x64, x86 or all")),
        }
    }

    /// Fails if arguments are left over.
    pub fn finish(self) -> Result {
        match self.0.first() {
            None => Ok(()),
            Some(extra) => Err(format!("unexpected argument {extra:?}")),
        }
    }
}

/// Where and on what the shared commands work.
pub struct Context {
    /// How the user calls the program, for messages.
    pub program: &'static str,
    /// Directory in the cargo project.
    pub dir: PathBuf,
    /// Package to use without `-p`; `None` finds the add-in in the project.
    pub default_package: Option<&'static str>,
}

/// Runs `cargo xllforge <args>`.
pub fn main(mut args: Vec<String>) -> Result {
    let usage = || {
        format!(
            "usage: cargo xllforge <command>\n\n{NEW_COMMAND}\n{COMMANDS}\n\n\
             Without -p, the add-in in the current directory or the only one in the\n\
             workspace is used. The default target is all."
        )
    };
    // cargo passes the subcommand name on: `cargo-xllforge xllforge build`.
    if args.first().is_some_and(|a| a == "xllforge") {
        args.remove(0);
    }
    if args.is_empty() {
        return Err(usage());
    }
    let dir = std::env::current_dir().map_err(|e| format!("no current directory: {e}"))?;
    let command = args.remove(0);
    match command.as_str() {
        "new" => {
            let mut args = Args(args);
            let checkout = args.value("--xllforge-path")?;
            if args.0.is_empty() {
                return Err(format!("new needs a name\n\n{NEW_COMMAND}"));
            }
            let name = args.0.remove(0);
            args.finish()?;
            let root = scaffold::new(&dir, &name, checkout.as_deref().map(Path::new))?;
            println!("Created {}. Next:", root.display());
            println!("  cd {name}\n  cargo xllforge build --release");
            println!("  cargo xllforge install");
            println!(
                "Then start Excel and try ={}(2,3)",
                scaffold::sample_function(&name)
            );
            Ok(())
        }
        "help" | "--help" | "-h" => {
            println!("{}", usage());
            Ok(())
        }
        "--version" | "-V" => {
            println!("cargo-xllforge {}", env!("CARGO_PKG_VERSION"));
            Ok(())
        }
        _ => {
            let context = Context {
                program: "cargo xllforge",
                dir,
                default_package: None,
            };
            run(&context, &command, args)
                .unwrap_or_else(|| Err(format!("unknown command {command:?}\n\n{}", usage())))
        }
    }
}

/// Runs one of [`COMMANDS`]; `None` if `command` is not one of them.
pub fn run(context: &Context, command: &str, args: Vec<String>) -> Option<Result> {
    let args = Args(args);
    Some(match command {
        "build" => run_build(context, args),
        "describe" => run_describe(context, args),
        describe::CHILD => match args.0.as_slice() {
            [xll] => describe::child(xll),
            _ => Err("one XLL expected".into()),
        },
        "exports" => run_exports(args),
        "package" => run_package(context, args),
        "install" => run_installer(context, args, "install.ps1"),
        "uninstall" => run_installer(context, args, "uninstall.ps1"),
        "sign" => run_sign(context, args),
        _ => return None,
    })
}

fn run_build(context: &Context, mut args: Args) -> Result {
    let (release, targets) = (args.flag("--release"), args.targets()?);
    let intellisense = !args.flag("--no-intellisense");
    let package = args.value("-p")?;
    args.finish()?;
    let project = Project::load(&context.dir)?;
    build(
        &project,
        context.package(&project, &package)?,
        &targets,
        release,
        intellisense,
    )
}

fn run_describe(context: &Context, mut args: Args) -> Result {
    let format = args.value("--format")?;
    let format = describe::Format::parse(format.as_deref().unwrap_or("json"))?;
    let (output, package) = (args.value("-o")?, args.value("-p")?);
    let file = (!args.0.is_empty()).then(|| PathBuf::from(args.0.remove(0)));
    args.finish()?;
    let xll = match file {
        Some(file) => file,
        None => {
            let project = Project::load(&context.dir)?;
            let name = &context.package(&project, &package)?.name;
            let target = describe::loadable().unwrap_or(Target::X64);
            let dir = project.dist().join(target.dist_name());
            let xll = dir.join(format!("{name}.xll"));
            if !xll.exists() {
                return Err(format!(
                    "{} is missing: run `{} build` first",
                    xll.display(),
                    context.program
                ));
            }
            xll
        }
    };
    let title = xll.file_stem().unwrap_or_default().to_string_lossy();
    let text = format.render(&title, &describe::functions(&xll)?);
    match output {
        Some(output) => write(Path::new(&output), text.as_bytes()),
        None => {
            print!("{text}");
            Ok(())
        }
    }
}

fn run_exports(mut args: Args) -> Result {
    let require = args.value("--require")?.unwrap_or_default();
    let forbid_decorated = args.flag("--forbid-decorated");
    if args.0.is_empty() {
        return Err("exports needs a file".into());
    }
    let file = args.0.remove(0);
    args.finish()?;
    let require: Vec<&str> = require.split(',').filter(|n| !n.is_empty()).collect();
    let names = check_exports(Path::new(&file), &require, forbid_decorated)?;
    names.iter().for_each(|n| println!("{n}"));
    Ok(())
}

fn run_package(context: &Context, mut args: Args) -> Result {
    let no_build = args.flag("--no-build");
    let intellisense = !args.flag("--no-intellisense");
    let package = args.value("-p")?;
    args.finish()?;
    let project = Project::load(&context.dir)?;
    let package = context.package(&project, &package)?;
    if !no_build {
        build(&project, package, &Target::ALL, true, intellisense)?;
    }
    make_package(&project.dist(), package, &project.root, intellisense)
}

fn run_installer(context: &Context, mut args: Args, script: &str) -> Result {
    let package = args.value("-p")?;
    args.finish()?;
    let project = Project::load(&context.dir)?;
    let package = context.package(&project, &package)?;
    let dist = project.dist();
    let built = |t: Target| {
        let xll = format!("{}/{}.xll", t.dist_name(), package.name);
        dist.join(xll).exists()
    };
    if script == "install.ps1" && !Target::ALL.into_iter().any(built) {
        return Err(format!(
            "no {}.xll in {}: run `{} build --release` first",
            package.name,
            dist.display(),
            context.program
        ));
    }
    installer::run(&dist, package, script)
}

fn run_sign(context: &Context, mut args: Args) -> Result {
    let (pfx, thumbprint) = (args.value("--pfx")?, args.value("--thumbprint")?);
    let url = args.value("--timestamp-url")?;
    let no_verify = args.flag("--no-verify");
    args.finish()?;
    sign::sign(
        &Project::load(&context.dir)?.dist(),
        context.program,
        pfx,
        thumbprint,
        url.as_deref().unwrap_or(DEFAULT_TIMESTAMP_URL),
        !no_verify,
    )
}

impl Context {
    fn package<'a>(&self, project: &'a Project, name: &Option<String>) -> Result<&'a Package> {
        project.package(name.as_deref().or(self.default_package), &self.dir)
    }
}

pub fn read(path: &Path) -> Result<Vec<u8>> {
    fs::read(path).map_err(|e| format!("cannot read {}: {e}", path.display()))
}

pub fn write(path: &Path, data: &[u8]) -> Result {
    let parent = path.parent().unwrap_or(Path::new("."));
    fs::create_dir_all(parent)
        .and_then(|()| fs::write(path, data))
        .map_err(|e| format!("cannot write {}: {e}", path.display()))
}

fn build(
    project: &Project,
    package: &Package,
    targets: &[Target],
    release: bool,
    intellisense: bool,
) -> Result {
    let (name, dll_name) = (&package.name, package.dll_name()?);
    // All of them first, so that a missing one is reported before a long build.
    for target in targets {
        project.require_target(*target)?;
    }
    for target in targets {
        let dll = project
            .cargo_build(&[name], *target, release)?
            .join(&dll_name);
        let xll = project
            .dist()
            .join(target.dist_name())
            .join(format!("{name}.xll"));
        write(&xll, &read(&dll)?)?;
        println!("{}", xll.display());
        // Whatever happens next, no old descriptions stay next to the new XLL.
        let old = xll.with_file_name(describe::intellisense_file(name));
        if old.exists() {
            fs::remove_file(&old).map_err(|e| format!("cannot delete {}: {e}", old.display()))?;
        }
    }
    if !intellisense {
        return Ok(());
    }
    write_intellisense(project, package, targets, release).map_err(|e| {
        format!("{e}\nThe XLL is built. --no-intellisense leaves out the descriptions.")
    })
}

/// Writes the description file next to the XLL of each target. All of them come from the
/// build that this program can load; the source is the same.
fn write_intellisense(
    project: &Project,
    package: &Package,
    targets: &[Target],
    release: bool,
) -> Result {
    let Some(native) = describe::loadable() else {
        println!("No IntelliSense file: this program cannot load an XLL on this system");
        return Ok(());
    };
    let name = &package.name;
    let dir = |target: Target| project.dist().join(target.dist_name());
    let xll = if targets.contains(&native) {
        dir(native).join(format!("{name}.xll"))
    } else {
        println!("Building for {} to read the descriptions", native.triple());
        project.require_target(native)?;
        project
            .cargo_build(&[name], native, release)?
            .join(package.dll_name()?)
    };
    let functions = describe::functions(&xll)?;
    let text = describe::Format::IntelliSense.render(name, &functions);
    for target in targets {
        let file = dir(*target).join(describe::intellisense_file(name));
        write(&file, text.as_bytes())?;
        println!("{}", file.display());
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

/// Checks the XLLs in `dist`, then writes one zip per target and SHA256SUMS.
/// Licence files come from the package, or else from the workspace root.
fn make_package(dist: &Path, package: &Package, root: &Path, intellisense: bool) -> Result {
    let Package { name, version, .. } = package;
    let mut sums = String::new();
    for target in Target::ALL {
        let platform = target.dist_name();
        let xll = dist.join(platform).join(format!("{name}.xll"));
        check_exports(&xll, &ENTRY_POINTS, true)?;
        let xll_data = read(&xll)?;
        sums += &format!(
            "{}  {platform}/{name}.xll\n",
            archive::sha256_hex(&xll_data)
        );
        let mut entries = vec![(format!("{name}.xll"), xll_data)];
        let descriptions = describe::intellisense_file(name);
        let path = dist.join(platform).join(&descriptions);
        if intellisense && path.exists() {
            entries.push((descriptions, read(&path)?));
        } else if intellisense {
            println!("{platform}: no {descriptions}, so no argument help while typing");
        }
        entries.extend(installer::files(package, target));
        for text in LICENSE_FILES {
            let places = [package.dir.join(text), root.join(text)];
            if let Some(path) = places.iter().find(|p| p.is_file()) {
                entries.push((text.into(), read(path)?));
            }
        }
        let zip_name = format!("{name}-{version}-{platform}.zip");
        let zip_data = archive::zip(&entries)?;
        write(&dist.join(&zip_name), &zip_data)?;
        sums += &format!("{}  {zip_name}\n", archive::sha256_hex(&zip_data));
    }
    write(&dist.join("SHA256SUMS"), sums.as_bytes())?;
    print!("{sums}");
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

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
        assert_eq!(args.value("-p"), Ok(Some("x".into())));
        assert_eq!(args.finish(), Ok(()));
        assert!(Args(vec!["--target".into()]).targets().is_err());
        assert!(Args(vec!["extra".into()]).finish().is_err());
    }

    #[test]
    fn export_checks_and_package() {
        let root = std::env::temp_dir().join(format!("cargo-xllforge-dist-{}", std::process::id()));
        let dist = root.join("dist");
        let package = Package {
            name: "demo".into(),
            version: "1.2.3".into(),
            dir: root.join("demo"),
            cdylib: Some("demo".into()),
        };
        let good = pe::tests::fixture(true, &ENTRY_POINTS);
        let xll = |t: Target| dist.join(t.dist_name()).join("demo.xll");
        write(&xll(Target::X64), &good).unwrap();
        write(
            &xll(Target::X86),
            &pe::tests::fixture(false, &["_xlAutoOpen@0"]),
        )
        .unwrap();
        write(&root.join("LICENSE"), b"terms").unwrap();

        let error = make_package(&dist, &package, &root, true).unwrap_err();
        assert!(error.contains("missing export: xlAutoOpen"), "{error}");
        assert!(error.contains("decorated export: _xlAutoOpen@0"), "{error}");
        assert!(!dist.join("SHA256SUMS").exists());

        write(&xll(Target::X86), &pe::tests::fixture(false, &ENTRY_POINTS)).unwrap();
        make_package(&dist, &package, &root, true).unwrap();
        let sums = fs::read_to_string(dist.join("SHA256SUMS")).unwrap();
        assert_eq!(sums.lines().count(), 4);
        let line = format!("{}  win-x64/demo.xll\n", archive::sha256_hex(&good));
        assert!(sums.contains(&line));
        let zip = || read(&dist.join("demo-1.2.3-win-x64.zip")).unwrap();
        let has = |text: &[u8]| zip().windows(text.len()).any(|w| w == text);
        assert!(!has(b"demo.intellisense.xml"));
        write(&dist.join("win-x64/demo.intellisense.xml"), b"<described/>").unwrap();
        make_package(&dist, &package, &root, false).unwrap();
        assert!(!has(b"demo.intellisense.xml"));
        make_package(&dist, &package, &root, true).unwrap();
        assert!(has(b"demo.intellisense.xml<described/>"));
        let zip = zip();
        assert!(zip.windows(12).any(|w| w == b"LICENSEterms"));
        for name in ["install.cmd", "uninstall.ps1", "README.txt"] {
            assert!(zip.windows(name.len()).any(|w| w == name.as_bytes()));
        }
        assert_eq!(
            sign::signable_files(&dist).unwrap(),
            [xll(Target::X64), xll(Target::X86)]
        );
        fs::remove_dir_all(&root).unwrap();
    }
}
