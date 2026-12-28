//! The cargo project the tool works on, read with `cargo metadata`.

use std::env;
use std::ffi::OsString;
use std::path::{Path, PathBuf};
use std::process::{Command, Stdio};

use crate::json::Json;
use crate::{Result, Target};

pub struct Package {
    pub name: String,
    pub version: String,
    /// Directory of its `Cargo.toml`.
    pub dir: PathBuf,
    /// Library name, if the library is built as a `cdylib`.
    pub cdylib: Option<String>,
}

impl Package {
    /// File name cargo gives the `cdylib`.
    pub fn dll_name(&self) -> Result<String> {
        match &self.cdylib {
            Some(library) => Ok(format!("{}.dll", library.replace('-', "_"))),
            None => Err(format!(
                "package {} does not build a DLL; add this to its Cargo.toml:\n\n\
                 [lib]\ncrate-type = [\"cdylib\"]",
                self.name
            )),
        }
    }
}

pub struct Project {
    /// Workspace root, or the package directory without a workspace.
    pub root: PathBuf,
    target_dir: PathBuf,
    packages: Vec<Package>,
}

impl Project {
    /// The project that contains `dir`.
    pub fn load(dir: &Path) -> Result<Project> {
        let output = Command::new(cargo())
            .current_dir(dir)
            .args(["metadata", "--no-deps", "--format-version", "1"])
            .stderr(Stdio::inherit())
            .output()
            .map_err(|e| format!("cannot run cargo: {e}"))?;
        if !output.status.success() {
            return Err("cargo metadata failed: run this inside a cargo project".into());
        }
        Project::parse(&String::from_utf8_lossy(&output.stdout))
            .map_err(|e| format!("cannot read the output of cargo metadata: {e}"))
    }

    fn parse(metadata: &str) -> Result<Project> {
        let json = Json::parse(metadata)?;
        let package = |p: &Json| {
            // Only a library has the kind "cdylib"; an example has "example".
            let is_cdylib = |t: &&Json| {
                t.array("kind")
                    .is_ok_and(|k| k.iter().any(|k| k.as_str() == Some("cdylib")))
            };
            let library = p.array("targets")?.iter().find(is_cdylib);
            let manifest = Path::new(p.str("manifest_path")?);
            Ok(Package {
                name: p.str("name")?.into(),
                version: p.str("version")?.into(),
                dir: manifest.parent().unwrap_or(manifest).into(),
                cdylib: library.map(|t| t.str("name")).transpose()?.map(Into::into),
            })
        };
        let packages = json.array("packages")?.iter().map(package);
        Ok(Project {
            root: json.str("workspace_root")?.into(),
            target_dir: json.str("target_directory")?.into(),
            packages: packages.collect::<Result<_>>()?,
        })
    }

    pub fn dist(&self) -> PathBuf {
        self.root.join("dist")
    }

    /// The package called `name`. Without a name, the package around `dir` if it
    /// is an add-in, else the only add-in in the workspace.
    pub fn package(&self, name: Option<&str>, dir: &Path) -> Result<&Package> {
        if let Some(name) = name {
            let found = self.packages.iter().find(|p| p.name == name);
            return found.ok_or_else(|| format!("no package {name:?} in {}", self.root.display()));
        }
        // Symbolic links and Windows short names must not matter.
        let real = |p: &Path| p.canonicalize().unwrap_or_else(|_| p.into());
        let dir = real(dir);
        let around = self
            .packages
            .iter()
            .filter(|p| dir.starts_with(real(&p.dir)))
            .max_by_key(|p| p.dir.components().count());
        if let Some(package) = around.filter(|p| p.cdylib.is_some()) {
            return Ok(package);
        }
        let add_ins: Vec<&Package> = self
            .packages
            .iter()
            .filter(|p| p.cdylib.is_some())
            .collect();
        match (add_ins.as_slice(), self.packages.as_slice()) {
            ([one], _) => Ok(one),
            // Its dll_name() explains what is missing.
            ([], [one]) => Ok(one),
            ([], _) => Err(format!(
                "no package in {} has crate-type = [\"cdylib\"]",
                self.root.display()
            )),
            (several, _) => {
                let names: Vec<&str> = several.iter().map(|p| p.name.as_str()).collect();
                Err(format!(
                    "several add-ins in this workspace: choose one with -p ({})",
                    names.join(", ")
                ))
            }
        }
    }

    /// Builds packages for one target and returns the artifact directory. `options` go to
    /// cargo, for example to choose features.
    pub fn cargo_build(
        &self,
        packages: &[&str],
        options: &[&str],
        target: Target,
        release: bool,
    ) -> Result<PathBuf> {
        let mut command = Command::new(cargo());
        command
            .current_dir(&self.root)
            .args(["build", "--target", target.triple(), "--target-dir"])
            .arg(&self.target_dir);
        for package in packages {
            command.args(["-p", package]);
        }
        if release {
            command.arg("--release");
        }
        command.args(options);
        let status = command
            .status()
            .map_err(|e| format!("cannot run cargo: {e}"))?;
        if !status.success() {
            let hint = match cfg!(windows) {
                true => "",
                false => "\nLinking an XLL needs Windows with the Visual Studio C++ build tools",
            };
            return Err(format!("cargo build failed for {}{hint}", target.triple()));
        }
        let profile = if release { "release" } else { "debug" };
        Ok(self.target_dir.join(target.triple()).join(profile))
    }

    /// Fails with the command to run if the standard library for `target` is not
    /// installed. rustc would report "can't find crate for `core`" for every crate.
    pub fn require_target(&self, target: Target) -> Result {
        let output = Command::new(env::var_os("RUSTC").unwrap_or_else(|| "rustc".into()))
            .current_dir(&self.root)
            .args(["--print", "target-libdir", "--target", target.triple()])
            .output();
        // If rustc cannot answer, the build itself gives the better message.
        let Ok(output) = output else { return Ok(()) };
        let libdir = String::from_utf8_lossy(&output.stdout);
        if !output.status.success() || Path::new(libdir.trim()).exists() {
            return Ok(());
        }
        Err(format!(
            "the Rust target {0} is not installed; run\n\n    rustup target add {0}\n",
            target.triple()
        ))
    }
}

/// The cargo that started this program, so that the toolchain stays the same.
pub fn cargo() -> OsString {
    env::var_os("CARGO").unwrap_or_else(|| "cargo".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    fn project(packages: &[(&str, &str)]) -> Project {
        let packages: Vec<String> = packages
            .iter()
            .map(|(name, kind)| {
                format!(
                    r#"{{"name":"{name}","version":"1.2.3","manifest_path":"/ws/{name}/Cargo.toml",
                    "targets":[{{"kind":["custom-build"],"name":"build-script-build"}},
                               {{"kind":["{kind}"],"name":"{name}_lib"}}]}}"#
                )
            })
            .collect();
        Project::parse(&format!(
            r#"{{"packages":[{}],"workspace_root":"/ws","target_directory":"/t","version":1}}"#,
            packages.join(",")
        ))
        .unwrap()
    }

    fn chosen(project: &Project, name: Option<&str>, dir: &str) -> Result<String> {
        project
            .package(name, Path::new(dir))
            .map(|p| p.name.clone())
    }

    #[test]
    fn reads_metadata() {
        let p = project(&[("a", "cdylib"), ("b", "lib")]);
        assert_eq!(p.dist(), Path::new("/ws/dist"));
        assert_eq!(p.target_dir, Path::new("/t"));
        assert_eq!(p.packages[0].version, "1.2.3");
        assert_eq!(p.packages[0].dir, Path::new("/ws/a"));
        assert_eq!(p.packages[0].dll_name(), Ok("a_lib.dll".into()));
        assert!(p.packages[1].dll_name().unwrap_err().contains("cdylib"));
        assert!(Project::parse("{}").is_err());
    }

    #[test]
    fn chooses_the_package() {
        let one = project(&[("a", "cdylib"), ("b", "lib")]);
        assert_eq!(chosen(&one, None, "/ws"), Ok("a".into()));
        assert_eq!(chosen(&one, None, "/ws/b"), Ok("a".into()));
        assert_eq!(chosen(&one, Some("b"), "/ws"), Ok("b".into()));
        assert!(chosen(&one, Some("c"), "/ws").is_err());

        let two = project(&[("a", "cdylib"), ("b", "cdylib")]);
        assert_eq!(chosen(&two, None, "/ws/b/src"), Ok("b".into()));
        let error = chosen(&two, None, "/ws").unwrap_err();
        assert!(error.contains("(a, b)"), "{error}");

        assert!(chosen(&project(&[("a", "lib"), ("b", "lib")]), None, "/ws").is_err());
    }
}
