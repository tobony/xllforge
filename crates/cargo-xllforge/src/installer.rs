//! The install scripts of a release, and `cargo xllforge install`. The logic is in
//! `templates/`, because users without cargo run the same scripts. See docs/INSTALL.md.

use std::path::Path;
use std::process::Command;

use crate::{write, Package, Result, Target};

const COMMON: &str = include_str!("../templates/common.ps1");
const TEMPLATES: [(&str, &str); 5] = [
    ("install.cmd", include_str!("../templates/install.cmd")),
    ("install.ps1", include_str!("../templates/install.ps1")),
    ("uninstall.cmd", include_str!("../templates/uninstall.cmd")),
    ("uninstall.ps1", include_str!("../templates/uninstall.ps1")),
    ("README.txt", include_str!("../templates/README.txt")),
];

/// The files that go next to the XLL in the release for `target`.
pub fn files(package: &Package, target: Target) -> Vec<(String, Vec<u8>)> {
    let (bitness, other) = match target {
        Target::X64 => ("64-bit", "32-bit"),
        Target::X86 => ("32-bit", "64-bit"),
    };
    let render = |(name, template): &(&str, &str)| {
        let text = template
            .replace("{{COMMON}}", COMMON)
            .replace("{{PRODUCT}}", &package.name)
            .replace("{{VERSION}}", &package.version)
            .replace("{{BITNESS}}", bitness)
            .replace("{{OTHER_BITNESS}}", other)
            // The same bytes for every checkout. cmd needs CRLF.
            .replace("\r\n", "\n")
            .replace('\n', "\r\n");
        // Windows PowerShell reads a file without this mark in the ANSI code page;
        // cmd would try to run the mark.
        let mark = if name.ends_with(".cmd") {
            ""
        } else {
            "\u{feff}"
        };
        (name.to_string(), format!("{mark}{text}").into_bytes())
    };
    TEMPLATES.iter().map(render).collect()
}

/// Runs `install.ps1` or `uninstall.ps1` in `dist`, where the script finds the XLL that
/// matches Excel.
pub fn run(dist: &Path, package: &Package, script: &str) -> Result {
    if !cfg!(windows) {
        return Err("installing needs Windows with Excel".into());
    }
    for (name, content) in files(package, Target::X64) {
        if name != "README.txt" {
            write(&dist.join(name), &content)?;
        }
    }
    let status = Command::new("powershell.exe")
        .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-File"])
        .arg(dist.join(script))
        // PowerShell 7 leaves a module path that Windows PowerShell cannot use.
        .env_remove("PSModulePath")
        .status()
        .map_err(|e| format!("cannot run powershell.exe: {e}"))?;
    match status.success() {
        true => Ok(()),
        false => Err(format!("{script} failed; see the message above")),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn package() -> Package {
        Package {
            name: "demo-addin".into(),
            version: "1.2.3".into(),
            dir: "".into(),
            cdylib: None,
        }
    }

    #[test]
    fn scripts_are_complete() {
        for target in Target::ALL {
            for (name, content) in files(&package(), target) {
                let text = String::from_utf8(content).unwrap();
                assert!(!text.contains("{{"), "{name}: placeholder left");
                assert!(!text.replace("\r\n", "").contains(['\r', '\n']), "{name}");
                assert_eq!(text.starts_with('\u{feff}'), !name.ends_with(".cmd"));
                assert!(text.trim_start_matches('\u{feff}').is_ascii(), "{name}");
                if name.ends_with(".ps1") {
                    assert!(text.contains("$Product = 'demo-addin'\r\n$Version = '1.2.3'"));
                }
            }
        }
    }

    /// Runs the real scripts, with this test program as "Excel". It has no version
    /// information, so they use the registry key of Office 0.0, which nobody else does.
    #[cfg(windows)]
    #[test]
    fn install_and_uninstall() {
        use std::fs;
        use std::path::PathBuf;
        use std::process::Output;

        const OPTIONS: &str = r"HKCU\Software\Microsoft\Office\0.0\Excel\Options";
        const INACTIVE: &str = r"HKCU\Software\Microsoft\Office\0.0\Excel\Add-in Manager";
        // What add-ins with real-time data leave after a crash, and whether it is ours.
        const REAL_TIME: [(&str, bool); 4] = [
            (r"HKCU\Software\Classes\xllforge.installertest", true),
            (
                r"HKCU\Software\Classes\CLSID\{0F0E0D0C-0000-8000-8000-000000000001}",
                true,
            ),
            (r"HKCU\Software\Classes\xllforge.installertest.2", false),
            (
                r"HKCU\Software\Classes\CLSID\{0F0E0D0C-0000-8000-8000-000000000002}",
                false,
            ),
        ];
        struct Cleanup(PathBuf);
        impl Drop for Cleanup {
            fn drop(&mut self) {
                let _ = reg(&["delete", r"HKCU\Software\Microsoft\Office\0.0", "/f"]);
                for (key, _) in REAL_TIME {
                    let _ = reg(&["delete", key, "/f"]);
                }
                let _ = fs::remove_dir_all(&self.0);
            }
        }
        fn reg(args: &[&str]) -> Output {
            Command::new("reg").args(args).output().unwrap()
        }
        let set = |key: &str, name: &str, value: &str| {
            let done = reg(&["add", key, "/v", name, "/d", value, "/f"]);
            assert!(done.status.success(), "{done:?}");
        };
        // Name and data of every value.
        let values = |key: &str| -> Vec<(String, String)> {
            let text = String::from_utf8_lossy(&reg(&["query", key]).stdout).into_owned();
            let value = |l: &str| {
                let (name, data) = l.trim().split_once("    REG_SZ")?;
                Some((name.to_string(), data.trim().to_string()))
            };
            text.lines().filter_map(value).collect()
        };

        let tasks = Command::new("tasklist")
            .args(["/fi", "imagename eq EXCEL.EXE", "/nh"])
            .output()
            .unwrap();
        if String::from_utf8_lossy(&tasks.stdout).contains("EXCEL.EXE") {
            eprintln!("Excel is running; skipped");
            return;
        }

        // The space is on purpose.
        let root =
            std::env::temp_dir().join(format!("cargo-xllforge install {}", std::process::id()));
        let _cleanup = Cleanup(root.clone());
        let (release, appdata) = (root.join("release"), root.join("appdata"));
        fs::create_dir_all(&appdata).unwrap();
        for (name, content) in files(&package(), Target::X64) {
            write(&release.join(name), &content).unwrap();
        }
        let excel = std::env::current_exe().unwrap();
        let run = |script: &str, args: &[&str]| -> (bool, String) {
            let mut command = Command::new("powershell.exe");
            command
                .args(["-NoProfile", "-ExecutionPolicy", "Bypass", "-File"])
                .arg(release.join(script))
                .args(args)
                .env("APPDATA", &appdata)
                .env_remove("PSModulePath");
            if script == "install.ps1" {
                command.arg("-ExcelPath").arg(&excel);
            }
            let output = command.output().unwrap();
            let text = String::from_utf8_lossy(&output.stdout).into_owned()
                + &String::from_utf8_lossy(&output.stderr);
            (output.status.success(), text)
        };
        let pass = |script: &str, args: &[&str]| {
            let (ok, text) = run(script, args);
            assert!(ok, "{text}");
            text
        };
        let fail = |args: &[&str], message: &str| {
            let (ok, text) = run("install.ps1", args);
            assert!(!ok && text.contains(message), "{text}");
        };
        let pair = |name: &str, data: &str| (name.to_string(), data.to_string());

        let source = release.join("demo-addin.xll");
        let folder = appdata.join("demo-addin");
        let installed = folder.join("demo-addin.xll");
        let own = format!("/R \"{}\"", installed.display());

        fail(&[], "Extract all files");
        // An XLL of the other bitness: the machine field follows the PE signature.
        let good = fs::read(&excel).unwrap();
        let header = u32::from_le_bytes(good[0x3c..0x40].try_into().unwrap()) as usize;
        let mut other = good.clone();
        let is_x64 = cfg!(target_pointer_width = "64");
        let machine: u16 = if is_x64 { 0x14c } else { 0x8664 };
        other[header + 4..header + 6].copy_from_slice(&machine.to_le_bytes());
        fs::write(&source, &other).unwrap();
        let right = if is_x64 { "win-x64.zip" } else { "win-x86.zip" };
        fail(&[], &format!("Use demo-addin-1.2.3-{right}"));
        fs::write(&source, &good).unwrap();

        // Downloaded files.
        let mark = |file: &Path| PathBuf::from(format!("{}:Zone.Identifier", file.display()));
        fs::write(mark(&source), "[ZoneTransfer]\r\nZoneId=3\r\n").unwrap();
        fail(&[], "install.cmd -Unblock");
        fail(&["-Unblock", "-KeepMark"], "either");
        assert!(!folder.exists() && values(OPTIONS).is_empty());
        pass("install.ps1", &["-KeepMark"]);
        assert!(mark(&installed).exists());
        pass("install.ps1", &["-Unblock"]);
        assert!(mark(&source).exists() && !mark(&installed).exists());
        assert_eq!(values(OPTIONS), [pair("OPEN", &own)]);

        // Again: nothing changes. The uninstaller is there without the release folder.
        pass("install.ps1", &["-Unblock"]);
        assert_eq!(values(OPTIONS), [pair("OPEN", &own)]);
        assert!(folder.join("uninstall.ps1").exists() && folder.join("uninstall.cmd").exists());

        // The descriptions come and go with the version that has them.
        let descriptions = "demo-addin.intellisense.xml";
        fs::write(release.join(descriptions), "<x/>").unwrap();
        pass("install.ps1", &["-Unblock"]);
        assert_eq!(fs::read(folder.join(descriptions)).unwrap(), b"<x/>");
        fs::remove_file(release.join(descriptions)).unwrap();
        pass("install.ps1", &["-Unblock"]);
        assert!(!folder.join(descriptions).exists());
        fs::write(release.join(descriptions), "<x/>").unwrap();

        // Upgrade: duplicates, another notation, a gap and an unticked entry.
        fs::write(&installed, "old").unwrap();
        let (a, b) = ("/A \"Server.Class\"", "\"C:\\Other Tools\\demo-addin.xll\"");
        set(OPTIONS, "OPEN", a);
        set(
            OPTIONS,
            "OPEN1",
            &installed.display().to_string().to_uppercase(),
        );
        set(OPTIONS, "OPEN3", b);
        set(OPTIONS, "OPEN10", &own);
        set(OPTIONS, "OPENED", "not an entry");
        set(INACTIVE, &installed.display().to_string(), "");
        set(INACTIVE, r"C:\x.xll", "");
        let text = pass("install.ps1", &["-Unblock"]);
        assert!(
            text.contains(r"WARNING: Excel also loads C:\Other Tools"),
            "{text}"
        );
        assert_eq!(fs::read(&installed).unwrap(), good);
        let mut found = values(OPTIONS);
        found.sort();
        let kept = pair("OPENED", "not an entry");
        let want = [
            pair("OPEN", a),
            pair("OPEN1", &own),
            pair("OPEN2", b),
            kept.clone(),
        ];
        assert_eq!(found, want);
        assert_eq!(values(INACTIVE), [pair(r"C:\x.xll", "")]);

        // Uninstall keeps what it did not create.
        for (key, own) in REAL_TIME {
            let owner = if own {
                installed.as_path()
            } else {
                Path::new(r"C:\x.xll")
            };
            set(key, "xllforge", &owner.display().to_string());
        }
        assert!(folder.join(descriptions).exists());
        fs::write(folder.join("settings.ini"), "mine").unwrap();
        let text = pass("uninstall.ps1", &[]);
        assert!(text.contains("contains other files"), "{text}");
        let mut found = values(OPTIONS);
        found.sort();
        assert_eq!(found, [pair("OPEN", a), pair("OPEN1", b), kept]);
        assert_eq!(fs::read_dir(&folder).unwrap().count(), 1);
        for (key, own) in REAL_TIME {
            assert_eq!(values(key).is_empty(), own, "{key}");
        }

        // Not installed: a gap of other add-ins is none of our business.
        set(OPTIONS, "OPEN5", "gap");
        fs::remove_dir_all(&folder).unwrap();
        let text = pass("uninstall.ps1", &[]);
        assert!(text.contains("is not installed"), "{text}");
        assert!(values(OPTIONS).contains(&pair("OPEN5", "gap")));
    }
}
