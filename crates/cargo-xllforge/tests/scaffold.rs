//! Creates an add-in in a temporary directory and builds it like a user would.

use std::path::Path;
use std::process::Command;
use std::{env, fs};

#[test]
fn new_add_in_builds() {
    let checkout = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    // Outside the workspace: `cargo new` would add the package to it.
    let dir = env::temp_dir().join(format!("cargo-xllforge-new-{}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();
    let run = |command: &mut Command| {
        let output = command.env_remove("CARGO_TARGET_DIR").output().unwrap();
        let text = String::from_utf8_lossy(&output.stderr).into_owned();
        assert!(output.status.success(), "{command:?}\n{text}");
    };
    let tool = || Command::new(env!("CARGO_BIN_EXE_cargo-xllforge"));

    // cargo passes "xllforge" as the first argument.
    run(tool()
        .current_dir(&dir)
        .args(["xllforge", "new", "my-demo", "--xllforge-path"])
        .arg(&checkout));
    let root = dir.join("my-demo");
    // The same dependency versions as here, which are already downloaded.
    fs::copy(checkout.join("Cargo.lock"), root.join("Cargo.lock")).unwrap();
    run(Command::new(env!("CARGO"))
        .current_dir(&root)
        .args(["test", "--offline"]));

    // Existing directories are not touched.
    let again = tool()
        .current_dir(&dir)
        .args(["new", "my-demo"])
        .output()
        .unwrap();
    assert!(!again.status.success());

    if cfg!(all(windows, target_env = "msvc")) {
        let arch = if cfg!(target_arch = "x86") {
            "x86"
        } else {
            "x64"
        };
        run(tool()
            .current_dir(root.join("src"))
            .args(["xllforge", "build", "--target", arch]));
        let xll = root.join(format!("dist/win-{arch}/my-demo.xll"));
        let data = fs::read(&xll).unwrap();
        for text in ["VS_VERSION_INFO", "OriginalFilename\0", "my-demo.xll\0"] {
            let bytes: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
            let found = data.windows(bytes.len()).any(|w| w == bytes);
            assert!(found, "{text:?} is not in the XLL");
        }
        run(tool()
            .args(["exports", "--forbid-decorated", "--require"])
            .arg("xlAutoOpen,xlAutoFree12,xf_mydemo_add")
            .arg(&xll));
    }
    fs::remove_dir_all(&dir).unwrap();
}
