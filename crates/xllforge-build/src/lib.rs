//! Adds Windows version information (Properties > Details in Explorer) to an XLL.
//!
//! ```no_run
//! // build.rs
//! xllforge_build::VersionInfo::new()
//!     .company_name("Example Ltd")
//!     .embed();
//! ```
//!
//! The compiled resource file is written directly, so `rc.exe` is not needed.
//! `link.exe` reads `.res` files itself.

#![forbid(unsafe_code)]

use std::path::Path;
use std::{env, fs};

/// US English and UTF-16, for the resource and its string table.
const LANGUAGE: u16 = 0x0409;
const CODE_PAGE: u16 = 0x04b0;

/// The version information of the add-in that is being built.
///
/// Empty texts are left out of the file.
#[derive(Clone, Debug)]
pub struct VersionInfo {
    version: String,
    internal_name: String,
    product_name: String,
    company_name: String,
    file_description: String,
    legal_copyright: String,
    original_filename: String,
}

impl VersionInfo {
    /// Takes the values from the package that the build script belongs to:
    ///
    /// | Field | Default |
    /// |---|---|
    /// | Product name | Package name |
    /// | File and product version | Package version |
    /// | Company name | Authors without mail addresses |
    /// | File description | Description, or else the package name |
    /// | Copyright | None |
    /// | Original file name | `<package name>.xll` |
    #[allow(clippy::new_without_default)] // It reads the environment.
    pub fn new() -> Self {
        Self::from_vars(|name| env::var(name).unwrap_or_default())
    }

    fn from_vars(var: impl Fn(&str) -> String) -> Self {
        let name = var("CARGO_PKG_NAME");
        let description = var("CARGO_PKG_DESCRIPTION");
        let authors = var("CARGO_PKG_AUTHORS");
        let authors: Vec<&str> = authors
            .split(':')
            .map(|author| author.split('<').next().unwrap_or("").trim())
            .filter(|author| !author.is_empty())
            .collect();
        VersionInfo {
            version: var("CARGO_PKG_VERSION"),
            internal_name: name.clone(),
            product_name: name.clone(),
            company_name: authors.join(", "),
            file_description: match description.trim() {
                "" => name.clone(),
                text => text.into(),
            },
            legal_copyright: String::new(),
            original_filename: format!("{name}.xll"),
        }
    }

    pub fn product_name(mut self, text: impl Into<String>) -> Self {
        self.product_name = text.into();
        self
    }

    pub fn company_name(mut self, text: impl Into<String>) -> Self {
        self.company_name = text.into();
        self
    }

    pub fn file_description(mut self, text: impl Into<String>) -> Self {
        self.file_description = text.into();
        self
    }

    pub fn legal_copyright(mut self, text: impl Into<String>) -> Self {
        self.legal_copyright = text.into();
        self
    }

    pub fn original_filename(mut self, text: impl Into<String>) -> Self {
        self.original_filename = text.into();
        self
    }

    /// Links the information into the `cdylib` of the package. Does nothing for
    /// targets other than Windows MSVC.
    ///
    /// # Panics
    ///
    /// If it is not called from a build script, if the resource file cannot be
    /// written, or if the texts exceed the 64 KiB that the format allows.
    pub fn embed(self) {
        let var = |name: &str| env::var(name).unwrap_or_default();
        if var("CARGO_CFG_TARGET_OS") != "windows" || var("CARGO_CFG_TARGET_ENV") != "msvc" {
            return;
        }
        let out_dir = env::var_os("OUT_DIR").expect("embed() must be called from build.rs");
        let file = Path::new(&out_dir).join("xllforge-version.res");
        fs::write(&file, self.resource_file())
            .unwrap_or_else(|e| panic!("cannot write {}: {e}", file.display()));
        println!("cargo:rustc-cdylib-link-arg={}", file.display());
    }

    /// A `.res` file with one VERSIONINFO resource.
    fn resource_file(&self) -> Vec<u8> {
        // Every 32-bit resource file starts with an empty entry.
        let mut out = resource_header(0, 0, 0, 0, 0);
        let data = self.version_resource();
        // Type 16 is RT_VERSION. The resource must have the id 1. 0x30 is
        // MOVEABLE | PURE, which rc.exe sets too; Windows ignores it.
        out.extend(resource_header(data.len(), 16, 1, 0x30, LANGUAGE));
        out.extend(data);
        align(&mut out);
        out
    }

    fn version_resource(&self) -> Vec<u8> {
        let (numbers, prerelease) = numeric_version(&self.version);
        let [major, minor, patch] = numbers.map(u32::from);
        let (high, low) = (major << 16 | minor, patch << 16);
        // VS_FIXEDFILEINFO
        let fixed: [u32; 13] = [
            0xfeef_04bd, // signature
            0x0001_0000, // structure version
            high,        // file version
            low,
            high, // product version
            low,
            0x3f,                                 // valid flags
            if prerelease { 0x02 } else { 0x00 }, // VS_FF_PRERELEASE
            0x0004_0004,                          // VOS_NT_WINDOWS32
            2,                                    // VFT_DLL
            0,                                    // subtype
            0,                                    // date
            0,
        ];
        let fixed: Vec<u8> = fixed.iter().flat_map(|n| n.to_le_bytes()).collect();

        let strings: Vec<Vec<u8>> = [
            ("CompanyName", &self.company_name),
            ("FileDescription", &self.file_description),
            ("FileVersion", &self.version),
            ("InternalName", &self.internal_name),
            ("LegalCopyright", &self.legal_copyright),
            ("OriginalFilename", &self.original_filename),
            ("ProductName", &self.product_name),
            ("ProductVersion", &self.version),
        ]
        .into_iter()
        .filter(|(_, text)| !text.is_empty())
        .map(|(key, text)| node(key, Value::Text(text), &[]))
        .collect();
        let table = format!("{LANGUAGE:04X}{CODE_PAGE:04X}");
        let table = node(&table, Value::None, &strings);
        let translation: Vec<u8> = [LANGUAGE, CODE_PAGE]
            .iter()
            .flat_map(|n| n.to_le_bytes())
            .collect();
        let translation = node("Translation", Value::Binary(&translation), &[]);
        node(
            "VS_VERSION_INFO",
            Value::Binary(&fixed),
            &[
                node("StringFileInfo", Value::None, &[table]),
                node("VarFileInfo", Value::None, &[translation]),
            ],
        )
    }
}

/// Major, minor and patch, and whether there is a pre-release part. Windows
/// stores 16 bits per number; larger ones are capped.
fn numeric_version(version: &str) -> ([u16; 3], bool) {
    let version = version.split('+').next().unwrap_or("");
    let (core, prerelease) = match version.split_once('-') {
        Some((core, _)) => (core, true),
        None => (version, false),
    };
    let mut numbers = [0; 3];
    for (number, text) in numbers.iter_mut().zip(core.split('.')) {
        *number = text.parse::<u64>().unwrap_or(0).min(0xffff) as u16;
    }
    (numbers, prerelease)
}

/// RESOURCEHEADER with a numeric type and name.
fn resource_header(size: usize, kind: u16, id: u16, flags: u16, language: u16) -> Vec<u8> {
    let mut out = Vec::new();
    out.extend((size as u32).to_le_bytes());
    out.extend(32u32.to_le_bytes()); // size of this header
    for n in [0xffff, kind, 0xffff, id, 0, 0, flags, language] {
        out.extend(n.to_le_bytes());
    }
    out.extend([0; 8]); // version, characteristics
    out
}

enum Value<'a> {
    None,
    Text(&'a str),
    Binary(&'a [u8]),
}

/// One block of the version resource: length, value length, type, key, value and
/// child blocks, each part starting at a multiple of four bytes.
fn node(key: &str, value: Value, children: &[Vec<u8>]) -> Vec<u8> {
    let utf16 = |text: &str| -> Vec<u8> {
        // A NUL inside the text would end it early.
        let units = text.encode_utf16().filter(|u| *u != 0).chain([0]);
        units.flat_map(u16::to_le_bytes).collect()
    };
    let (kind, value, value_length) = match value {
        Value::None => (1, Vec::new(), 0),
        Value::Binary(bytes) => (0, bytes.to_vec(), bytes.len()),
        // Counted in UTF-16 units, not in bytes.
        Value::Text(text) => {
            let bytes = utf16(text);
            let units = bytes.len() / 2;
            (1, bytes, units)
        }
    };
    let mut out = vec![0; 6];
    out.extend(utf16(key));
    align(&mut out);
    out.extend(value);
    for child in children {
        align(&mut out);
        out.extend(child);
    }
    let length = u16::try_from(out.len()).expect("the version information exceeds 64 KiB");
    for (at, n) in [(0, length), (2, value_length as u16), (4, kind)] {
        out[at..at + 2].copy_from_slice(&n.to_le_bytes());
    }
    out
}

fn align(bytes: &mut Vec<u8>) {
    bytes.resize(bytes.len().next_multiple_of(4), 0);
}

#[cfg(test)]
mod tests {
    use super::*;

    fn u16_at(bytes: &[u8], at: usize) -> usize {
        usize::from(u16::from_le_bytes([bytes[at], bytes[at + 1]]))
    }

    fn u32_at(bytes: &[u8], at: usize) -> u32 {
        u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
    }

    fn text(bytes: &[u8]) -> String {
        let units: Vec<u16> = (0..bytes.len() / 2)
            .map(|i| u16_at(bytes, i * 2) as u16)
            .collect();
        String::from_utf16(&units).unwrap()
    }

    /// A block read back from the bytes.
    struct Node {
        key: String,
        value: Vec<u8>,
        children: Vec<Node>,
    }

    impl Node {
        fn read(bytes: &[u8]) -> Node {
            let length = u16_at(bytes, 0);
            let bytes = &bytes[..length];
            let is_text = u16_at(bytes, 4) == 1;
            let value_size = u16_at(bytes, 2) * if is_text { 2 } else { 1 };
            let key_end = (6..length)
                .step_by(2)
                .find(|i| u16_at(bytes, *i) == 0)
                .unwrap();
            let value_at = (key_end + 2).next_multiple_of(4);
            let mut at = (value_at + value_size).next_multiple_of(4);
            let mut children = Vec::new();
            while at < length {
                children.push(Node::read(&bytes[at..]));
                at = (at + u16_at(bytes, at)).next_multiple_of(4);
            }
            let value = match value_size {
                0 => Vec::new(),
                n => bytes[value_at..value_at + n].to_vec(),
            };
            Node {
                key: text(&bytes[6..key_end]),
                value,
                children,
            }
        }
    }

    /// Checks the file structure and returns the root block.
    fn read_file(file: &[u8]) -> Node {
        assert_eq!(file.len() % 4, 0);
        let empty = [0, 32, 0xffff, 0xffff, 0, 0, 0, 0];
        assert_eq!(
            [0, 4, 8, 12, 16, 20, 24, 28].map(|i| u32_at(file, i)),
            empty
        );
        let entry = &file[32..];
        assert_eq!(u32_at(entry, 4), 32);
        assert_eq!(
            [8, 10, 12, 14].map(|i| u16_at(entry, i)),
            [0xffff, 16, 0xffff, 1]
        );
        assert_eq!(u16_at(entry, 22), 0x0409);
        let size = u32_at(entry, 0) as usize;
        assert_eq!(file.len(), 64 + size.next_multiple_of(4));
        assert_eq!(u16_at(entry, 32), size);
        Node::read(&entry[32..32 + size])
    }

    fn strings(root: &Node) -> Vec<(String, String)> {
        let info = &root.children[0];
        assert_eq!(info.key, "StringFileInfo");
        assert_eq!(info.children[0].key, "040904B0");
        let entries = info.children[0].children.iter();
        entries
            .map(|n| {
                let value = text(&n.value);
                (n.key.clone(), value.strip_suffix('\0').unwrap().to_string())
            })
            .collect()
    }

    fn sample(changes: &[(&str, &str)]) -> VersionInfo {
        VersionInfo::from_vars(|name| {
            let defaults = [
                ("CARGO_PKG_NAME", "my-addin"),
                ("CARGO_PKG_VERSION", "1.2.3"),
                ("CARGO_PKG_AUTHORS", "Ann <ann@example.com>:Bob"),
                ("CARGO_PKG_DESCRIPTION", "Does things"),
            ];
            let mut vars = changes.iter().chain(&defaults);
            let found = vars.find(|(n, _)| *n == name);
            found
                .unwrap_or_else(|| panic!("unexpected variable {name}"))
                .1
                .into()
        })
    }

    fn owned(pairs: &[(&str, &str)]) -> Vec<(String, String)> {
        let pairs = pairs.iter();
        pairs.map(|(a, b)| (a.to_string(), b.to_string())).collect()
    }

    #[test]
    fn defaults_come_from_the_package() {
        let root = read_file(&sample(&[]).resource_file());
        assert_eq!(root.key, "VS_VERSION_INFO");
        let fixed: Vec<u32> = (0..13).map(|i| u32_at(&root.value, i * 4)).collect();
        let version = [0x0001_0002, 0x0003_0000];
        assert_eq!(fixed[0], 0xfeef_04bd);
        assert_eq!(fixed[2..4], version);
        assert_eq!(fixed[4..6], version);
        assert_eq!(fixed[7], 0);
        assert_eq!(
            strings(&root),
            owned(&[
                ("CompanyName", "Ann, Bob"),
                ("FileDescription", "Does things"),
                ("FileVersion", "1.2.3"),
                ("InternalName", "my-addin"),
                ("OriginalFilename", "my-addin.xll"),
                ("ProductName", "my-addin"),
                ("ProductVersion", "1.2.3"),
            ])
        );
        let var = &root.children[1];
        assert_eq!(var.key, "VarFileInfo");
        assert_eq!(var.children[0].key, "Translation");
        assert_eq!(var.children[0].value, [0x09, 0x04, 0xb0, 0x04]);
        assert_eq!(root.children.len(), 2);
    }

    #[test]
    fn texts_can_be_replaced() {
        // Different lengths exercise the padding.
        for n in 0..5 {
            let company = "회사 😀".to_string() + &"x".repeat(n);
            let info = sample(&[])
                .product_name("Product")
                .company_name(&company)
                .file_description("Text")
                .legal_copyright("© 2026")
                .original_filename("other.xll");
            assert_eq!(
                strings(&read_file(&info.resource_file())),
                owned(&[
                    ("CompanyName", &company),
                    ("FileDescription", "Text"),
                    ("FileVersion", "1.2.3"),
                    ("InternalName", "my-addin"),
                    ("LegalCopyright", "© 2026"),
                    ("OriginalFilename", "other.xll"),
                    ("ProductName", "Product"),
                    ("ProductVersion", "1.2.3"),
                ])
            );
        }
    }

    #[test]
    fn missing_metadata() {
        let info = sample(&[("CARGO_PKG_AUTHORS", ""), ("CARGO_PKG_DESCRIPTION", "")]);
        let strings = strings(&read_file(&info.resource_file()));
        assert!(!strings.iter().any(|(key, _)| key == "CompanyName"));
        assert!(strings.contains(&("FileDescription".into(), "my-addin".into())));
    }

    #[test]
    fn versions() {
        assert_eq!(numeric_version("1.2.3"), ([1, 2, 3], false));
        assert_eq!(numeric_version("1.2.3-beta.1+x-y"), ([1, 2, 3], true));
        assert_eq!(numeric_version("1.70000.3+x-y"), ([1, 0xffff, 3], false));
        let file = sample(&[("CARGO_PKG_VERSION", "1.0.0-rc.1")]).resource_file();
        assert_eq!(u32_at(&read_file(&file).value, 28), 2);
    }

    #[test]
    #[should_panic(expected = "exceeds 64 KiB")]
    fn oversized_text() {
        sample(&[]).company_name("x".repeat(40_000)).resource_file();
    }
}
