//! Reads the export names of a PE file (PE32 and PE32+).

use crate::Target;

/// Little-endian, bounds-checked access.
struct Bytes<'a>(&'a [u8]);

impl Bytes<'_> {
    fn array<const N: usize>(&self, at: usize) -> Result<[u8; N], String> {
        at.checked_add(N)
            .and_then(|end| self.0.get(at..end))
            .and_then(|s| s.try_into().ok())
            .ok_or_else(|| format!("truncated PE file: no {N} bytes at offset {at:#x}"))
    }

    fn u16(&self, at: usize) -> Result<usize, String> {
        self.array(at).map(|b| usize::from(u16::from_le_bytes(b)))
    }

    fn u32(&self, at: usize) -> Result<usize, String> {
        self.array(at).map(|b| u32::from_le_bytes(b) as usize)
    }

    fn c_str(&self, at: usize) -> Result<String, String> {
        let tail = self.0.get(at..).ok_or("string outside the file")?;
        let len = tail
            .iter()
            .position(|b| *b == 0)
            .ok_or("unterminated string")?;
        Ok(String::from_utf8_lossy(&tail[..len]).into_owned())
    }
}

/// Offset of the PE signature.
fn header(pe: &Bytes) -> Result<usize, String> {
    if !pe.0.starts_with(b"MZ") {
        return Err("not a PE file: no MZ signature".into());
    }
    let header = pe.u32(0x3c)?;
    if pe.array::<4>(header)? != *b"PE\0\0" {
        return Err("not a PE file: no PE signature".into());
    }
    Ok(header)
}

/// The Excel that can load the file.
pub fn target(file: &[u8]) -> Result<Target, String> {
    let pe = Bytes(file);
    match pe.u16(header(&pe)? + 4)? {
        0x8664 => Ok(Target::X64),
        0x14c => Ok(Target::X86),
        machine => Err(format!("unknown machine type {machine:#x}")),
    }
}

/// Names in the export table, in table (sorted) order. Empty without a table.
pub fn exports(file: &[u8]) -> Result<Vec<String>, String> {
    let pe = Bytes(file);
    let header = header(&pe)?;
    let section_count = pe.u16(header + 6)?;
    let optional_size = pe.u16(header + 20)?;
    let optional = header + 24;
    // Offset of NumberOfRvaAndSizes; the data directories follow it.
    let directories = optional
        + match pe.u16(optional)? {
            0x10b => 92,
            0x20b => 108,
            magic => return Err(format!("unknown optional header magic {magic:#x}")),
        };
    if pe.u32(directories)? == 0 {
        return Ok(Vec::new());
    }
    let table_rva = pe.u32(directories + 4)?;
    if table_rva == 0 {
        return Ok(Vec::new());
    }

    let sections = (0..section_count)
        .map(|i| {
            let at = optional + optional_size + i * 40;
            // (virtual address, raw size, raw offset)
            Ok((pe.u32(at + 12)?, pe.u32(at + 16)?, pe.u32(at + 20)?))
        })
        .collect::<Result<Vec<_>, String>>()?;
    let offset = |rva: usize| {
        sections
            .iter()
            .find(|(start, size, _)| (*start..start + size).contains(&rva))
            .map(|(start, _, raw)| rva - start + raw)
            .ok_or_else(|| format!("RVA {rva:#x} is outside every section"))
    };

    let table = offset(table_rva)?;
    let count = pe.u32(table + 24)?;
    if count == 0 {
        return Ok(Vec::new());
    }
    let names = offset(pe.u32(table + 32)?)?;
    (0..count)
        .map(|i| pe.c_str(offset(pe.u32(names + i * 4)?)?))
        .collect()
}

/// True for stdcall (`_name@8`) and C++ (`?name@@...`) decorated names.
pub fn is_decorated(name: &str) -> bool {
    let stdcall = name.strip_prefix('_').and_then(|n| n.rsplit_once('@'));
    name.starts_with('?')
        || stdcall.is_some_and(|(_, n)| !n.is_empty() && n.bytes().all(|b| b.is_ascii_digit()))
}

#[cfg(test)]
pub mod tests {
    use super::*;

    /// Builds a one-section image whose export table lists `names`.
    pub fn fixture(pe32_plus: bool, names: &[&str]) -> Vec<u8> {
        const RVA: usize = 0x1000;
        const RAW: usize = 0x400;
        let (magic, directories, optional_size) = if pe32_plus {
            (0x20b_u16, 108, 240)
        } else {
            (0x10b, 92, 224)
        };
        let mut f = vec![0u8; RAW + 0x400];
        let put = |f: &mut Vec<u8>, at: usize, bytes: &[u8]| {
            f[at..at + bytes.len()].copy_from_slice(bytes);
        };
        let put32 = |f: &mut Vec<u8>, at: usize, n: usize| {
            f[at..at + 4].copy_from_slice(&(n as u32).to_le_bytes());
        };
        let header = 0x80;
        put(&mut f, 0, b"MZ");
        put32(&mut f, 0x3c, header);
        put(&mut f, header, b"PE\0\0");
        put(&mut f, header + 6, &1u16.to_le_bytes());
        put(&mut f, header + 20, &(optional_size as u16).to_le_bytes());
        let optional = header + 24;
        put(&mut f, optional, &magic.to_le_bytes());
        put32(&mut f, optional + directories, 16);
        put32(&mut f, optional + directories + 4, RVA);
        let section = optional + optional_size;
        put(&mut f, section, b".rdata");
        put32(&mut f, section + 12, RVA);
        put32(&mut f, section + 16, 0x400);
        put32(&mut f, section + 20, RAW);
        // Export directory, then the name pointers, then the strings.
        put32(&mut f, RAW + 24, names.len());
        put32(&mut f, RAW + 32, RVA + 40);
        let mut string = 40 + names.len() * 4;
        for (i, name) in names.iter().enumerate() {
            put32(&mut f, RAW + 40 + i * 4, RVA + string);
            put(&mut f, RAW + string, name.as_bytes());
            string += name.len() + 1;
        }
        f
    }

    #[test]
    fn reads_both_formats() {
        for plus in [false, true] {
            let names = ["_xf_add@16", "xlAutoFree12", "xlAutoOpen"];
            assert_eq!(exports(&fixture(plus, &names)).unwrap(), names);
            assert!(exports(&fixture(plus, &[])).unwrap().is_empty());
        }
    }

    #[test]
    fn no_export_table() {
        let mut file = fixture(true, &["a"]);
        file[0x80 + 24 + 112..][..4].fill(0);
        assert!(exports(&file).unwrap().is_empty());
    }

    #[test]
    fn malformed_files_are_errors_not_panics() {
        assert!(exports(b"").is_err());
        assert!(exports(b"MZ").is_err());
        assert!(exports(&[0; 512]).is_err());
        let file = fixture(true, &["name"]);
        for len in 0..file.len() {
            let _ = exports(&file[..len]);
        }
        for at in 0..0x500 {
            let mut bad = file.clone();
            bad[at] = 0xff;
            let _ = exports(&bad);
        }
    }

    #[test]
    fn decoration() {
        for name in ["_xlAutoOpen@0", "_f@16", "?f@@YAXXZ"] {
            assert!(is_decorated(name), "{name}");
        }
        for name in ["xlAutoOpen", "_f", "_f@", "_f@x", "f@4", ""] {
            assert!(!is_decorated(name), "{name}");
        }
    }
}
