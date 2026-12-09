//! Lists a POSIX/ustar tar archive without any external crate.
//!
//! QuickLook's stock ArchiveViewer counts PAX metadata records as real entries,
//! so a tar with two directories and three files reports "4 folders, 6 files".
//! The listing produced here drops those records and keeps the totals honest.

use anyhow::{bail, Result};
use serde_json::{json, Value as Json};

#[derive(Debug, Clone, PartialEq)]
pub enum Kind {
    File,
    Directory,
    Link,
    Other,
}

impl Kind {
    fn as_str(&self) -> &'static str {
        match self {
            Kind::File => "file",
            Kind::Directory => "dir",
            Kind::Link => "link",
            Kind::Other => "other",
        }
    }
}

#[derive(Debug, Clone, PartialEq)]
pub struct Entry {
    pub path: String,
    pub kind: Kind,
    pub size: u64,
}

#[derive(Debug, Default)]
pub struct Listing {
    pub entries: Vec<Entry>,
    pub total_folders: usize,
    pub total_files: usize,
    pub total_bytes: u64,
    pub skipped_metadata: usize,
}

const BLOCK: usize = 512;

pub fn list(bytes: &[u8]) -> Result<Listing> {
    if bytes.len() >= BLOCK && !looks_like_tar(&bytes[..BLOCK]) {
        bail!("tar: not an archive (bad header checksum)");
    }

    let mut listing = Listing::default();
    let mut offset = 0usize;
    let mut long_name: Option<String> = None;
    let mut pax_path: Option<String> = None;

    while offset + BLOCK <= bytes.len() {
        let header = &bytes[offset..offset + BLOCK];

        if header.iter().all(|byte| *byte == 0) {
            break;
        }

        let size = parse_number(&header[124..136]);
        let typeflag = header[156];
        let padded = offset + BLOCK + round_up(size as usize);

        match typeflag {
            // extended headers describe the next entry; they are not entries
            b'x' | b'g' => {
                if typeflag == b'x' {
                    pax_path = pax_value(body(bytes, offset, size as usize), "path");
                }
                listing.skipped_metadata += 1;
                offset = padded;
                continue;
            }
            b'L' => {
                long_name = Some(header_string(body(bytes, offset, size as usize)));
                listing.skipped_metadata += 1;
                offset = padded;
                continue;
            }
            b'K' => {
                listing.skipped_metadata += 1;
                offset = padded;
                continue;
            }
            _ => {}
        }

        let mut path = header_string(&header[0..100]);
        let prefix = header_string(&header[345..500]);
        if !prefix.is_empty() {
            path = format!("{}/{}", prefix, path);
        }
        if let Some(name) = long_name.take() {
            path = name;
        }
        if let Some(name) = pax_path.take() {
            path = name;
        }

        let kind = match typeflag {
            b'0' | 0 => Kind::File,
            b'5' => Kind::Directory,
            b'1' | b'2' => Kind::Link,
            _ => Kind::Other,
        };

        let entry_size = if kind == Kind::File { size } else { 0 };
        match kind {
            Kind::Directory => listing.total_folders += 1,
            Kind::File => {
                listing.total_files += 1;
                listing.total_bytes += entry_size;
            }
            Kind::Link | Kind::Other => {}
        }

        listing.entries.push(Entry {
            path: path.trim_end_matches('/').to_string(),
            kind,
            size: entry_size,
        });

        offset = padded;
    }

    Ok(listing)
}

pub fn describe(bytes: &[u8]) -> Result<Json> {
    let listing = list(bytes)?;
    let entries: Vec<Json> = listing
        .entries
        .iter()
        .map(|entry| {
            json!({
                "path": entry.path,
                "kind": entry.kind.as_str(),
                "size": entry.size,
            })
        })
        .collect();

    Ok(json!({
        "entries": entries,
        "folders": listing.total_folders,
        "files": listing.total_files,
        "bytes": listing.total_bytes,
        "skipped": listing.skipped_metadata,
    }))
}

fn round_up(size: usize) -> usize {
    size.saturating_add(BLOCK - 1) / BLOCK * BLOCK
}

fn body<'a>(bytes: &'a [u8], offset: usize, size: usize) -> &'a [u8] {
    let start = offset + BLOCK;
    let end = (start + size).min(bytes.len());
    bytes.get(start..end).unwrap_or(&[])
}

fn header_string(field: &[u8]) -> String {
    let end = field.iter().position(|byte| *byte == 0).unwrap_or(field.len());
    String::from_utf8_lossy(&field[..end]).trim().to_string()
}

fn pax_value(body: &[u8], key: &str) -> Option<String> {
    // Records look like "<length> <key>=<value>\n"; the length counts the whole
    // record, prefix included.
    let mut rest = body;
    while !rest.is_empty() {
        let space = rest.iter().position(|byte| *byte == b' ')?;
        let length: usize = std::str::from_utf8(&rest[..space]).ok()?.parse().ok()?;
        if length == 0 || length > rest.len() {
            return None;
        }

        let record = String::from_utf8_lossy(&rest[space + 1..length]).into_owned();
        if let Some((name, value)) = record.trim_end_matches('\n').split_once('=') {
            if name == key {
                return Some(value.to_string());
            }
        }

        rest = &rest[length..];
    }

    None
}

fn parse_number(field: &[u8]) -> u64 {
    // Base-256 (high bit set) is used when the value does not fit in octal.
    if field.first().map(|byte| byte & 0x80 != 0).unwrap_or(false) {
        let mut value: u64 = 0;
        for byte in &field[1..] {
            value = (value << 8) | u64::from(*byte);
        }
        return value;
    }

    let text = header_string(field);
    if text.is_empty() {
        return 0;
    }

    u64::from_str_radix(&text, 8).unwrap_or(0)
}

fn looks_like_tar(header: &[u8]) -> bool {
    let stored = parse_number(&header[148..156]);

    let mut sum: u64 = 0;
    for (index, byte) in header.iter().enumerate() {
        let value = if (148..156).contains(&index) { b' ' } else { *byte };
        sum += u64::from(value);
    }

    sum == stored
}

#[cfg(test)]
mod tests {
    use super::*;

    fn header(name: &str, size: usize, typeflag: u8) -> Vec<u8> {
        let mut block = vec![0u8; BLOCK];
        block[..name.len()].copy_from_slice(name.as_bytes());
        let octal = format!("{:011o}\0", size);
        block[124..136].copy_from_slice(octal.as_bytes());
        block[156] = typeflag;
        block[257..263].copy_from_slice(b"ustar\0");
        block[263..265].copy_from_slice(b"00");

        block[148..156].copy_from_slice(b"        ");
        let sum: u32 = block.iter().map(|byte| u32::from(*byte)).sum();
        let octal = format!("{:06o}\0 ", sum);
        block[148..156].copy_from_slice(octal.as_bytes());
        block
    }

    fn append(archive: &mut Vec<u8>, name: &str, size: usize, typeflag: u8, body: &[u8]) {
        archive.extend_from_slice(&header(name, size, typeflag));
        archive.extend_from_slice(body);
        archive.extend(std::iter::repeat(0).take(round_up(size) - size));
    }

    fn pax(records: &[(&str, &str)]) -> Vec<u8> {
        let mut body = Vec::new();
        for (key, value) in records {
            let payload = format!("{}={}\n", key, value);
            // the length prefix counts itself, so iterate until it is stable
            let mut length = payload.len() + 2;
            loop {
                let candidate = format!("{} {}", length, payload);
                if candidate.len() == length {
                    break;
                }
                length = candidate.len();
            }
            body.extend_from_slice(format!("{} {}", length, payload).as_bytes());
        }
        body
    }

    fn sample() -> Vec<u8> {
        let mut archive = Vec::new();

        let records = pax(&[("mtime", "1765000000")]);
        append(&mut archive, "././@PaxHeader", records.len(), b'x', &records);

        append(&mut archive, "docs/", 0, b'5', &[]);
        append(&mut archive, "docs/readme.txt", 12, b'0', b"hello world\n");
        append(&mut archive, "data/", 0, b'5', &[]);
        append(&mut archive, "data/sub.bin", 4, b'0', b"abcd");
        archive.extend_from_slice(&vec![0u8; BLOCK * 2]);
        archive
    }

    #[test]
    fn ignores_pax_metadata_and_counts_real_entries() {
        let listing = list(&sample()).unwrap();
        assert_eq!(listing.total_folders, 2);
        assert_eq!(listing.total_files, 2);
        assert_eq!(listing.total_bytes, 16);
        assert_eq!(listing.skipped_metadata, 1);
        assert_eq!(
            listing.entries.iter().map(|entry| entry.path.as_str()).collect::<Vec<_>>(),
            vec!["docs", "docs/readme.txt", "data", "data/sub.bin"]
        );
    }

    #[test]
    fn applies_a_pax_path_override_to_the_next_entry() {
        let mut archive = Vec::new();
        let records = pax(&[("path", "renamed/long name.txt")]);
        append(&mut archive, "././@PaxHeader", records.len(), b'x', &records);
        append(&mut archive, "short.txt", 3, b'0', b"abc");
        archive.extend_from_slice(&vec![0u8; BLOCK]);

        let listing = list(&archive).unwrap();
        assert_eq!(listing.entries.len(), 1);
        assert_eq!(listing.entries[0].path, "renamed/long name.txt");
        assert_eq!(listing.total_bytes, 3);
    }

    #[test]
    fn rejects_non_archives() {
        assert!(list(&vec![b'x'; BLOCK]).is_err());
    }
}
