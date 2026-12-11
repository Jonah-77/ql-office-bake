//! Pulls the preview picture out of an .xmind package.
//!
//! XMind stores the same image it shows in the file list as an ordinary zip
//! entry (`Thumbnails/thumbnail.png`). The community plugin
//! `QuickLook.Plugin.XMindThumbnailViewer` 1.1.0 went looking for it itself and
//! threw a `NullReferenceException` on packages where the entry it expected was
//! not there; that exception was never observed, and the .NET finalizer rethrew
//! it on its own thread, which ends the whole QuickLook process with no dialog at
//! all. In one week of the host's exception log it appears five times, several of
//! them on the finalizer thread. Files saved without a preview therefore took the
//! host down with them.
//!
//! Here "no picture" is an ordinary return value, so it stays a preview.

use anyhow::{Context, Result};
use std::path::Path;

use crate::pkg;

/// A preview image has no business being larger than this.
const MAX_THUMBNAIL_BYTES: u64 = 64 * 1024 * 1024;

pub struct Thumbnail {
    pub width: u32,
    pub height: u32,
}

/// How likely a zip entry is the preview image. Higher wins.
fn score(name: &str) -> Option<u8> {
    let name = name.to_ascii_lowercase();

    // XMind writes `Thumbnails/thumbnail.png`; a few exporters save the same
    // picture as `.jpg`, which is why the name checks below are about the
    // basename and the header check decides whether the bytes are usable.
    let image = name.ends_with(".png") || name.ends_with(".jpg") || name.ends_with(".jpeg");
    if !image {
        return None;
    }

    if name == "thumbnails/thumbnail.png" || name == "thumbnails/thumbnail.jpg" {
        return Some(4);
    }
    if name.ends_with("thumbnail.png") || name.ends_with("thumbnail.jpg") {
        return Some(3);
    }
    if name.starts_with("thumbnails/") {
        return Some(2);
    }
    if !name.contains('/') {
        return Some(1);
    }
    None
}

/// Reads the picture, writes it to `destination` and reports its pixel size.
/// `Ok(None)` means the package is fine but carries no preview image.
pub fn extract(source: &Path, destination: &Path) -> Result<Option<Thumbnail>> {
    let mut package = pkg::open(source)?;

    let mut candidates: Vec<(u8, String)> = package
        .names
        .iter()
        .filter_map(|name| score(name).map(|score| (score, name.clone())))
        .collect();
    candidates.sort_by(|left, right| right.0.cmp(&left.0));

    for (_, name) in candidates {
        let bytes = match package.read(&name)? {
            Some(bytes) => bytes,
            None => continue,
        };

        if bytes.len() as u64 > MAX_THUMBNAIL_BYTES {
            continue;
        }

        // A declared "thumbnail.png" that turns out to be something else is not
        // worth failing the preview over: try the next candidate instead.
        let size = match dimensions(&bytes) {
            Some(size) => size,
            None => continue,
        };

        std::fs::write(destination, &bytes)
            .with_context(|| format!("写不进 {}", destination.display()))?;

        return Ok(Some(Thumbnail {
            width: size.0,
            height: size.1,
        }));
    }

    Ok(None)
}

/// PNG and JPEG headers only — the pixels are decoded by WPF, not here.
fn dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    png_dimensions(bytes).or_else(|| jpeg_dimensions(bytes))
}

fn png_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    if bytes.len() < 24 || &bytes[0..8] != b"\x89PNG\r\n\x1a\n" || &bytes[12..16] != b"IHDR" {
        return None;
    }

    let width = u32::from_be_bytes([bytes[16], bytes[17], bytes[18], bytes[19]]);
    let height = u32::from_be_bytes([bytes[20], bytes[21], bytes[22], bytes[23]]);

    (width > 0 && height > 0).then_some((width, height))
}

fn jpeg_dimensions(bytes: &[u8]) -> Option<(u32, u32)> {
    if bytes.len() < 4 || bytes[0] != 0xFF || bytes[1] != 0xD8 {
        return None;
    }

    let mut index = 2;
    while index + 9 < bytes.len() {
        if bytes[index] != 0xFF {
            index += 1;
            continue;
        }

        let marker = bytes[index + 1];
        // SOF0..SOF15, minus the four markers in that range that are not frames
        if (0xC0..=0xCF).contains(&marker) && !matches!(marker, 0xC4 | 0xC8 | 0xCC) {
            let height = u16::from_be_bytes([bytes[index + 5], bytes[index + 6]]) as u32;
            let width = u16::from_be_bytes([bytes[index + 7], bytes[index + 8]]) as u32;
            return (width > 0 && height > 0).then_some((width, height));
        }

        let length = u16::from_be_bytes([bytes[index + 2], bytes[index + 3]]) as usize;
        if length < 2 {
            return None;
        }

        index += 2 + length;
    }

    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ranks_the_documented_entry_first() {
        assert_eq!(score("Thumbnails/thumbnail.png"), Some(4));
        assert_eq!(score("thumbnails/THUMBNAIL.PNG"), Some(4));
        assert_eq!(score("Thumbnails/thumbnail.jpg"), Some(4));
        assert_eq!(score("content/thumbnail.png"), Some(3));
        assert_eq!(score("Thumbnails/preview.png"), Some(2));
        assert_eq!(score("logo.png"), Some(1));
        assert_eq!(score("content.json"), None);
        assert_eq!(score("Thumbnails/thumbnail.webp"), None);
    }

    #[test]
    fn reads_png_size() {
        let mut bytes = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
        bytes.extend_from_slice(&480u32.to_be_bytes());
        bytes.extend_from_slice(&320u32.to_be_bytes());
        bytes.extend_from_slice(&[8, 2, 0, 0, 0]);
        assert_eq!(dimensions(&bytes), Some((480, 320)));
    }

    #[test]
    fn reads_jpeg_size() {
        let bytes = [
            0xFF, 0xD8, // SOI
            0xFF, 0xE0, 0x00, 0x06, 0x4A, 0x46, 0x49, 0x46, // APP0, 4-byte payload
            0xFF, 0xC0, 0x00, 0x11, 0x08, 0x01, 0x40, 0x01, 0xE0, // SOF0, 320x480
            0x03, 0x01, 0x11, 0x00,
        ];
        assert_eq!(dimensions(&bytes), Some((480, 320)));
    }

    #[test]
    fn rejects_a_fake_thumbnail() {
        assert_eq!(dimensions(b"this is not an image at all"), None);
    }
}
