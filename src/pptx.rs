//! Bakes an explicit East Asian font into the slide theme.
//!
//! Syncfusion converts a deck to PDF by walking `<a:ea typeface="...">` and never
//! falls back to the per-script entries (`<a:font script="Hans" .../>`). A deck
//! saved with the stock Office theme carries an empty `<a:ea typeface=""/>`, so
//! every CJK run disappears from the preview while PowerPoint itself renders it
//! fine. Filling that slot with the deck's own Hans face keeps the text.

use std::collections::HashMap;
use std::path::Path;

use anyhow::Result;

use crate::pkg;

const FALLBACK_EA: &str = "Microsoft YaHei";
const THEME_PREFIX: &str = "ppt/theme/";
const THEME_SUFFIX: &str = ".xml";
const EMPTY_EA: &str = "<a:ea typeface=\"\"";

/// True when at least one theme still leaves the East Asian slot empty.
pub fn needs_bake(path: &Path) -> Result<bool> {
    let mut package = pkg::open(path)?;
    let names = package.names.clone();

    for name in names {
        if !is_theme(&name) {
            continue;
        }
        if let Some(text) = package.read_text(&name)? {
            if text.contains(EMPTY_EA) {
                return Ok(true);
            }
        }
    }

    Ok(false)
}

/// Writes `dst` with every empty `<a:ea>` filled. Returns the number of themes
/// that were rewritten (0 means nothing to do and nothing was written).
pub fn bake(src: &Path, dst: &Path) -> Result<usize> {
    let mut package = pkg::open(src)?;
    let names = package.names.clone();
    let mut replacements: HashMap<String, Vec<u8>> = HashMap::new();

    for name in names {
        if !is_theme(&name) {
            continue;
        }

        let text = match package.read_text(&name)? {
            Some(text) => text,
            None => continue,
        };

        if !text.contains(EMPTY_EA) {
            continue;
        }

        let font = hans_font(&text).unwrap_or(FALLBACK_EA);
        let (patched, filled) = fill_empty_ea(&text, font);
        if filled > 0 {
            replacements.insert(name, patched.into_bytes());
        }
    }

    if replacements.is_empty() {
        return Ok(0);
    }

    pkg::rewrite(&mut package, dst, &replacements, &[])?;
    Ok(replacements.len())
}

fn is_theme(name: &str) -> bool {
    name.starts_with(THEME_PREFIX) && name.ends_with(THEME_SUFFIX)
}

/// Reads the face the theme already declares for Simplified Chinese.
fn hans_font(xml: &str) -> Option<&str> {
    let marker = "script=\"Hans\" typeface=\"";
    let start = xml.find(marker)? + marker.len();
    let end = xml[start..].find('"')? + start;
    if end == start {
        return None;
    }
    Some(&xml[start..end])
}

/// Replaces `typeface=""` inside every `<a:ea ...>` tag, leaving the rest of the
/// document byte-identical.
fn fill_empty_ea(xml: &str, font: &str) -> (String, usize) {
    let replacement = format!("typeface=\"{}\"", font);
    let mut out = String::with_capacity(xml.len() + 32);
    let mut rest = xml;
    let mut filled = 0;

    while let Some(position) = rest.find("<a:ea") {
        let (before, tail) = rest.split_at(position);
        out.push_str(before);

        let end = match tail.find('>') {
            Some(offset) => offset + 1,
            None => {
                out.push_str(tail);
                rest = "";
                break;
            }
        };

        let tag = &tail[..end];
        let patched = if tag.contains("typeface=\"\"") {
            filled += 1;
            tag.replacen("typeface=\"\"", &replacement, 1)
        } else {
            tag.to_string()
        };

        out.push_str(&patched);
        rest = &tail[end..];
    }

    out.push_str(rest);
    (out, filled)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fills_only_empty_slots() {
        let xml = "<a:majorFont><a:latin typeface=\"Calibri\"/><a:ea typeface=\"\"/>\
                   <a:font script=\"Hans\" typeface=\"宋体\"/></a:majorFont>";
        let (patched, filled) = fill_empty_ea(xml, hans_font(xml).unwrap());
        assert_eq!(filled, 1);
        assert!(patched.contains("<a:ea typeface=\"宋体\"/>"));
        assert!(patched.contains("<a:latin typeface=\"Calibri\"/>"));
    }

    #[test]
    fn keeps_existing_east_asian_face() {
        let xml = "<a:minorFont><a:ea typeface=\"微软雅黑\"/></a:minorFont>";
        let (patched, filled) = fill_empty_ea(xml, FALLBACK_EA);
        assert_eq!(filled, 0);
        assert_eq!(patched, xml);
    }
}
