//! Bakes DrawingML picture rotation into the raster itself.
//!
//! Word stores a picture rotated by 90/180/270 degrees as ordinary pixels plus
//! `<a:xfrm rot="...">`. Renderers that never look at that attribute (Syncfusion
//! `SfRichTextBoxAdv` behind QuickLook's OfficeViewer) draw the picture as if it
//! were upright. This module rewrites a temporary copy of the package so the
//! pixels carry the rotation and the attribute is gone.

use std::collections::{HashMap, HashSet};
use std::io::Cursor;
use std::path::Path;

use anyhow::Result;
use image::{ImageFormat, ImageReader};

use crate::pkg::{self, Package};
use crate::xml::{Document, NS_A, NS_PIC, NS_REL, NS_R, NS_WP};

const QUARTER_TURN: i64 = 5_400_000; // 90 degrees, in 1/60000 degree units
const FULL_TURN: i64 = 21_600_000;

/// `word/document.xml`, `word/header2.xml`, … — the parts that can hold pictures.
pub fn is_bakeable_part(name: &str) -> bool {
    let lower = name.to_ascii_lowercase();
    let Some(rest) = lower.strip_prefix("word/") else {
        return false;
    };
    let Some(stem) = rest.strip_suffix(".xml") else {
        return false;
    };
    if stem.contains('/') {
        return false;
    }

    let base = stem.trim_end_matches(|c: char| c.is_ascii_digit());
    matches!(
        base,
        "document" | "header" | "footer" | "footnotes" | "endnotes" | "comments"
    )
}

/// Cheap read-only pre-scan: does any part carry a 90/180/270 degree rotation?
pub fn has_quarter_turn(path: &Path) -> bool {
    let Ok(mut package) = pkg::open(path) else {
        // A failed pre-scan must not block the real pass.
        return true;
    };

    let parts: Vec<String> = package
        .names
        .iter()
        .filter(|name| is_bakeable_part(name))
        .cloned()
        .collect();

    for part in parts {
        let Ok(Some(xml)) = package.read_text(&part) else {
            continue;
        };

        for rot in rot_attributes(&xml) {
            if rot % QUARTER_TURN != 0 {
                continue;
            }
            if ((rot % FULL_TURN) + FULL_TURN) % FULL_TURN == 0 {
                continue;
            }
            return true;
        }
    }

    false
}

/// Every value of a `rot="..."` attribute in the text, in document order.
fn rot_attributes(xml: &str) -> Vec<i64> {
    let bytes = xml.as_bytes();
    let needle = b"rot=\"";
    let mut out = Vec::new();
    let mut i = 0;

    while i + needle.len() < bytes.len() {
        if &bytes[i..i + needle.len()] == needle {
            let mut start = i + needle.len();
            let mut value = String::new();
            if start < bytes.len() && (bytes[start] == b'-' || bytes[start] == b'+') {
                value.push(bytes[start] as char);
                start += 1;
            }
            let mut end = start;
            while end < bytes.len() && bytes[end].is_ascii_digit() {
                end += 1;
            }
            value.push_str(&xml[start..end]);
            if end < bytes.len() && bytes[end] == b'"' && !value.is_empty() {
                if let Ok(parsed) = value.parse::<i64>() {
                    out.push(parsed);
                }
            }
            i = end;
        }
        i += 1;
    }

    out
}

/// Writes `dst` as a copy of `src` with picture rotation baked in.
/// Returns the number of pictures that were baked.
pub fn bake(src: &Path, dst: &Path) -> Result<usize> {
    let mut package = pkg::open(src)?;

    let parts: Vec<String> = package
        .names
        .iter()
        .filter(|name| is_bakeable_part(name))
        .cloned()
        .collect();

    let mut existing: HashSet<String> = package.names.iter().cloned().collect();
    let mut replacements: HashMap<String, Vec<u8>> = HashMap::new();
    let mut additions: Vec<(String, Vec<u8>)> = Vec::new();
    let mut baked = 0usize;

    for part in parts {
        let Some(xml) = package.read_text(&part)? else {
            continue;
        };
        let rels_name = rels_name_for(&part);
        let Some(rels_xml) = package.read_text(&rels_name)? else {
            continue;
        };

        let mut document = Document::parse(&xml)?;
        let mut relationships = Document::parse(&rels_xml)?;

        let mut changed = 0usize;
        for picture in document.descendants("pic", NS_PIC) {
            let outcome = bake_picture(
                &mut document,
                &mut relationships,
                picture,
                &part,
                &mut existing,
                &mut package,
                &mut additions,
            );

            match outcome {
                Ok(true) => changed += 1,
                // one broken picture must never take the whole preview down
                Ok(false) => {}
                Err(_) => {}
            }
        }

        if changed == 0 {
            continue;
        }

        replacements.insert(part, document.to_string().into_bytes());
        replacements.insert(rels_name, relationships.to_string().into_bytes());
        baked += changed;
    }

    if baked == 0 {
        return Ok(0);
    }

    pkg::rewrite(&mut package, dst, &replacements, &additions)?;
    Ok(baked)
}

#[allow(clippy::too_many_arguments)]
fn bake_picture(
    document: &mut Document,
    relationships: &mut Document,
    picture: usize,
    part_name: &str,
    existing: &mut HashSet<String>,
    package: &mut Package,
    additions: &mut Vec<(String, Vec<u8>)>,
) -> Result<bool> {
    // rotated pictures inside a group need group-space math; leave those alone
    if document.nearest_ancestor(picture, "grpSp").is_some()
        || document.nearest_ancestor(picture, "wgp").is_some()
    {
        return Ok(false);
    }

    let Some(blip) = document.first_descendant(picture, "blip", NS_A) else {
        return Ok(false);
    };
    let Some(embed) = document.attr_owned(blip, Some(NS_R), "embed") else {
        return Ok(false);
    };

    let Some(shape_properties) = document.first_child(picture, "spPr", NS_PIC) else {
        return Ok(false);
    };
    let Some(transform) = document.first_child(shape_properties, "xfrm", NS_A) else {
        return Ok(false);
    };
    let Some(rot) = document
        .attr(transform, None, "rot")
        .and_then(|value| value.parse::<i64>().ok())
    else {
        return Ok(false);
    };

    if rot % QUARTER_TURN != 0 {
        return Ok(false);
    }
    let quarters = ((rot % FULL_TURN) + FULL_TURN) % FULL_TURN / QUARTER_TURN;
    if quarters == 0 {
        return Ok(false);
    }

    // flips and crops would need extra bookkeeping around the pixel rotation
    if document.attr(transform, None, "flipH") == Some("1")
        || document.attr(transform, None, "flipV") == Some("1")
    {
        return Ok(false);
    }
    if document.first_descendant(picture, "srcRect", NS_A).is_some() {
        return Ok(false);
    }

    let Some(target) = find_relationship_target(relationships, &embed) else {
        return Ok(false);
    };
    let media_name = resolve_target(part_name, &target);

    let Some(bytes) = package.read(&media_name)? else {
        return Ok(false);
    };

    let extension = media_name
        .rsplit_once('.')
        .map(|(_, ext)| ext.to_ascii_lowercase())
        .unwrap_or_default();
    if !is_supported_image(&extension) {
        return Ok(false);
    }

    let Some(rotated) = rotate_image(&bytes, quarters, &extension) else {
        return Ok(false);
    };

    let new_media = unique_media_name(existing, &media_name);
    existing.insert(new_media.clone());
    additions.push((new_media.clone(), rotated));

    let new_rel_id = add_image_relationship(relationships, part_name, &new_media);
    document.set_attr(blip, Some("r"), "embed", &new_rel_id);

    update_geometry(document, picture, transform, quarters);
    document.remove_attr(transform, None, "rot");

    Ok(true)
}

// ---------------------------------------------------------------- geometry

fn update_geometry(document: &mut Document, picture: usize, transform: usize, quarters: i64) {
    let container = document
        .nearest_ancestor(picture, "anchor")
        .or_else(|| document.nearest_ancestor(picture, "inline"));
    let Some(container) = container else {
        return;
    };

    let Some(extent) = document.first_child(container, "extent", NS_WP) else {
        return;
    };

    let Some(cx) = document
        .attr(extent, None, "cx")
        .and_then(|value| value.parse::<i64>().ok())
    else {
        return;
    };
    let Some(cy) = document
        .attr(extent, None, "cy")
        .and_then(|value| value.parse::<i64>().ok())
    else {
        return;
    };

    if quarters % 2 == 0 {
        return; // 180 degrees keeps the box
    }

    let (new_cx, new_cy) = (cy, cx);
    document.set_attr(extent, None, "cx", &new_cx.to_string());
    document.set_attr(extent, None, "cy", &new_cy.to_string());

    if let Some(a_extent) = document.first_child(transform, "ext", NS_A) {
        document.set_attr(a_extent, None, "cx", &new_cx.to_string());
        document.set_attr(a_extent, None, "cy", &new_cy.to_string());
    }

    if document.element(container).local != "anchor" {
        return;
    }
    if document.attr(container, None, "simplePos") == Some("1") {
        return;
    }

    // keep the visual centre where Word had it
    shift_offset(document, container, "positionH", (cx - new_cx) as f64 / 2.0);
    shift_offset(document, container, "positionV", (cy - new_cy) as f64 / 2.0);
}

fn shift_offset(document: &mut Document, anchor: usize, position_name: &str, delta: f64) {
    if delta.abs() < 0.5 {
        return;
    }

    let Some(position) = document.first_child(anchor, position_name, NS_WP) else {
        return;
    };
    let Some(offset) = document.first_child(position, "posOffset", NS_WP) else {
        return;
    };
    let Ok(value) = document.text(offset).trim().parse::<i64>() else {
        return;
    };

    let shifted = (value as f64 + delta).round() as i64;
    document.set_text(offset, &shifted.to_string());
}

// ---------------------------------------------------------------- raster

fn is_supported_image(extension: &str) -> bool {
    matches!(
        extension,
        "png" | "jpg" | "jpeg" | "jpe" | "bmp" | "gif" | "tif" | "tiff"
    )
}

/// `quarters` counts clockwise quarter turns, matching `RotateFlipType` in the
/// previous implementation (90 = clockwise 90).
fn rotate_image(data: &[u8], quarters: i64, extension: &str) -> Option<Vec<u8>> {
    let source = ImageReader::new(Cursor::new(data))
        .with_guessed_format()
        .ok()?
        .decode()
        .ok()?;

    let rotated = match quarters {
        1 => source.rotate90(),
        2 => source.rotate180(),
        3 => source.rotate270(),
        _ => return None,
    };

    let mut buffer = Vec::new();
    match extension {
        "jpg" | "jpeg" | "jpe" => {
            let mut encoder =
                image::codecs::jpeg::JpegEncoder::new_with_quality(&mut buffer, 92);
            encoder.encode_image(&rotated).ok()?;
        }
        other => {
            let format = match other {
                "png" => ImageFormat::Png,
                "bmp" => ImageFormat::Bmp,
                "gif" => ImageFormat::Gif,
                "tif" | "tiff" => ImageFormat::Tiff,
                _ => return None,
            };
            let mut cursor = Cursor::new(buffer);
            rotated.write_to(&mut cursor, format).ok()?;
            buffer = cursor.into_inner();
        }
    }

    Some(buffer)
}

// ---------------------------------------------------------------- package plumbing

fn rels_name_for(part_name: &str) -> String {
    match part_name.rsplit_once('/') {
        Some((directory, file)) => format!("{}/_rels/{}.rels", directory, file),
        None => format!("_rels/{}.rels", part_name),
    }
}

fn find_relationship_target(relationships: &Document, id: &str) -> Option<String> {
    for relationship in relationships.descendants("Relationship", NS_REL) {
        if relationships.attr(relationship, None, "Id") != Some(id) {
            continue;
        }

        let kind = relationships.attr(relationship, None, "Type").unwrap_or_default();
        if !kind.to_ascii_lowercase().ends_with("/image") {
            return None;
        }

        return relationships
            .attr_owned(relationship, None, "Target")
            .map(|target| target.replace('\\', "/"));
    }

    None
}

fn add_image_relationship(relationships: &mut Document, part_name: &str, media_name: &str) -> String {
    let used: HashSet<String> = relationships
        .descendants("Relationship", NS_REL)
        .into_iter()
        .filter_map(|idx| relationships.attr_owned(idx, None, "Id"))
        .collect();

    let mut index = 1;
    let id = loop {
        let candidate = format!("rIdRotFix{}", index);
        index += 1;
        if !used.contains(&candidate) {
            break candidate;
        }
    };

    let target = match part_name.rsplit_once('/') {
        Some((directory, _)) => {
            let prefix = format!("{}/", directory);
            match media_name.strip_prefix(&prefix) {
                Some(relative) => relative.to_owned(),
                None => media_name.to_owned(),
            }
        }
        None => media_name.to_owned(),
    };

    let root = relationships.root.expect("relationships part has a root");
    let relationship = relationships.append_element(root, None, "Relationship", Some(NS_REL));
    relationships.set_attr(relationship, None, "Id", &id);
    relationships.set_attr(
        relationship,
        None,
        "Type",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
    );
    relationships.set_attr(relationship, None, "Target", &target);

    id
}

fn resolve_target(part_name: &str, target: &str) -> String {
    let decoded = percent_decode(target);

    if let Some(absolute) = decoded.strip_prefix('/') {
        return normalize(absolute);
    }

    let base = match part_name.rsplit_once('/') {
        Some((directory, _)) => directory,
        None => "",
    };

    normalize(&format!("{}/{}", base, decoded))
}

fn normalize(path: &str) -> String {
    let mut segments: Vec<&str> = Vec::new();
    for segment in path.split('/') {
        match segment {
            "" | "." => continue,
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

fn percent_decode(value: &str) -> String {
    let bytes = value.as_bytes();
    let mut out: Vec<u8> = Vec::with_capacity(bytes.len());
    let mut i = 0;

    while i < bytes.len() {
        if bytes[i] == b'%' && i + 2 < bytes.len() {
            let hex = std::str::from_utf8(&bytes[i + 1..i + 3]).ok();
            if let Some(byte) = hex.and_then(|h| u8::from_str_radix(h, 16).ok()) {
                out.push(byte);
                i += 3;
                continue;
            }
        }
        out.push(bytes[i]);
        i += 1;
    }

    String::from_utf8_lossy(&out).into_owned()
}

fn unique_media_name(existing: &HashSet<String>, media_name: &str) -> String {
    let (directory, file) = match media_name.rsplit_once('/') {
        Some(pair) => pair,
        None => ("", media_name),
    };

    let (stem, extension) = match file.rsplit_once('.') {
        Some((stem, extension)) => (stem, format!(".{}", extension)),
        None => (file, String::new()),
    };

    let mut index = 1;
    loop {
        let candidate = if directory.is_empty() {
            format!("{}_rot{}{}", stem, index, extension)
        } else {
            format!("{}/{}_rot{}{}", directory, stem, index, extension)
        };
        if !existing.contains(&candidate) {
            return candidate;
        }
        index += 1;
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn recognises_word_parts() {
        assert!(is_bakeable_part("word/document.xml"));
        assert!(is_bakeable_part("word/header2.xml"));
        assert!(is_bakeable_part("word/footnotes.xml"));
        assert!(!is_bakeable_part("word/media/image1.png"));
        assert!(!is_bakeable_part("word/_rels/document.xml.rels"));
        assert!(!is_bakeable_part("xl/worksheets/sheet1.xml"));
    }

    #[test]
    fn scans_rotation_attributes() {
        let xml = r#"<a:xfrm rot="5400000"><a:xfrm rot="21600000"/>"#;
        assert_eq!(rot_attributes(xml), vec![5_400_000, 21_600_000]);
    }

    #[test]
    fn normalises_relative_targets() {
        assert_eq!(
            resolve_target("word/document.xml", "media/image1.png"),
            "word/media/image1.png"
        );
        assert_eq!(
            resolve_target("word/header1.xml", "../media/image2.png"),
            "media/image2.png"
        );
        assert_eq!(
            resolve_target("word/document.xml", "/word/media/image3.png"),
            "word/media/image3.png"
        );
    }

    #[test]
    fn picks_a_free_media_name() {
        let mut existing = HashSet::new();
        existing.insert("word/media/image1.png".to_string());
        assert_eq!(
            unique_media_name(&existing, "word/media/image1.png"),
            "word/media/image1_rot1.png"
        );
    }
}
