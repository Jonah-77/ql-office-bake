//! Fills in the cached result of spreadsheet formulas.
//!
//! Excel and WPS normally store the last computed value next to every formula
//! (`<f>…</f><v>9</v>`). Files written by scripts, or saved with "don't store
//! calculation results", leave `<v>` empty — and QuickLook's OfficeViewer calls
//! `SuspendFormulaCalculation()` before showing the sheet, so those cells render
//! as `0`.
//!
//! Computing the values needs a spreadsheet engine, so that half stays in the
//! .NET plugin (Syncfusion XlsIO). This module owns the other, more error prone
//! half: finding the cells that actually need a value, and writing the results
//! back without disturbing the rest of the package.

use std::collections::HashMap;
use std::path::Path;

use anyhow::Result;
use serde::{Deserialize, Serialize};

use crate::pkg::{self, Package};
use crate::xml::{Document, NS_REL, NS_R, NS_S};

#[derive(Debug, Default, Serialize, Deserialize)]
pub struct Scan {
    pub sheets: Vec<SheetScan>,
}

#[derive(Debug, Serialize, Deserialize)]
pub struct SheetScan {
    pub sheet: String,
    pub part: String,
    pub cells: Vec<String>,
}

/// One computed value, keyed by sheet name then cell reference.
#[derive(Debug, Deserialize)]
pub struct BakedValue {
    /// `n` number, `str` text, `b` boolean, `e` error literal (e.g. `#DIV/0!`)
    pub k: String,
    pub v: serde_json::Value,
}

pub type ValueMap = HashMap<String, HashMap<String, BakedValue>>;

/// Read-only pass: which formula cells in this package have no cached value?
pub fn scan(path: &Path) -> Result<Scan> {
    let mut package = pkg::open(path)?;
    let mut result = Scan::default();

    for (sheet, part) in sheet_parts(&mut package)? {
        let Some(xml) = package.read_text(&part)? else {
            continue;
        };
        let Ok(document) = Document::parse(&xml) else {
            continue;
        };

        let cells = stale_cells(&document);
        if cells.is_empty() {
            continue;
        }

        result.sheets.push(SheetScan { sheet, part, cells });
    }

    Ok(result)
}

/// Every cell reference in the sheet that holds a formula but no cached value.
pub fn stale_cells(document: &Document) -> Vec<String> {
    let mut cells = Vec::new();

    for cell in document.descendants("c", NS_S) {
        let Some(reference) = document.attr_owned(cell, None, "r") else {
            continue;
        };
        if document.first_child(cell, "f", NS_S).is_none() {
            continue;
        }

        let value = document.first_child(cell, "v", NS_S);
        let empty = match value {
            None => true,
            Some(value) => document.text(value).trim().is_empty(),
        };

        if empty {
            cells.push(reference);
        }
    }

    cells
}

/// Writes `dst` as a copy of `src` with `values` stored as cached results.
/// Returns the number of cells that were filled in.
pub fn bake(path: &Path, dst: &Path, values: &ValueMap) -> Result<usize> {
    let mut package = pkg::open(path)?;

    let mut replacements: HashMap<String, Vec<u8>> = HashMap::new();
    let mut filled = 0usize;

    for (sheet, part) in sheet_parts(&mut package)? {
        let Some(sheet_values) = values.get(&sheet) else {
            continue;
        };

        let Some(xml) = package.read_text(&part)? else {
            continue;
        };

        let mut document = Document::parse(&xml)?;
        let changed = patch_sheet(&mut document, sheet_values);
        if changed == 0 {
            continue;
        }

        replacements.insert(part, document.to_string().into_bytes());
        filled += changed;
    }

    if filled == 0 {
        return Ok(0);
    }

    pkg::rewrite(&mut package, dst, &replacements, &[])?;
    Ok(filled)
}

fn patch_sheet(document: &mut Document, values: &HashMap<String, BakedValue>) -> usize {
    let mut changed = 0usize;

    for cell in document.descendants("c", NS_S) {
        let Some(reference) = document.attr_owned(cell, None, "r") else {
            continue;
        };
        let Some(value) = values.get(&reference) else {
            continue;
        };
        let Some(formula) = document.first_child(cell, "f", NS_S) else {
            continue;
        };

        let existing_value = document.first_child(cell, "v", NS_S);
        let stale = match existing_value {
            None => true,
            Some(element) => document.text(element).trim().is_empty(),
        };
        if !stale {
            continue;
        }

        let rendered = match value.k.as_str() {
            "n" => match number_text(&value.v) {
                Some(text) => text,
                None => continue,
            },
            "b" => match value.v.as_bool() {
                Some(true) => "1".to_string(),
                Some(false) => "0".to_string(),
                None => continue,
            },
            "str" => match value.v.as_str() {
                Some(text) if !text.is_empty() => text.to_owned(),
                _ => continue,
            },
            "e" => match value.v.as_str() {
                Some(text) if !text.is_empty() => text.to_owned(),
                _ => continue,
            },
            _ => continue,
        };

        document.remove_attr(cell, None, "t");
        match value.k.as_str() {
            "str" => document.set_attr(cell, None, "t", "str"),
            "b" => document.set_attr(cell, None, "t", "b"),
            "e" => document.set_attr(cell, None, "t", "e"),
            _ => {}
        }

        match existing_value {
            Some(element) => document.set_text(element, &rendered),
            None => {
                let element = document.create_element(None, "v", Some(NS_S));
                document.set_text(element, &rendered);
                document.insert_child_after(cell, formula, element);
            }
        }

        changed += 1;
    }

    changed
}

fn number_text(value: &serde_json::Value) -> Option<String> {
    if let Some(integer) = value.as_i64() {
        return Some(integer.to_string());
    }
    if let Some(unsigned) = value.as_u64() {
        return Some(unsigned.to_string());
    }

    let number = value.as_f64()?;
    if !number.is_finite() {
        return None;
    }

    // Rust's Display for f64 prints the shortest representation that round-trips,
    // which is what the previous "R" format produced.
    Some(format!("{}", number))
}

/// `(sheet name, worksheet part)` pairs, resolved through workbook.xml and its rels.
fn sheet_parts(package: &mut Package) -> Result<Vec<(String, String)>> {
    let mut out = Vec::new();

    let Some(workbook) = package.read_text("xl/workbook.xml")? else {
        return Ok(out);
    };
    let Some(rels_xml) = package.read_text("xl/_rels/workbook.xml.rels")? else {
        return Ok(out);
    };

    let workbook = Document::parse(&workbook)?;
    let rels = Document::parse(&rels_xml)?;

    let mut targets: HashMap<String, String> = HashMap::new();
    for relationship in rels.descendants("Relationship", NS_REL) {
        let (Some(id), Some(target)) = (
            rels.attr_owned(relationship, None, "Id"),
            rels.attr_owned(relationship, None, "Target"),
        ) else {
            continue;
        };
        targets.insert(id, target);
    }

    for sheet in workbook.descendants("sheet", NS_S) {
        let Some(name) = workbook.attr_owned(sheet, None, "name") else {
            continue;
        };
        let Some(id) = workbook.attr_owned(sheet, Some(NS_R), "id") else {
            continue;
        };
        let Some(target) = targets.get(&id) else {
            continue;
        };

        let part = resolve_part(target);
        out.push((name, part));
    }

    Ok(out)
}

fn resolve_part(target: &str) -> String {
    let target = target.replace('\\', "/");
    let decoded = percent_decode(&target);

    if let Some(absolute) = decoded.strip_prefix('/') {
        return normalize(absolute);
    }

    normalize(&format!("xl/{}", decoded))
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

#[cfg(test)]
mod tests {
    use super::*;

    fn document(xml: &str) -> Document {
        Document::parse(xml).unwrap()
    }

    #[test]
    fn finds_cells_without_cached_values() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="4"><c r="K4"><f>SUM(D4:J4)</f><v /></c><c r="L4"><f>SUM(D4:J4)</f><v>48</v></c><c r="M4"><f>1+1</f></c></row></sheetData></worksheet>"#;
        let cells = stale_cells(&document(xml));
        assert_eq!(cells, vec!["K4".to_string(), "M4".to_string()]);
    }

    #[test]
    fn patches_empty_and_missing_values() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="15"><c r="B15" s="15" t="n" /><c r="C15" s="15"><f>SUM(C4:C14)</f><v /></c><c r="D15"><f>A1&amp;"kg"</f></c></row></sheetData></worksheet>"#;

        let mut doc = document(xml);
        let mut values: HashMap<String, BakedValue> = HashMap::new();
        values.insert(
            "C15".to_string(),
            BakedValue {
                k: "n".to_string(),
                v: serde_json::json!(1234.5),
            },
        );
        values.insert(
            "D15".to_string(),
            BakedValue {
                k: "str".to_string(),
                v: serde_json::json!("48kg"),
            },
        );

        assert_eq!(patch_sheet(&mut doc, &values), 2);

        let rendered = doc.to_string();
        // the self-closing empty cell must not swallow its neighbour
        assert!(rendered.contains(r#"<c r="B15" s="15" t="n"/>"#));
        assert!(rendered.contains(r#"<c r="C15" s="15"><f>SUM(C4:C14)</f><v>1234.5</v></c>"#));
        assert!(rendered.contains(r#"<c r="D15" t="str"><f>A1&amp;"kg"</f><v>48kg</v></c>"#));
    }

    #[test]
    fn writes_error_literals() {
        let xml = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="5"><c r="C5"><f>1/0</f><v /></c></row></sheetData></worksheet>"#;

        let mut doc = document(xml);
        let mut values: HashMap<String, BakedValue> = HashMap::new();
        values.insert(
            "C5".to_string(),
            BakedValue {
                k: "e".to_string(),
                v: serde_json::json!("#DIV/0!"),
            },
        );

        assert_eq!(patch_sheet(&mut doc, &values), 1);
        assert!(doc.to_string().contains(r#"<c r="C5" t="e"><f>1/0</f><v>#DIV/0!</v></c>"#));
    }
}
