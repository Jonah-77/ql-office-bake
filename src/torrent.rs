//! Turns a .torrent into the flat description the preview list draws.
//!
//! QuickLook's own TorrentViewer plugin (v1.0.4, built against QuickLook 3.x)
//! throws a NullReferenceException on every file under 4.5, so the patch takes
//! the extension over. Everything the list shows comes from here, which keeps
//! the .NET side free of bencode knowledge and makes the parsing testable.

use crate::{bencode, bencode::Value};
use anyhow::Result;
use serde_json::{json, Value as Json};

pub fn describe(bytes: &[u8]) -> Result<Json> {
    let (root, _) = bencode::parse(bytes)?;

    let info = root.get("info");
    let name = info
        .and_then(|info| info.get_str("name"))
        .unwrap_or_else(|| "unnamed".to_string());

    let piece_length = info.and_then(|info| info.get("piece length")).and_then(Value::as_int);
    let pieces = info.and_then(|info| info.get("pieces")).and_then(Value::as_text);
    let piece_count = pieces.as_ref().map(|pieces| pieces.len() / 20).unwrap_or(0);

    // Single-file torrents carry info.length; multi-file ones carry info.files.
    let mut files: Vec<Json> = Vec::new();
    let mut total_size: i64 = 0;

    if let Some(length) = info.and_then(|info| info.get("length")).and_then(Value::as_int) {
        total_size += length;
        files.push(json!({ "path": name.clone(), "size": length }));
    }

    if let Some(entries) = info
        .and_then(|info| info.get("files"))
        .and_then(Value::as_list)
    {
        for entry in entries {
            let size = entry.get("length").and_then(Value::as_int).unwrap_or(0);
            total_size += size;

            let path = entry
                .get("path")
                .and_then(Value::as_list)
                .map(|parts| {
                    parts
                        .iter()
                        .filter_map(Value::as_text)
                        .collect::<Vec<_>>()
                        .join("/")
                })
                .unwrap_or_default();

            files.push(json!({ "path": path, "size": size }));
        }
    }

    let mut trackers: Vec<String> = Vec::new();
    if let Some(tiers) = root.get("announce-list").and_then(Value::as_list) {
        for tier in tiers {
            let announced = match tier {
                Value::List(urls) => urls.iter().filter_map(Value::as_text).collect::<Vec<_>>(),
                other => other.as_text().into_iter().collect(),
            };
            for url in announced {
                if !trackers.contains(&url) {
                    trackers.push(url);
                }
            }
        }
    }
    if let Some(announce) = root.get_str("announce") {
        if !trackers.iter().any(|existing| existing == &announce) {
            trackers.insert(0, announce);
        }
    }

    Ok(json!({
        "name": name,
        "trackers": trackers,
        "comment": root.get_str("comment"),
        "createdBy": root.get_str("created by"),
        "creationDate": root.get("creation date").and_then(Value::as_int),
        "pieceLength": piece_length,
        "pieceCount": piece_count,
        "totalSize": total_size,
        "files": files,
    }))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn s(value: &str) -> String {
        format!("{}:{}", value.len(), value)
    }

    fn pieces(count: usize) -> String {
        format!("6:pieces{}:{}", count * 20, "p".repeat(count * 20))
    }

    #[test]
    fn reads_a_single_file_torrent() {
        let body = format!(
            "d8:announce{}4:infod6:lengthi1799e4:name{}12:piece lengthi16384e{}eee",
            s("http://tracker.example.com/announce"),
            s("sample.bin"),
            pieces(1)
        );

        let described = describe(body.as_bytes()).unwrap();
        assert_eq!(described["name"], "sample.bin");
        assert_eq!(described["totalSize"], 1799);
        assert_eq!(described["pieceCount"], 1);
        assert_eq!(described["trackers"][0], "http://tracker.example.com/announce");
        assert_eq!(described["files"][0]["path"], "sample.bin");
    }

    #[test]
    fn joins_multi_file_paths_and_sums_sizes() {
        let first = format!("d6:lengthi1200e4:pathl{}ee", s("readme.txt"));
        let second = format!(
            "d6:lengthi900e4:pathl{}{}{}ee",
            s("data"),
            s("sub"),
            s("a.bin")
        );

        let body = format!(
            "d4:infod5:filesl{}{}e4:name{}12:piece lengthi16384e{}ee",
            first,
            second,
            s("pack"),
            pieces(2)
        );

        let described = describe(body.as_bytes()).unwrap();
        assert_eq!(described["totalSize"], 2100);
        assert_eq!(described["files"][0]["path"], "readme.txt");
        assert_eq!(described["files"][1]["path"], "data/sub/a.bin");
        assert_eq!(described["pieceCount"], 2);
    }

    #[test]
    fn refuses_garbage() {
        assert!(describe(b"not a torrent").is_err());
    }
}
