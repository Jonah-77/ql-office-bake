//! A small bencode reader.
//!
//! Only what the torrent preview needs: the four value types, no encoder. The
//! format is tiny but easy to get wrong at the edges (length prefixes are byte
//! counts, not character counts), so the parser is strict about bounds and
//! returns how many bytes it consumed to let callers spot trailing junk.

use anyhow::{bail, Result};

#[derive(Debug, Clone, PartialEq)]
pub enum Value {
    Int(i64),
    Bytes(Vec<u8>),
    List(Vec<Value>),
    Dict(Vec<(Vec<u8>, Value)>),
}

impl Value {
    pub fn get(&self, key: &str) -> Option<&Value> {
        match self {
            Value::Dict(entries) => entries
                .iter()
                .find(|(name, _)| name.as_slice() == key.as_bytes())
                .map(|(_, value)| value),
            _ => None,
        }
    }

    pub fn get_str(&self, key: &str) -> Option<String> {
        self.get(key).and_then(Value::as_text)
    }

    pub fn as_int(&self) -> Option<i64> {
        match self {
            Value::Int(value) => Some(*value),
            _ => None,
        }
    }

    pub fn as_text(&self) -> Option<String> {
        match self {
            Value::Bytes(bytes) => Some(text(bytes)),
            _ => None,
        }
    }

    pub fn as_list(&self) -> Option<&[Value]> {
        match self {
            Value::List(items) => Some(items),
            _ => None,
        }
    }
}

/// Torrent strings are UTF-8 by convention but damaged files are common, so
/// decoding is lossy instead of fatal.
pub fn text(bytes: &[u8]) -> String {
    String::from_utf8_lossy(bytes).into_owned()
}

/// Parses one value and reports how many bytes it used.
pub fn parse(input: &[u8]) -> Result<(Value, usize)> {
    let mut cursor = 0;
    let value = parse_value(input, &mut cursor, 0)?;
    Ok((value, cursor))
}

const MAX_DEPTH: usize = 64;

fn parse_value(input: &[u8], cursor: &mut usize, depth: usize) -> Result<Value> {
    if depth > MAX_DEPTH {
        bail!("bencode: nesting deeper than {} levels", MAX_DEPTH);
    }

    let lead = match input.get(*cursor) {
        Some(byte) => *byte,
        None => bail!("bencode: unexpected end of data"),
    };

    match lead {
        b'i' => {
            let start = *cursor + 1;
            let end = find(input, start, b'e')?;
            let raw = std::str::from_utf8(&input[start..end])?;
            *cursor = end + 1;
            Ok(Value::Int(raw.parse::<i64>()?))
        }
        b'l' => {
            *cursor += 1;
            let mut items = Vec::new();
            while input.get(*cursor) != Some(&b'e') {
                items.push(parse_value(input, cursor, depth + 1)?);
            }
            *cursor += 1;
            Ok(Value::List(items))
        }
        b'd' => {
            *cursor += 1;
            let mut entries = Vec::new();
            while input.get(*cursor) != Some(&b'e') {
                let key = match parse_value(input, cursor, depth + 1)? {
                    Value::Bytes(bytes) => bytes,
                    other => bail!("bencode: dictionary key is not a string ({:?})", other),
                };
                let value = parse_value(input, cursor, depth + 1)?;
                entries.push((key, value));
            }
            *cursor += 1;
            Ok(Value::Dict(entries))
        }
        b'0'..=b'9' => {
            let colon = find(input, *cursor, b':')?;
            let raw = std::str::from_utf8(&input[*cursor..colon])?;
            let length: usize = raw.parse()?;
            let start = colon + 1;
            let end = start
                .checked_add(length)
                .filter(|end| *end <= input.len())
                .ok_or_else(|| anyhow::anyhow!("bencode: string runs past the end of the data"))?;
            *cursor = end;
            Ok(Value::Bytes(input[start..end].to_vec()))
        }
        other => bail!(
            "bencode: unexpected byte 0x{:02x} at offset {}",
            other,
            *cursor
        ),
    }
}

fn find(input: &[u8], from: usize, needle: u8) -> Result<usize> {
    input
        .get(from..)
        .and_then(|tail| tail.iter().position(|byte| *byte == needle))
        .map(|offset| from + offset)
        .ok_or_else(|| anyhow::anyhow!("bencode: unterminated value"))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_nested_structures() {
        let (value, used) = parse(b"d3:fooi42e4:listl1:ai7eee").unwrap();
        assert_eq!(used, 25);
        assert_eq!(value.get("foo").unwrap().as_int(), Some(42));
        let list = value.get("list").unwrap().as_list().unwrap();
        assert_eq!(list[0].as_text().unwrap(), "a");
        assert_eq!(list[1].as_int(), Some(7));
    }

    #[test]
    fn length_prefixes_count_bytes_not_characters() {
        // "中文" is 6 bytes, so 2:中文 is malformed and must be rejected rather
        // than silently eating the next field.
        let error = parse("d4:name2:中文e".as_bytes()).unwrap_err().to_string();
        assert!(error.contains("unexpected byte") || error.contains("runs past"), "{error}");

        let (value, _) = parse("d4:name6:中文e".as_bytes()).unwrap();
        assert_eq!(value.get_str("name").unwrap(), "中文");
    }

    #[test]
    fn rejects_truncated_input() {
        assert!(parse(b"d4:name18:short").is_err());
        assert!(parse(b"i12").is_err());
    }
}
