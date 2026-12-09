//! Thin helpers over the `zip` crate.
//!
//! Every bake follows the same shape: read the source package, decide what to
//! rewrite, then produce a fresh package at the destination. Untouched entries
//! are copied through raw, so images and embedded fonts are not recompressed.

use std::collections::HashMap;
use std::fs::File;
use std::io::Read;
use std::path::Path;

use anyhow::{anyhow, Context, Result};
use zip::read::ZipArchive;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipWriter};

pub struct Package {
    pub archive: ZipArchive<File>,
    pub names: Vec<String>,
}

pub fn open(path: &Path) -> Result<Package> {
    let file = File::open(path).with_context(|| format!("打不开 {}", path.display()))?;
    let archive = ZipArchive::new(file).with_context(|| format!("不是有效的 zip 包: {}", path.display()))?;
    let names = archive
        .file_names()
        .filter_map(|name| name.ok())
        .map(|name| name.into_owned())
        .collect();
    Ok(Package { archive, names })
}

impl Package {
    pub fn contains(&self, name: &str) -> bool {
        self.names.iter().any(|candidate| candidate == name)
    }

    pub fn read(&mut self, name: &str) -> Result<Option<Vec<u8>>> {
        if !self.contains(name) {
            return Ok(None);
        }
        let mut entry = self.archive.by_name(name)?;
        let mut buffer = Vec::with_capacity(entry.size() as usize);
        entry.read_to_end(&mut buffer)?;
        Ok(Some(buffer))
    }

    pub fn read_text(&mut self, name: &str) -> Result<Option<String>> {
        match self.read(name)? {
            Some(bytes) => Ok(Some(String::from_utf8_lossy(&bytes).into_owned())),
            None => Ok(None),
        }
    }
}

/// Writes `dst` as a copy of the source package with `replacements` swapped in
/// and `additions` appended. Replacements keep the entry's original position.
pub fn rewrite(
    package: &mut Package,
    dst: &Path,
    replacements: &HashMap<String, Vec<u8>>,
    additions: &[(String, Vec<u8>)],
) -> Result<()> {
    let file = File::create(dst).with_context(|| format!("写不了 {}", dst.display()))?;
    let mut writer = ZipWriter::new(file);
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    for index in 0..package.names.len() {
        let name = package.names[index].clone();
        match replacements.get(&name) {
            Some(bytes) => {
                writer.start_file(name, options)?;
                use std::io::Write;
                writer.write_all(bytes)?;
            }
            None => {
                let entry = package.archive.by_index_raw(index)?;
                writer.raw_copy_file(entry)?;
            }
        }
    }

    for (name, bytes) in additions {
        writer.start_file(name.clone(), options)?;
        use std::io::Write;
        writer.write_all(bytes)?;
    }

    writer.finish().map_err(|e| anyhow!("收尾失败: {}", e))?;
    Ok(())
}
