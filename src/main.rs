//! Command line front-end used by the QuickLook plugin (and by hand).
//!
//! Exit codes are part of the contract with the plugin:
//!   0  the destination package was written
//!   1  nothing to do, no destination written
//!   2  the input could not be processed

mod bencode;
mod formula;
mod pkg;
mod pptx;
mod rotation;
mod tar;
mod torrent;
mod xml;
mod xmind;

use std::path::Path;
use std::process::ExitCode;

const USAGE: &str = "\
qlbake - preview fixes for QuickLook

usage:
  qlbake has-rotation <file.docx>              exit 0 when a 90/180/270 rotation exists
  qlbake rotation     <src.docx> <dst.docx>    bake picture rotation into pixels
  qlbake scan         <file.xlsx>              print the formula cells without cached values
  qlbake formula      <src.xlsx> <dst.xlsx> <values.json>
  qlbake needs-ea-font <file.pptx>             exit 0 when the theme has an empty East Asian slot
  qlbake pptx         <src.pptx> <dst.pptx>    fill the theme's East Asian font
  qlbake torrent      <file.torrent>           print name, trackers and file list as JSON
  qlbake tar          <file.tar>               print the entry list and honest totals as JSON
  qlbake xmind        <file.xmind> <dst.png>   write the embedded preview picture
  qlbake version
";

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let command = args.first().map(String::as_str).unwrap_or("");

    let result = match command {
        "has-rotation" if args.len() == 2 => return has_rotation(Path::new(&args[1])),
        "rotation" if args.len() == 3 => rotation(Path::new(&args[1]), Path::new(&args[2])),
        "scan" if args.len() == 2 => scan(Path::new(&args[1])),
        "formula" if args.len() == 4 => {
            formula(Path::new(&args[1]), Path::new(&args[2]), Path::new(&args[3]))
        }
        "needs-ea-font" if args.len() == 2 => return needs_ea_font(Path::new(&args[1])),
        "pptx" if args.len() == 3 => slides(Path::new(&args[1]), Path::new(&args[2])),
        "torrent" if args.len() == 2 => torrent(Path::new(&args[1])),
        "tar" if args.len() == 2 => tar_listing(Path::new(&args[1])),
        "xmind" if args.len() == 3 => xmind(Path::new(&args[1]), Path::new(&args[2])),
        "version" => {
            println!("qlbake {}", env!("CARGO_PKG_VERSION"));
            return ExitCode::SUCCESS;
        }
        _ => {
            eprint!("{}", USAGE);
            return ExitCode::from(2);
        }
    };

    match result {
        Ok(code) => code,
        Err(error) => {
            eprintln!("qlbake: {:#}", error);
            ExitCode::from(2)
        }
    }
}

fn torrent(path: &Path) -> anyhow::Result<ExitCode> {
    let bytes = std::fs::read(path)?;
    println!("{}", serde_json::to_string(&torrent::describe(&bytes)?)?);
    Ok(ExitCode::SUCCESS)
}

fn tar_listing(path: &Path) -> anyhow::Result<ExitCode> {
    let bytes = std::fs::read(path)?;
    println!("{}", serde_json::to_string(&tar::describe(&bytes)?)?);
    Ok(ExitCode::SUCCESS)
}

fn xmind(source: &Path, destination: &Path) -> anyhow::Result<ExitCode> {
    use serde_json::json;

    match xmind::extract(source, destination)? {
        Some(thumbnail) => {
            println!(
                "{}",
                serde_json::to_string(&json!({
                    "ok": true,
                    "width": thumbnail.width,
                    "height": thumbnail.height,
                    "path": destination.display().to_string(),
                }))?
            );
            Ok(ExitCode::SUCCESS)
        }
        None => {
            // A package without a preview image is not an error, and the empty
            // destination must not be left behind for the next preview to read.
            let _ = std::fs::remove_file(destination);
            println!(
                "{}",
                serde_json::to_string(&json!({ "ok": false, "reason": "no-thumbnail" }))?
            );
            Ok(ExitCode::from(1))
        }
    }
}

fn has_rotation(path: &Path) -> ExitCode {
    if rotation::has_bakeable_transform(path) {
        ExitCode::SUCCESS
    } else {
        ExitCode::from(1)
    }
}

fn rotation(src: &Path, dst: &Path) -> anyhow::Result<ExitCode> {
    if !rotation::has_bakeable_transform(src) {
        return Ok(ExitCode::from(1));
    }

    let baked = rotation::bake(src, dst)?;
    if baked == 0 {
        let _ = std::fs::remove_file(dst);
        return Ok(ExitCode::from(1));
    }

    eprintln!("qlbake: baked {} picture(s)", baked);
    Ok(ExitCode::SUCCESS)
}

fn scan(path: &Path) -> anyhow::Result<ExitCode> {    let result = formula::scan(path)?;
    println!("{}", serde_json::to_string(&result)?);
    Ok(ExitCode::SUCCESS)
}

fn formula(src: &Path, dst: &Path, values_path: &Path) -> anyhow::Result<ExitCode> {
    let text = std::fs::read_to_string(values_path)?;
    let values: formula::ValueMap = serde_json::from_str(&text)?;

    let filled = formula::bake(src, dst, &values)?;
    if filled == 0 {
        let _ = std::fs::remove_file(dst);
        return Ok(ExitCode::from(1));
    }

    eprintln!("qlbake: filled {} formula cell(s)", filled);
    Ok(ExitCode::SUCCESS)
}

fn needs_ea_font(path: &Path) -> ExitCode {
    match pptx::needs_bake(path) {
        Ok(true) => ExitCode::SUCCESS,
        Ok(false) => ExitCode::from(1),
        Err(_) => ExitCode::from(2),
    }
}

fn slides(src: &Path, dst: &Path) -> anyhow::Result<ExitCode> {
    if !pptx::needs_bake(src)? {
        return Ok(ExitCode::from(1));
    }

    let themes = pptx::bake(src, dst)?;
    if themes == 0 {
        let _ = std::fs::remove_file(dst);
        return Ok(ExitCode::from(1));
    }

    eprintln!("qlbake: filled the East Asian font in {} theme(s)", themes);
    Ok(ExitCode::SUCCESS)
}
