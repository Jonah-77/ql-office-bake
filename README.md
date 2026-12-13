# ql-office-bake

Every QuickLook preview fix I maintain, in one place: the Office patches that
rewrite a document before the renderer sees it, and the viewers that replace
third-party plugins which no longer work on QuickLook 4.x.

The plugin assembly and its `qlbake.exe` keep the name `OfficeBake` so existing
installs upgrade in place; the scope is wider than the name.

| Format | Stock preview on QuickLook 4.5 | Here |
| --- | --- | --- |
| `.docx` pictures with `rot` / `flipH` / `flipV` | lying flat, not mirrored | rotation and flips baked into pixels |
| `.docx` page layout (borders, picture size) | re-flowed: cell frames gone, pictures stretched | the page as Word prints it |
| `.xlsx` formulas without cached `<v>` | `0` | values computed, written back |
| `.pptx` Chinese text | characters silently dropped | theme gets an `<a:ea>` face |
| `.torrent` | `NullReferenceException`, generic card | own viewer: name, size, trackers, files |
| `.stl` / `.obj` | camera parked against the surface | own viewer: fitted orthographic camera |
| `.epub` | white page with a red cross | own viewer: chapters + text + images |
| `.xmind` | generic binary card | own viewer: the preview picture inside the package |
| `.tar` / `.tar.gz` / `.tgz` | raw bytes, or entry count that counts PAX headers | own listing with honest totals |

## How it works

The package surgery is Rust; the plugin slot has to stay .NET, because QuickLook
only loads .NET Framework assemblies (`net462`, `IViewer`).

```
QuickLook
  └─ QuickLook.Plugin.OfficeBake.dll        thin shim, Priority 10
       ├─ Office: bake → hand off
       │    ├─ qlbake.exe rotation  src.docx dst.docx       Rust: bake pixels
       │    ├─ qlbake.exe scan      book.xlsx               Rust: find empty <v>
       │    ├─ Syncfusion XlsIO                             compute the missing values
       │    ├─ qlbake.exe formula   src.xlsx dst.xlsx v.json Rust: write them back
       │    ├─ qlbake.exe needs-ea-font deck.pptx            Rust: is the CJK slot empty?
       │    ├─ qlbake.exe pptx      src.pptx dst.pptx        Rust: fill the theme's <a:ea>
       │    ├─ docx → PDF (WPS, else Word)                   export the printed page
       │    ├─ PdfView                                       WPF: pdfium → bitmap, zoom + pan
       │    └─ QuickLook.Plugin.OfficeViewer (reflected) renders the temporary copy
       └─ Takeover: draw it ourselves
            ├─ qlbake.exe torrent  file.torrent           Rust: bencode → JSON
            ├─ qlbake.exe tar      file.tar               Rust: 512-byte headers → JSON
            ├─ qlbake.exe xmind    file.xmind dst.png     Rust: the embedded preview picture
            ├─ TorrentView / TarView                      WPF: three-line header + list
            ├─ MeshView                                   WPF: STL / OBJ in Viewport3D
            ├─ EpubView                                   WPF: zip → OPF → FlowDocument
            └─ XMindView                                  WPF: the picture at its own size
```

For the Office formats the shim answers `CanHandle`, bakes a temporary copy, and
passes it to the stock OfficeViewer through reflection. The original file is
never touched; the temporary copy is deleted on `Cleanup` and pruned on the next
start if a preview crashes mid-flight.

For the takeover formats nothing is shelled out to another plugin: the shim puts
its own `FrameworkElement` into `ContextObject.ViewerContent`. No Syncfusion, no
WebView, no reflection. Each kind asks for its own window size — a file list
780×460 (torrent) or 880×580 (tar), a page-shaped 820×900 for a book, 900×660 for
a mesh, and for a mind map the size of the picture it embeds. The size has to be
set in `Prepare`, not `View`: QuickLook builds the window in between, so a size
assigned in `View` arrives too late and every takeover preview opens at the
400×200 fallback. `.xmind` is the extreme case of that rule — the picture has to
be extracted before the window exists, so its extraction runs in `Prepare`.

### Word: rotation and flips are baked into the pixels

For every picture with a quarter-turn `rot` or a `flipH`/`flipV` flag, the helper
decodes the image, mirrors first and then rotates (the order OOXML applies them),
writes it as a new media part, adds a relationship for it, points `r:embed` at the
new relationship, removes `rot`/`flipH`/`flipV`, swaps `wp:extent` / `a:ext` when
needed, and shifts `posOffset` so the picture keeps the centre Word gave it.

180-degree rotations and plain flips keep their box; 90 and 270 swap width and
height. A flip combined with a quarter turn is applied as mirror-then-rotate,
which is what Word shows.

### Word: the page is drawn as printed, not re-flowed

The stock Word preview is only reachable when the host process matches the
installed Office. QuickLook 4.6 ships a single 32-bit `QuickLook.exe` (its own
`csproj` lists `x64` and `ARM64`, but the release package contains neither), and
64-bit Office refuses to hand its preview handler to a 32-bit process. The
OfficeViewer plugin then silently falls back to a Syncfusion rich-text layout,
which re-flows the document: table cell borders (dashed or not) disappear and
every picture is stretched to the text column, so the preview no longer looks
like the sheet that comes out of the printer.

So for `.docx`/`.docm` the shim stops trying to render XML and exports the file
to PDF first (WPS `KWPS.Application`, falling back to `Word.Application`, cached
under `%TEMP%\QuickLook\OfficeBake\docx-<hash>.pdf` keyed on path + mtime +
size), then draws the page itself with pdfium. Two consequences worth knowing:

- the preview shows exactly what Word prints, including dashed cell frames,
  picture boxes and page breaks — the same pixels as "export to PDF";
- the page is a bitmap, so the viewer has to do the things a PDF viewer does:
  Ctrl+wheel zooms around the cursor (0.5–6×, 15% a notch), left-drag pans when
  the page is larger than the window, and the sharp redraw happens on a worker
  thread once the input settles, so neither scrolling nor zooming stalls.

Set `QL_OFFICEBAKE_WORD_PDF=0` to fall back to the stock Word path.

### PowerPoint: the theme gets an East Asian font

`.pptx` is not rendered by a WPF control but converted to PDF first, and the
converter resolves fonts through `<a:ea typeface="…">` only. A deck saved with the
stock theme carries `<a:ea typeface=""/>` (the Chinese face lives in
`<a:font script="Hans" typeface="宋体"/>` instead), so `PresentationToPdfConverter`
renders the Latin part of every run and silently drops the rest — the title
`QuickLook 预览样本` comes out as `QuickLook`, and a Chinese-only subtitle line
vanishes completely.

`needs-ea-font` reports whether any `ppt/theme/*.xml` still has an empty slot;
`pptx` fills it with the deck's own `script="Hans"` face (`Microsoft YaHei` when
the theme does not name one) and repacks the package. Nothing else changes, so
Latin text keeps the font it asked for and the deck opens the same in PowerPoint.

### Excel: values are computed once, then written back

`scan` reports which cells hold a formula with a missing or empty `<v>`. The shim
computes those values with XlsIO and hands them back as JSON; `formula` writes
them into the sheet XML and repacks the workbook. Strings get `t="str"`,
booleans `t="b"`, error literals (`#DIV/0!`) `t="e"`, numbers lose the `t`
attribute.

Two value-type details that decide whether the preview matches Excel:

- dates are written back as serial numbers (`46365`), not as pre-formatted text.
  The display format belongs to the cell style; if a cell has a date format it
  renders as a date, and if it has `General` — like Excel — it renders the serial.
- a division by zero arrives from XlsIO as a non-finite number rather than an
  error flag. Left alone it would render blank, so it is written as the error
  literal Excel shows.

Two parsing details that a naive implementation gets wrong, and that the test
suite pins down:

- an empty cache is not always `<v></v>` — openpyxl writes `<v></v>`, template and
  script generators write `<v/>` or `<v />`, and all of them mean "no value";
- a self-closing blank cell (`<c r="B15" s="15" t="n" />`) must not be read as an
  opening tag, or it swallows the formula cell that follows it.

### Torrent: the old plugin cannot load on 4.x

`QuickLook.Plugin.TorrentViewer` v1.0.4 ships its own `QuickLook.Common.dll`
(0.0.0.0, 53 KB) next to a 4.5 host that expects 4.5.0.0 (100 KB). Every
`.torrent` — including a hand-checked, fully valid one — dies with
`NullReferenceException` inside `Plugin.View`, one stack frame deep, before any
bencode is read. So the sample was never the problem, and the fix is not in the
sample.

Ours parses the file itself: `src/bencode.rs` is a strict bencode reader (depth
limit 64, errors carry the byte offset, length prefixes are bytes not characters)
and `src/torrent.rs` turns it into name, trackers, comment, creator, creation
date, piece length, piece count, total size and a file list (single-file torrents
use `info.length`, multi-file ones join `info.files[].path` with `/`).

### Tar: PAX headers are not entries

GNU and POSIX tar put extended headers (`x`, `g`), long names (`L`, `K`) and
global metadata in front of the real entries. `tar -tvf` hides them; a naive
reader counts them, and a 3-file archive reports 9. `src/tar.rs` walks 512-byte
headers by hand — octal and base-256 size fields, ustar `prefix`, checksum
verification, PAX `path=` overriding the plain header — skips those records and
reports how many it skipped, so the summary line reads
`2 个文件夹 · 3 个文件 · 51.4 KB · 已忽略 3 条 PAX/GNU 元数据记录`.

`.tar.gz` and `.tgz` are unpacked to `%TEMP%\QuickLook\OfficeBake\*.tar` with
`GZipStream` first, then handed to the same reader; anything over 512 MB is
refused rather than expanded.

### STL / OBJ: the camera was the bug

The stock viewer uses a `PerspectiveCamera` with a near plane close enough that
the model fills and clips past the frame. `MeshView` reads binary and ASCII STL,
OBJ (negative indices, polygon fans), caps at 200k triangles by sampling, and
fits an `OrthographicCamera` to the bounding sphere both on load and on
`SizeChanged`, with the wheel changing zoom and a double click resetting it.

### EPUB: container → OPF → spine

`System.IO.Compression` plus `XDocument`: `META-INF/container.xml` gives the OPF,
the OPF gives manifest and spine, chapters are listed on the left and rendered
into a `FlowDocument` on the right (headings, paragraphs, lists, tables, images
read straight out of the zip, internal links jumping within the document).

### XMind: the picture is already inside the package

XMind saves a rendered PNG (occasionally a JPEG) of the map beside the document,
and a preview should just show that file. The old `XMindThumbnailViewer` (and the
2022 `XMindViewer`, which did the same thing) opened the zip themselves and threw
a `NullReferenceException` on packages where the entry they expected was missing —
it appears five times in one week of my own host log, several of them as
"unobserved exception on the finalizer thread", which ends the whole QuickLook
process with no dialog. Under QuickLook 4.x the generic `BinaryViewer` also claims
`.xmind` first, so often nothing showed at all.

`src/xmind.rs` opens the package once, ranks every entry whose name looks like a
preview (`Thumbnails/thumbnail.png` first, then any `thumbnail`, then anything
under `Thumbnails/`, then a bare image at the root), and stops at the first one
whose header verifies as PNG or JPEG. The dimensions come from that header, not
from decoding, so a preview costs one process launch and a few milliseconds:

```
qlbake xmind 草图.xmind %TEMP%\out.png
{"height":320,"ok":true,"path":"…\\out.png","width":480}
```

Exit code `1` with `{"ok":false,"reason":"no-thumbnail"}` is a normal answer — a
map saved without a picture still gets a window that says so, rather than a blank
preview or an exception. `XMindView` sizes the window to the picture (never
upscaling it), and a package the helper cannot read at all comes back as the
helper's own message.

## Install

## Install

Grab `ql-office-bake-v2.2.0.zip` from [Releases](https://github.com/Jonah-77/ql-office-bake/releases),
copy the `QuickLook.Plugin.OfficeBake` folder into

```
%APPDATA%\pooi.moe\QuickLook\QuickLook.Plugin\
```

and restart QuickLook (exit it from the tray, start it again). The folder holds
three files — `QuickLook.Plugin.OfficeBake.dll`, `QuickLook.Plugin.Metadata.config`
and `qlbake.exe` — and they must stay together: the DLL shells out to `qlbake.exe`
next to itself. The package also carries `install.ps1` and `uninstall.ps1` for
when copying by hand is not what you want; both work from the extracted folder
and leave the stock plugins alone.

To remove it, delete that folder. Nothing is written to the registry and the
stock `OfficeViewer` is left untouched, so previews fall straight back to it.

## Build

Needs Rust (2021+) and the .NET SDK with .NET Framework 4.6.2 reference
assemblies.

```powershell
.\build.ps1            # cargo build --release + dotnet build
.\build.ps1 -Install   # ... and install into QuickLook, restarting it
```

Paths default to the usual install locations and can be overridden:

```powershell
dotnet build .\plugin\QuickLook.Plugin.OfficeBake -c Release `
  -p:QuickLookDir="C:\Program Files\QuickLook" `
  -p:OfficeViewerDir="$env:APPDATA\pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.OfficeViewer" `
  -p:QlbakeExe="target\release\qlbake.exe"
```

`plugin\install.ps1` copies the assembly, metadata and `qlbake.exe` to
`%APPDATA%\pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.OfficeBake`. If a
legacy `QuickLook.Plugin.OfficeRotationFix` is present it is moved to `%TEMP%`
instead of being deleted, so it can be restored.

## Command line

```
qlbake has-rotation <file.docx>                  exit 0 when a 90/180/270 rotation exists
qlbake rotation     <src.docx> <dst.docx>        bake rotation into pixels
qlbake scan         <file.xlsx>                  JSON: sheets and cells without cached values
qlbake formula      <src.xlsx> <dst.xlsx> <values.json>
qlbake needs-ea-font <file.pptx>                 exit 0 when a theme has an empty CJK slot
qlbake pptx         <src.pptx> <dst.pptx>        fill the theme's East Asian font
qlbake torrent      <file.torrent>               JSON: name, trackers, file list, totals
qlbake tar          <file.tar>                   JSON: entry list, file/folder counts, skipped records
qlbake xmind        <file.xmind> <dst.png>       write the embedded preview picture, JSON with its size
qlbake version
```

Exit codes: `0` destination written (or listing printed), `1` nothing to do,
`2` unreadable input.

## Tests

`cargo test` covers the XML round-trip (namespace prefixes, entity references,
self-closing forms), stale-cell detection, the patch path (numbers, strings,
error literals), target/media resolution, bencode (length prefixes counted in
bytes, depth limit, truncation), torrent totals for both single- and multi-file
layouts, and tar (PAX skip and count, `path=` override, ustar prefix, base-256
sizes, checksum failures), plus the XMind side (candidate ranking, PNG and JPEG
headers, a package with no picture).

The rotation output was compared against the previous GDI+ implementation on
90/180/270 fixtures: same dimensions, and identical pixels after
`RotateFlip`; the flip path was checked the same way against `RotateNoneFlipX`.

### Comparing preview against Word and Excel

`tools\` builds a corpus of awkward-but-real documents and checks them against
the applications themselves:

```powershell
.\tools\make-samples.ps1      # writes 13 .docx + 10 .xlsx to the Desktop folder
.\tools\verify-samples.ps1    # opens each one in Word/Excel and compares
```

`make-samples.ps1` assembles the packages from `tools\template.docx` (an empty
document that already carries styles/settings/theme) and a generated marker
image, so every sample is reproducible and carries no real content. The corpus
covers quarter turns, both flips, a flip combined with a turn, non-quarter
angles, cropping, header pictures, inline pictures, tables and two pictures in
one paragraph; on the spreadsheet side: multi-sheet workbooks, text and date
functions, lookups, conditional counts, booleans, error values, merged cells, a
workbook that already has cached values, and a 300-row table.

`verify-samples.ps1` uses COM to be the judge:

- Word: opens the original and the baked copy and compares what Word reports for
  every picture — rotation cleared, displayed size (swapped for quarter turns)
  and centre position kept within 1.5 pt.
- Excel: reads the recalculated values from the workbook, compares them cell by
  cell with the values the plugin wrote into the copy, error cells against their
  displayed text.

Samples whose transform is out of scope come back as `INFO` (file unchanged), so
a `PASS`/`INFO` run means the preview and the real application agree everywhere
the plugin claims to work.

## Cross-format sweep

`tools/make-format-samples.ps1` builds samples across every format QuickLook has
a plugin for — images, documents, code and text, archives, audio/video, fonts,
ebooks, 3D models, PE files — and `tools/preview-probe` drives the real plugins
headlessly to see what each one actually draws:

```
pwsh -File tools\make-format-samples.ps1
pwsh -File tools\preview-probe\run-probe.ps1 -Root <sample folder>
```

The probe loads the installed plugin folder, picks the plugin by the same
priority rule QuickLook uses, then runs `Init` → `Prepare` → attach the content
to a real host window → `View`, waits, and saves a PNG plus timings and any
exception. Formats whose renderer needs the compositor (video, WebView, 3D
surfaces, PDF) come back black or with an exception, which is a limit of the
probe, not a verdict on the plugin — those still have to be eyeballed.

The seven formats in the table above were also confirmed on a real install by
pressing space on each file and reading the window, which is the only check that
covers the takeover viewers end to end.

## Limitations

- Word: only exact quarter turns are baked. Arbitrary angles and cropped
  (`srcRect`) pictures are left untouched — the renderer still decides those.
  Pictures inside groups (`grpSp`, `wgp`) are skipped: they need group-space math.
  `.doc`, `.rtf` and legacy formats are not handled.
- PowerPoint: the patch only fills the theme's `<a:ea>` slot; a run that sets its
  own empty `<a:ea>` (rare, but Word-made decks can) is left as is. Slides whose
  Chinese text does render are passed through untouched.
- Excel: the formula path still needs Syncfusion XlsIO to evaluate; the Rust side
  never guesses a result. If XlsIO cannot compute a cell, it stays empty and keeps
  rendering as it did before.
- Torrent: the file list is flat — no per-file progress, no piece map, no
  tracker scrape. Nothing is downloaded, so speeds and peers are not shown.
- Tar: no decompression except gzip; `.tar.bz2`, `.tar.xz`, `.tar.zst` fall back
  to the stock byte preview. Entries are listed, not extractable, and the list is
  read from the headers only, so a corrupt member's contents are never touched.
- STL/OBJ: normals are computed from geometry; OBJ materials (`.mtl`) and
  textures are ignored, so everything renders in one flat colour. Above 200k
  triangles the mesh is sampled rather than fully drawn.
- EPUB: no DRM, no `.mobi`/`.azw`, no CSS beyond what the reader maps by hand
  (font size, margins and colours from the stylesheet are not applied). Very
  large chapters render eagerly, not lazily.
- XMind: only the picture the app embedded is shown; the topic tree, notes and
  attachments are not read, so a map saved without a preview shows a note instead
  of its content. Old `.xmind` 2.x packages (single XML + a `Thumbnails` folder
  with `.png` inside) are read the same way — the picture is found, the document
  is not parsed.

## Licence

MIT.
