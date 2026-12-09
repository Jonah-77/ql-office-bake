# ql-office-bake

Two QuickLook preview bugs, fixed by rewriting the document before the renderer
sees it — plus a third one found while sweeping every format QuickLook supports.

- **Word**: pictures rotated 90/180/270 degrees, or flipped, in Word are
  previewed lying flat / unmirrored. The transform lives in `<a:xfrm rot="…"
  flipH="1">`, and Syncfusion `SfRichTextBoxAdv` — the control behind
  QuickLook's OfficeViewer — ignores it.
- **Excel**: formula cells show `0` when the workbook has no cached results.
  `OpenExcel()` in the OfficeViewer plugin calls `SuspendFormulaCalculation()`,
  so a cell whose `<v>` is empty has nothing to display.
- **PowerPoint**: every Chinese character disappears from the preview. Slides are
  converted to PDF by Syncfusion `PresentationToPdfConverter`, which only reads
  `<a:ea typeface="…">` and never falls back to the per-script fonts the stock
  Office theme declares instead.

All three are upstream limitations rather than QuickLook bugs (see QL-Win/QuickLook
#2077 and #2078, both closed as `upstream`), which is why the fix ships as a
higher-priority third-party plugin instead of a patch to core.

## How it works

The package surgery is Rust; the plugin slot has to stay .NET, because QuickLook
only loads .NET Framework assemblies (`net462`, `IViewer`).

```
QuickLook
  └─ QuickLook.Plugin.OfficeBake.dll        thin shim, Priority 10
       ├─ qlbake.exe rotation  src.docx dst.docx       Rust: bake pixels
       ├─ qlbake.exe scan      book.xlsx               Rust: find empty <v>
       ├─ Syncfusion XlsIO                             compute the missing values
       ├─ qlbake.exe formula   src.xlsx dst.xlsx v.json Rust: write them back
       ├─ qlbake.exe needs-ea-font deck.pptx            Rust: is the CJK slot empty?
       └─ qlbake.exe pptx      src.pptx dst.pptx        Rust: fill the theme's <a:ea>
            ↓
       QuickLook.Plugin.OfficeViewer (reflected) renders the temporary copy
```

The shim answers `CanHandle`, bakes a temporary copy, and passes it to the stock
OfficeViewer through reflection. The original file is never touched; the
temporary copy is deleted on `Cleanup` and pruned on the next start if a preview
crashes mid-flight.

### Word: rotation and flips are baked into the pixels

For every picture with a quarter-turn `rot` or a `flipH`/`flipV` flag, the helper
decodes the image, mirrors first and then rotates (the order OOXML applies them),
writes it as a new media part, adds a relationship for it, points `r:embed` at the
new relationship, removes `rot`/`flipH`/`flipV`, swaps `wp:extent` / `a:ext` when
needed, and shifts `posOffset` so the picture keeps the centre Word gave it.

180-degree rotations and plain flips keep their box; 90 and 270 swap width and
height. A flip combined with a quarter turn is applied as mirror-then-rotate,
which is what Word shows.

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
qlbake version
```

Exit codes: `0` destination written, `1` nothing to do, `2` unreadable input.

## Tests

`cargo test` covers the XML round-trip (namespace prefixes, entity references,
self-closing forms), stale-cell detection, the patch path (numbers, strings,
error literals) and target/media resolution.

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

`tools/make-format-samples.ps1` builds 51 samples across every format QuickLook
has a plugin for — images, documents, code and text, archives, audio/video,
fonts, ebooks, 3D models, PE files — and `tools/preview-probe` drives the real
plugins headlessly to see what each one actually draws:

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

## Limitations

- Only exact quarter turns are baked. Arbitrary angles and cropped (`srcRect`)
  pictures are left untouched — the renderer still decides those.
- Pictures inside groups (`grpSp`, `wgp`) are skipped: they need group-space math.
- `.doc`, `.rtf` and legacy formats are not handled.
- The PowerPoint path only fills the theme's `<a:ea>` slot; a run that sets its
  own empty `<a:ea>` (rare, but Word-made decks can) is left as is. Slides whose
  Chinese text does render are passed through untouched.
- The formula path still needs Syncfusion XlsIO to evaluate; the Rust side never
  guesses a result. If XlsIO cannot compute a cell, it stays empty and keeps
  rendering as it did before.

## Licence

MIT.

