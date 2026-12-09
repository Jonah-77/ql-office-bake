# ql-office-bake

Two QuickLook preview bugs, fixed by rewriting the document before the renderer
sees it.

- **Word**: pictures rotated 90/180/270 degrees in Word are previewed lying flat.
  The rotation lives in `<a:xfrm rot="...">`, and Syncfusion `SfRichTextBoxAdv` —
  the control behind QuickLook's OfficeViewer — ignores it.
- **Excel**: formula cells show `0` when the workbook has no cached results.
  `OpenExcel()` in the OfficeViewer plugin calls `SuspendFormulaCalculation()`,
  so a cell whose `<v>` is empty has nothing to display.

Both are upstream limitations rather than QuickLook bugs (see QL-Win/QuickLook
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
       └─ qlbake.exe formula   src.xlsx dst.xlsx v.json Rust: write them back
            ↓
       QuickLook.Plugin.OfficeViewer (reflected) renders the temporary copy
```

The shim answers `CanHandle`, bakes a temporary copy, and passes it to the stock
OfficeViewer through reflection. The original file is never touched; the
temporary copy is deleted on `Cleanup` and pruned on the next start if a preview
crashes mid-flight.

### Word: rotation is baked into the pixels

For every picture with a quarter-turn `rot`, the helper decodes the image,
rotates it, writes it as a new media part, adds a relationship for it, points
`r:embed` at the new relationship, removes `rot`, swaps `wp:extent` / `a:ext`,
and shifts `posOffset` so the picture keeps the centre Word gave it.

180-degree rotations keep their box; 90 and 270 swap width and height.

### Excel: values are computed once, then written back

`scan` reports which cells hold a formula with a missing or empty `<v>`. The shim
computes those values with XlsIO and hands them back as JSON; `formula` writes
them into the sheet XML and repacks the workbook. Strings get `t="str"`,
booleans `t="b"`, numbers lose the `t` attribute.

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
qlbake version
```

Exit codes: `0` destination written, `1` nothing to do, `2` unreadable input.

## Tests

`cargo test` covers the XML round-trip (namespace prefixes, entity references,
self-closing forms), stale-cell detection, the patch path, and target/media
resolution.

The rotation output was compared against the previous GDI+ implementation on
90/180/270 fixtures: same dimensions, and identical pixels after
`RotateFlip`.

## Limitations

- Only exact quarter turns are baked. Arbitrary angles, `flipH`/`flipV` and
  cropped pictures are left untouched — the renderer still decides those.
- Pictures inside groups (`grpSp`, `wgp`) are skipped: they need group-space math.
- `.doc`, `.rtf` and legacy formats are not handled.
- The formula path still needs Syncfusion XlsIO to evaluate; the Rust side never
  guesses a result. If XlsIO cannot compute a cell, it stays empty and keeps
  rendering as it did before.

## Licence

MIT.
