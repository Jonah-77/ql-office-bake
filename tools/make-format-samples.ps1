# 生成"各类格式"的预览样本，用来横向排查 QuickLook 各插件的显示/功能异常。
#
#   .\tools\make-format-samples.ps1 [-OutDir <文件夹>]
#
# 依赖：本机 ffmpeg（音视频/动图/WebP）、python + python-pptx（PPTX）、Word COM（PDF）。
# 所有内容都是现场生成的测试图案与假数据，不含任何真实业务内容。

param(
    [string]$OutDir = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'QuickLook预览测试\各格式样本'),
    [string]$Ffmpeg = 'ffmpeg',
    [string]$Python = 'py'
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing

# ffmpeg comes from PATH unless a full path is passed in; an empty one just
# means the audio/video samples stay empty, they are not required for the rest.
if ($Ffmpeg -notmatch '[\\/]') {
    $command = Get-Command $Ffmpeg -ErrorAction SilentlyContinue
    $Ffmpeg = if ($command) { $command.Source } else { '' }
}
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$utf8 = New-Object Text.UTF8Encoding($false)

function New-Folder([string]$path) {
    if (-not (Test-Path -LiteralPath $path)) { New-Item -ItemType Directory -Force -Path $path | Out-Null }
    return $path
}

function Write-Utf8([string]$path, [string]$text) {
    [IO.File]::WriteAllText($path, $text, $utf8)
}

# ---------------------------------------------------------------- images

function New-TestBitmap {
    param([int]$Width = 1200, [int]$Height = 800)

    $bitmap = New-Object Drawing.Bitmap($Width, $Height)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.Clear([Drawing.Color]::White)
        $graphics.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAliasGridFit

        # 顶部彩条：看色彩、看是否被拉伸
        $bars = @(
            [Drawing.Color]::FromArgb(220, 40, 40), [Drawing.Color]::FromArgb(240, 150, 30),
            [Drawing.Color]::FromArgb(230, 210, 40), [Drawing.Color]::FromArgb(40, 170, 70),
            [Drawing.Color]::FromArgb(40, 130, 220), [Drawing.Color]::FromArgb(110, 60, 180),
            [Drawing.Color]::FromArgb(20, 20, 20), [Drawing.Color]::FromArgb(245, 245, 245)
        )
        $barWidth = $Width / $bars.Count
        for ($i = 0; $i -lt $bars.Count; $i++) {
            $brush = New-Object Drawing.SolidBrush($bars[$i])
            $graphics.FillRectangle($brush, [int]($i * $barWidth), 0, [int][math]::Ceiling($barWidth), [int]($Height * 0.12))
            $brush.Dispose()
        }

        # 网格：看缩放与裁切
        $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(60, 160, 160, 160), 1)
        for ($x = 0; $x -lt $Width; $x += 100) { $graphics.DrawLine($pen, $x, 0, $x, $Height) }
        for ($y = 0; $y -lt $Height; $y += 100) { $graphics.DrawLine($pen, 0, $y, $Width, $y) }
        $pen.Dispose()

        # 对角线与圆：看方向是否被镜像
        $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(200, 200, 30, 30), 4)
        $graphics.DrawLine($pen, 0, [int]($Height * 0.12), $Width, $Height)
        $graphics.DrawEllipse($pen, [int]($Width * 0.55), [int]($Height * 0.5), [int]($Width * 0.3), [int]($Width * 0.3))
        $pen.Dispose()

        # 四角标记：一眼看出上下左右
        $cornerBrush = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(255, 0, 90, 200))
        $cornerSize = [int]($Width * 0.04)
        $graphics.FillRectangle($cornerBrush, 0, [int]($Height * 0.12), $cornerSize, $cornerSize)
        $graphics.FillRectangle($cornerBrush, $Width - $cornerSize, $Height - $cornerSize, $cornerSize, $cornerSize)
        $cornerBrush.Dispose()

        $font = New-Object Drawing.Font('Consolas', [int]($Width / 22), [Drawing.FontStyle]::Bold)
        $small = New-Object Drawing.Font('Segoe UI', [int]($Width / 55))
        try {
            $format = New-Object Drawing.StringFormat
            $format.Alignment = [Drawing.StringAlignment]::Center
            $graphics.DrawString(("{0}x{1}" -f $Width, $Height), $font, [Drawing.Brushes]::Black,
                (New-Object Drawing.RectangleF(0, ($Height * 0.30), $Width, ($Height * 0.2))), $format)
            $graphics.DrawString('TOP IS UP - 左上角有蓝块', $small, [Drawing.Brushes]::DimGray,
                (New-Object Drawing.RectangleF(0, ($Height * 0.52), $Width, ($Height * 0.1))), $format)
            $format.Dispose()
        }
        finally { $font.Dispose(); $small.Dispose() }

        return $bitmap
    }
    finally { $graphics.Dispose() }
}

function Save-Bitmap {
    param($Bitmap, [string]$Path, [string]$Format = 'Png', [int]$Quality = 85)

    if ($Format -eq 'Jpeg') {
        $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
        $parameters = New-Object Drawing.Imaging.EncoderParameters(1)
        $parameters.Param[0] = New-Object Drawing.Imaging.EncoderParameter([Drawing.Imaging.Encoder]::Quality, [long]$Quality)
        $Bitmap.Save($Path, $codec, $parameters)
        $parameters.Dispose()
        return
    }

    $Bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::$Format)
}

# ---------------------------------------------------------------- docx (text + table + picture)

function New-DocxSample {
    param([string]$Path, [string]$PicturePath)

    $skeleton = Join-Path $PSScriptRoot 'template.docx'
    $zip = [IO.Compression.ZipFile]::OpenRead($skeleton)
    $parts = @{}
    try {
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName.EndsWith('/')) { continue }
            $stream = $entry.Open()
            try {
                $memory = New-Object IO.MemoryStream
                $stream.CopyTo($memory)
                $parts[$entry.FullName] = $memory.ToArray()
                $memory.Dispose()
            }
            finally { $stream.Dispose() }
        }
    }
    finally { $zip.Dispose() }

    $documentTag = [regex]::Match([Text.Encoding]::UTF8.GetString($parts['word/document.xml']), '<w:document\b[^>]*>').Value

    $paragraph = {
        param([string]$text, [int]$size = 22, [bool]$bold = $false)
        $runProperties = '<w:rPr>' + $(if ($bold) { '<w:b/>' } else { '' }) + ('<w:sz w:val="{0}"/></w:rPr>' -f $size)
        '<w:p><w:r>' + $runProperties + '<w:t xml:space="preserve">' + $text + '</w:t></w:r></w:p>'
    }

    $body = ''
    $body += & $paragraph '各类格式预览样本 · Word 文档' 40 $true
    $body += & $paragraph '这一段用来检查中文换行、标点挤压、行距是否正常。下面故意写长一点：装箱单据里的尺码、颜色、数量、箱规经常混在一行，预览时如果换行错乱或者把字压到页边距外面，就是有问题的。'
    $body += & $paragraph 'English and numbers: 1234567.89 / 35.5% / #A1 / @user / 20GP x 12 CTNS.'
    $body += & $paragraph '下面是一张表格：' 22 $true

    $table = @'
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:color="808080"/><w:left w:val="single" w:sz="4" w:color="808080"/><w:bottom w:val="single" w:sz="4" w:color="808080"/><w:right w:val="single" w:sz="4" w:color="808080"/><w:insideH w:val="single" w:sz="4" w:color="808080"/><w:insideV w:val="single" w:sz="4" w:color="808080"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="1600"/><w:gridCol w:w="1600"/><w:gridCol w:w="2200"/></w:tblGrid>
<w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>品名</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>数量</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>单价</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>金额</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:p><w:r><w:t>帆布包 Canvas Tote</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>12</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>35.50</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>426.00</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:p><w:r><w:t>棉T恤 Cotton Tee</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>8</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>22.00</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>176.00</w:t></w:r></w:p></w:tc></w:tr>
<w:tr><w:tc><w:p><w:r><w:t>合计</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>602.00</w:t></w:r></w:p></w:tc></w:tr>
</w:tbl>
'@
    $body += $table
    $body += & $paragraph '下面是一张图片（未旋转，作为对照）：' 22 $true

    $picture = '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="4572000" cy="3048000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="1" name="Sample"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="sample.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdPic1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="3048000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    $body += $picture

    $parts['word/document.xml'] = [Text.Encoding]::UTF8.GetBytes(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + $documentTag +
        '<w:body>' + $body + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body></w:document>')

    $rels = [Text.Encoding]::UTF8.GetString($parts['word/_rels/document.xml.rels'])
    $rels = $rels.Replace('</Relationships>',
        '<Relationship Id="rIdPic1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/sample.png"/></Relationships>')
    $parts['word/_rels/document.xml.rels'] = [Text.Encoding]::UTF8.GetBytes($rels)
    $parts['word/media/sample.png'] = [IO.File]::ReadAllBytes($PicturePath)

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $archive = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in ($parts.Keys | Sort-Object)) {
                $entry = $archive.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $out = $entry.Open()
                try { $bytes = [byte[]]$parts[$name]; $out.Write($bytes, 0, $bytes.Length) } finally { $out.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ---------------------------------------------------------------- xlsx (plain, with cached values)

function New-XlsxSample {
    param([string]$Path)

    $rows = @'
<row r="1"><c r="A1" t="inlineStr"><is><t>品名</t></is></c><c r="B1" t="inlineStr"><is><t>数量</t></is></c><c r="C1" t="inlineStr"><is><t>单价</t></is></c><c r="D1" t="inlineStr"><is><t>金额</t></is></c></row>
<row r="2"><c r="A2" t="inlineStr"><is><t>帆布包</t></is></c><c r="B2"><v>12</v></c><c r="C2"><v>35.5</v></c><c r="D2"><f>B2*C2</f><v>426</v></c></row>
<row r="3"><c r="A3" t="inlineStr"><is><t>棉T恤</t></is></c><c r="B3"><v>8</v></c><c r="C3"><v>22</v></c><c r="D3"><f>B3*C3</f><v>176</v></c></row>
<row r="4"><c r="A4" t="inlineStr"><is><t>合计</t></is></c><c r="D4"><f>SUM(D2:D3)</f><v>602</v></c></row>
'@

    $sheet = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + $rows + '</sheetData></worksheet>'
    $workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    $rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'
    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    $types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'

    $entries = @{
        '[Content_Types].xml'        = $types
        '_rels/.rels'                = $rootRels
        'xl/workbook.xml'            = $workbook
        'xl/_rels/workbook.xml.rels' = $rels
        'xl/worksheets/sheet1.xml'   = $sheet
    }

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $archive = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in ($entries.Keys | Sort-Object)) {
                $entry = $archive.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $writer = New-Object IO.StreamWriter($entry.Open(), $utf8)
                try { $writer.Write([string]$entries[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ---------------------------------------------------------------- tiny zip builder

function New-ZipFromText {
    param([string]$Path, [hashtable]$Entries, [hashtable]$Binary = @{}, [string]$MimeType = $null)

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $archive = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            if ($MimeType) {
                # EPUB 要求 mimetype 是第一个、且不压缩的条目
                $entry = $archive.CreateEntry('mimetype', [IO.Compression.CompressionLevel]::NoCompression)
                $writer = New-Object IO.StreamWriter($entry.Open(), $utf8)
                try { $writer.Write($MimeType) } finally { $writer.Dispose() }
            }
            foreach ($name in $Entries.Keys) {
                $entry = $archive.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $writer = New-Object IO.StreamWriter($entry.Open(), $utf8)
                try { $writer.Write([string]$Entries[$name]) } finally { $writer.Dispose() }
            }
            foreach ($name in $Binary.Keys) {
                $entry = $archive.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $out = $entry.Open()
                try { $bytes = [byte[]]$Binary[$name]; $out.Write($bytes, 0, $bytes.Length) } finally { $out.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ================================================================ build

New-Folder $OutDir | Out-Null
$dirImages = New-Folder (Join-Path $OutDir '01-图片')
$dirDocs = New-Folder (Join-Path $OutDir '02-文档')
$dirCode = New-Folder (Join-Path $OutDir '03-代码与文本')
$dirArchives = New-Folder (Join-Path $OutDir '04-压缩包')
$dirMedia = New-Folder (Join-Path $OutDir '05-音视频')
$dirOther = New-Folder (Join-Path $OutDir '06-其他')

# ---- 图片
$base = New-TestBitmap -Width 1200 -Height 800
try {
    Save-Bitmap $base (Join-Path $dirImages '01-标准测试图.png')
    Save-Bitmap $base (Join-Path $dirImages '02-照片质量.jpg') 'Jpeg' 85
    Save-Bitmap $base (Join-Path $dirImages '03-位图.bmp') 'Bmp'
    Save-Bitmap $base (Join-Path $dirImages '04-扫描件风格.tif') 'Tiff'
}
finally { $base.Dispose() }

# 透明背景 + 细线，检查 alpha 与缩放
$alpha = New-Object Drawing.Bitmap(800, 600)
$alphaGraphics = [Drawing.Graphics]::FromImage($alpha)
try {
    $alphaGraphics.Clear([Drawing.Color]::Transparent)
    $alphaGraphics.SmoothingMode = [Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $alphaGraphics.FillEllipse([Drawing.Brushes]::Orange, 100, 100, 300, 300)
    $alphaGraphics.FillRectangle([Drawing.Brushes]::SeaGreen, 380, 220, 300, 260)
    $thin = New-Object Drawing.Pen([Drawing.Color]::Black, 1)
    for ($i = 0; $i -lt 20; $i++) { $alphaGraphics.DrawLine($thin, 0, $i * 30, 800, $i * 30) }
    $thin.Dispose()
    $alpha.Save((Join-Path $dirImages '05-透明背景.png'), [Drawing.Imaging.ImageFormat]::Png)
}
finally { $alphaGraphics.Dispose(); $alpha.Dispose() }

# 大图，检查缩放与内存
$big = New-TestBitmap -Width 4000 -Height 3000
try { Save-Bitmap $big (Join-Path $dirImages '06-四千万像素大图.jpg') 'Jpeg' 82 }
finally { $big.Dispose() }

# ICO
$icon = New-TestBitmap -Width 256 -Height 256
try {
    $handle = $icon.GetHicon()
    $managed = [Drawing.Icon]::FromHandle($handle)
    $fileStream = [IO.File]::Create((Join-Path $dirImages '07-图标.ico'))
    try { $managed.Save($fileStream) } finally { $fileStream.Dispose() }
    $managed.Dispose()
}
finally { $icon.Dispose() }

# SVG（矢量 + 文字 + 渐变）
Write-Utf8 (Join-Path $dirImages '08-矢量图.svg') @'
<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="800" height="600" viewBox="0 0 800 600">
  <defs>
    <linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0%" stop-color="#1f6feb"/><stop offset="100%" stop-color="#f0883e"/>
    </linearGradient>
  </defs>
  <rect width="800" height="600" fill="url(#g)"/>
  <circle cx="260" cy="300" r="150" fill="#ffffff" opacity="0.85"/>
  <rect x="430" y="180" width="260" height="240" fill="#0b3d2e" opacity="0.85"/>
  <text x="400" y="90" font-family="Segoe UI" font-size="44" fill="#ffffff" text-anchor="middle">SVG 矢量样本</text>
  <text x="400" y="540" font-family="Segoe UI" font-size="26" fill="#ffffff" text-anchor="middle">如果文字不显示或图形错位，就是渲染问题</text>
</svg>
'@

# 动画 GIF / WebP（ffmpeg）
$frames = New-Folder (Join-Path $env:TEMP 'ql-fmt-frames')
Get-ChildItem $frames -File -ErrorAction SilentlyContinue | Remove-Item -Force
for ($i = 1; $i -le 3; $i++) {
    $frame = New-TestBitmap -Width 480 -Height 320
    try {
        $graphics = [Drawing.Graphics]::FromImage($frame)
        try {
            $brush = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(200, (60 * $i), 60, (200 - 40 * $i)))
            $graphics.FillEllipse($brush, (40 + 80 * $i), 160, 120, 120)
            $brush.Dispose()
            $font = New-Object Drawing.Font('Segoe UI', 28, [Drawing.FontStyle]::Bold)
            $graphics.DrawString(("帧 {0}" -f $i), $font, [Drawing.Brushes]::White, 20, 20)
            $font.Dispose()
        }
        finally { $graphics.Dispose() }
        $frame.Save((Join-Path $frames ("frame{0}.png" -f $i)), [Drawing.Imaging.ImageFormat]::Png)
    }
    finally { $frame.Dispose() }
}

if ($Ffmpeg -and (Test-Path -LiteralPath $Ffmpeg)) {
    & $Ffmpeg -y -loglevel error -framerate 1 -i (Join-Path $frames 'frame%d.png') -loop 0 (Join-Path $dirImages '09-动画.gif')
    & $Ffmpeg -y -loglevel error -i (Join-Path $dirImages '01-标准测试图.png') -c:v libwebp -quality 80 (Join-Path $dirImages '10-WebP.webp')
}

# ---- 文档
$docxPicture = Join-Path $dirDocs 'docx-内嵌图片.png'
$docPicture = New-TestBitmap -Width 800 -Height 533
try { Save-Bitmap $docPicture $docxPicture 'Png' } finally { $docPicture.Dispose() }

New-DocxSample -Path (Join-Path $dirDocs '11-文字表格图片.docx') -PicturePath $docxPicture
New-XlsxSample -Path (Join-Path $dirDocs '12-表格含公式缓存.xlsx')

if (Get-Command -Name $Python -ErrorAction SilentlyContinue) {
    & $Python -3 (Join-Path $PSScriptRoot 'make-pptx.py') (Join-Path $dirDocs '13-演示文稿.pptx') (Join-Path $dirImages '01-标准测试图.png') 2>&1 | Out-Null
}

# PDF：交给 Word 导出，保证是真实的多页 PDF
$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open((Join-Path $dirDocs '11-文字表格图片.docx'), $false, $true)
    try {
        $document.ExportAsFixedFormat((Join-Path $dirDocs '14-两页PDF.pdf'), 17)
    }
    finally { $document.Close($false) }
}
catch { Write-Host ("PDF 导出失败：" + $_.Exception.Message) }
finally {
    if ($word) { $word.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    [GC]::Collect()
}

Write-Utf8 (Join-Path $dirDocs '15-纯文本.txt') @'
纯文本样本
==========

这是一段中文，用来检查换行与字体回退。
English lines are here to check whether the viewer wraps long lines or adds horizontal scrolling.

下面是一行很长的内容，故意超过一屏宽度，看看预览是自动折行还是出现横向滚动条：
ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789abcdefghijklmnopqrstuvwxyz-ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789abcdefghijklmnopqrstuvwxyz

制表符	分隔	测试
结尾没有换行符的最后一行
'@

Write-Utf8 (Join-Path $dirDocs '16-Markdown.md') @'
# Markdown 预览样本

## 二级标题

普通段落，包含**加粗**、*斜体*、`行内代码`、[链接](https://example.com)。

- 列表项一
- 列表项二
  - 嵌套项

| 品名 | 数量 | 单价 |
| --- | --- | --- |
| 帆布包 | 12 | 35.50 |
| 棉T恤 | 8 | 22.00 |

```powershell
Get-ChildItem -Recurse | Select-Object Name
```

> 引用块：如果这里渲染成灰色竖线，说明样式生效。
'@

$csv = New-Object Text.StringBuilder
[void]$csv.AppendLine('品名,规格,数量,单价,备注')
for ($i = 1; $i -le 120; $i++) {
    [void]$csv.AppendLine(('"帆布包 {0}","35x40cm, 加厚",{1},{2},"含逗号, 和引号""的备注"' -f $i, ($i % 17 + 1), (12.5 + $i)))
}
Write-Utf8 (Join-Path $dirDocs '17-表格数据.csv') $csv.ToString()

Write-Utf8 (Join-Path $dirDocs '18-嵌套数据.json') @'
{
  "order": "SO-2026-1209",
  "customer": { "name": "示例客户", "country": "TZ", "contacts": ["+255-000", "a@example.com"] },
  "lines": [
    { "sku": "17618", "qty": 12, "price": 35.5, "amount": 426 },
    { "sku": "17619", "qty": 8, "price": 22.0, "amount": 176 }
  ],
  "flags": { "urgent": true, "shipped": false, "note": null }
}
'@

Write-Utf8 (Join-Path $dirDocs '19-带命名空间.xml') @'
<?xml version="1.0" encoding="UTF-8"?>
<orders xmlns="urn:example:orders" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <order id="SO-2026-1209" currency="USD">
    <line sku="17618" qty="12"><price>35.50</price></line>
    <line sku="17619" qty="8"><price>22.00</price></line>
    <remark><![CDATA[含 <尖括号> 与 & 符号]]></remark>
  </order>
</orders>
'@

$log = New-Object Text.StringBuilder
for ($i = 1; $i -le 60; $i++) {
    [void]$log.AppendLine(('2026-12-09 18:{0:00}:{1:00} [INFO] worker-{2} processed file=SO-2026-{3}.xlsx rows={4} elapsed={5}ms' -f ($i % 60), (($i * 7) % 60), ($i % 4), $i, ($i * 13), ($i * 3)))
}
Write-Utf8 (Join-Path $dirDocs '20-运行日志.log') $log.ToString()

Write-Utf8 (Join-Path $dirDocs '21-网页.html') @'
<!DOCTYPE html>
<html lang="zh-CN"><head><meta charset="utf-8"><title>HTML 预览样本</title>
<style>
  body { font-family: "Segoe UI", "Microsoft YaHei", sans-serif; margin: 24px; color: #222; }
  h1 { color: #1f6feb; }
  .card { border: 1px solid #ddd; border-radius: 8px; padding: 16px; margin: 12px 0; box-shadow: 0 2px 6px rgba(0,0,0,.08); }
  table { border-collapse: collapse; width: 100%; }
  th, td { border: 1px solid #ccc; padding: 6px 10px; text-align: left; }
  th { background: #f4f6f8; }
  .bar { height: 14px; background: linear-gradient(90deg,#1f6feb,#f0883e); border-radius: 7px; }
</style></head>
<body>
  <h1>HTML 预览样本</h1>
  <div class="card"><p>这里有 CSS 渐变、圆角、阴影和表格，用来检查预览是不是真的走了浏览器内核。</p>
  <div class="bar"></div></div>
  <div class="card"><table><tr><th>品名</th><th>数量</th><th>单价</th></tr>
  <tr><td>帆布包</td><td>12</td><td>35.50</td></tr>
  <tr><td>棉T恤</td><td>8</td><td>22.00</td></tr></table></div>
  <div class="card"><p>内联 SVG：</p>
  <svg width="260" height="80"><rect width="260" height="80" rx="10" fill="#0b3d2e"/><text x="130" y="48" font-size="22" fill="#fff" text-anchor="middle">SVG in HTML</text></svg></div>
  <p style="color:#888">如果样式没生效、只看到一堆文字，说明预览退化成纯文本了。</p>
</body></html>
'@

Write-Utf8 (Join-Path $dirDocs '22-富文本.rtf') @'
{\rtf1\ansi\ansicpg936\deff0
{\fonttbl{\f0\fnil\fcharset134 Microsoft YaHei;}}
\f0\fs32\b RTF 预览样本\b0\par
\fs22 这一行检查中文字体与换行，English and numbers 1234.56\par
\par
\b 加粗\b0 、\i 斜体\i0 、\ul 下划线\ul0\par
}
'@

# ---- 代码与文本
Write-Utf8 (Join-Path $dirCode '23-脚本.py') @'
# -*- coding: utf-8 -*-
"""示例：带缩进、装饰器、超长行，用来检查代码高亮/等宽字体。"""

from dataclasses import dataclass


@dataclass
class Line:
    sku: str
    qty: int


def total(lines: list[Line], price: float = 35.5) -> float:
    return sum(line.qty for line in lines) * price


if __name__ == "__main__":
    print(total([Line("17618", 12), Line("17619", 8)]))
'@

Write-Utf8 (Join-Path $dirCode '24-类与泛型.cs') @'
using System;
using System.Collections.Generic;

namespace Sample
{
    public sealed class OrderLine
    {
        public string Sku { get; init; } = string.Empty;
        public int Quantity { get; init; }

        public override string ToString() => $"{Sku} x {Quantity}";
    }

    public static class OrderExtensions
    {
        public static decimal Total<T>(this IEnumerable<T> items, Func<T, decimal> selector)
        {
            var sum = 0m;
            foreach (var item in items) sum += selector(item);
            return sum;
        }
    }
}
'@

Write-Utf8 (Join-Path $dirCode '25-前端.js') @'
// 示例：嵌套缩进、模板字符串、超长行
const rows = [
  { sku: '17618', qty: 12, price: 35.5 },
  { sku: '17619', qty: 8, price: 22 },
];

const total = rows.reduce((sum, row) => sum + row.qty * row.price, 0);
const label = `合计 ${total.toFixed(2)} USD，共 ${rows.length} 行`;
console.log(label);
'@

Write-Utf8 (Join-Path $dirCode '26-查询.sql') @'
-- 示例：窗口函数与多表关联
WITH ranked AS (
    SELECT o.id,
           o.created_at,
           ROW_NUMBER() OVER (PARTITION BY o.customer_id ORDER BY o.created_at DESC) AS rn,
           SUM(l.qty * l.price) OVER (PARTITION BY o.customer_id) AS customer_total
    FROM orders o
    JOIN order_lines l ON l.order_id = o.id
    WHERE o.created_at >= DATE '2026-01-01'
)
SELECT * FROM ranked WHERE rn = 1 ORDER BY customer_total DESC;
'@

Write-Utf8 (Join-Path $dirCode '27-脚本.ps1') @'
# 示例：PowerShell 语法着色
param([string]$Path = '.', [switch]$Recurse)

$files = Get-ChildItem -LiteralPath $Path -File -Recurse:$Recurse
$files | ForEach-Object {
    [pscustomobject]@{
        Name = $_.Name
        Size = $_.Length
        Modified = $_.LastWriteTime.ToString('yyyy-MM-dd HH:mm')
    }
} | Sort-Object Size -Descending | Select-Object -First 20
'@

Write-Utf8 (Join-Path $dirCode '28-脚本.sh') @'
#!/usr/bin/env bash
set -euo pipefail

for f in "$@"; do
  printf '%s\t%s\n' "$(basename "$f")" "$(wc -c < "$f")"
done
'@

# ---- 压缩包
$payload = New-Folder (Join-Path $env:TEMP 'ql-fmt-payload')
Get-ChildItem $payload -Recurse -File -ErrorAction SilentlyContinue | Remove-Item -Force
$payloadSub = New-Folder (Join-Path $payload '子目录 中文名')
Write-Utf8 (Join-Path $payload 'readme.txt') "压缩包内说明：这里检查列表能否显示中文文件名与目录层级。`r`n"
Write-Utf8 (Join-Path $payloadSub '明细 2026-12-09.csv') "品名,数量`r`n帆布包,12`r`n棉T恤,8`r`n"
Copy-Item (Join-Path $dirImages '01-标准测试图.png') (Join-Path $payload '图片.png')

if (Test-Path -LiteralPath (Join-Path $dirArchives '31-普通压缩包.zip')) { Remove-Item (Join-Path $dirArchives '31-普通压缩包.zip') -Force }
Compress-Archive -Path (Join-Path $payload '*') -DestinationPath (Join-Path $dirArchives '31-普通压缩包.zip') -CompressionLevel Optimal
& tar -czf (Join-Path $dirArchives '32-压缩包.tar.gz') -C $payload .
& tar -cf (Join-Path $dirArchives '33-未压缩.tar') -C $payload .

# 坏包：截断，检查插件是否优雅报错而不是崩掉
$zipBytes = [IO.File]::ReadAllBytes((Join-Path $dirArchives '31-普通压缩包.zip'))
$truncated = New-Object byte[] ([int]($zipBytes.Length * 0.6))
[Array]::Copy($zipBytes, $truncated, $truncated.Length)
[IO.File]::WriteAllBytes((Join-Path $dirArchives '34-损坏的压缩包.zip'), $truncated)

# ---- 音视频
if ($Ffmpeg -and (Test-Path -LiteralPath $Ffmpeg)) {
    & $Ffmpeg -y -loglevel error -f lavfi -i "testsrc2=size=1280x720:rate=25:duration=6" -f lavfi -i "sine=frequency=440:duration=6" -c:v libx264 -pix_fmt yuv420p -c:a aac -shortest (Join-Path $dirMedia '41-横屏视频.mp4')
    & $Ffmpeg -y -loglevel error -f lavfi -i "testsrc2=size=720x1280:rate=25:duration=4" -f lavfi -i "sine=frequency=330:duration=4" -c:v libx264 -pix_fmt yuv420p -c:a aac -shortest (Join-Path $dirMedia '42-竖屏视频.mp4')
    & $Ffmpeg -y -loglevel error -f lavfi -i "testsrc2=size=1280x720:rate=25:duration=4" -f lavfi -i "sine=frequency=550:duration=4" -c:v libvpx-vp9 -b:v 1M -c:a libopus -shortest (Join-Path $dirMedia '43-网页视频.webm')
    & $Ffmpeg -y -loglevel error -f lavfi -i "testsrc2=size=1280x720:rate=25:duration=4" -f lavfi -i "sine=frequency=660:duration=4" -c:v libx264 -pix_fmt yuv420p -c:a aac -shortest (Join-Path $dirMedia '44-容器视频.mkv')
    & $Ffmpeg -y -loglevel error -f lavfi -i "sine=frequency=440:duration=8" -c:a libmp3lame -b:a 128k (Join-Path $dirMedia '45-音频.mp3')
    & $Ffmpeg -y -loglevel error -f lavfi -i "sine=frequency=440:duration=5" -c:a pcm_s16le (Join-Path $dirMedia '46-音频.wav')
    & $Ffmpeg -y -loglevel error -f lavfi -i "sine=frequency=440:duration=5" -c:a flac (Join-Path $dirMedia '47-无损音频.flac')
    & $Ffmpeg -y -loglevel error -f lavfi -i "sine=frequency=440:duration=5" -c:a aac -b:a 128k (Join-Path $dirMedia '48-音频.m4a')
}

# ---- 其他
$emlAttachment = [Convert]::ToBase64String([IO.File]::ReadAllBytes((Join-Path $dirImages '07-图标.ico')))
Write-Utf8 (Join-Path $dirOther '51-邮件.eml') @"
From: "示例发件人" <sender@example.com>
To: "示例收件人" <receiver@example.com>
Subject: =?utf-8?B?5L6L5a2Q6YKu5Lu277ya5bim6ZmE5Lu2?=
Date: Tue, 9 Dec 2026 18:00:00 +0800
MIME-Version: 1.0
Content-Type: multipart/mixed; boundary="BOUNDARY-1"

--BOUNDARY-1
Content-Type: text/plain; charset="utf-8"

这是一封测试邮件，正文含中文与 English。
If the preview shows raw headers, the mail plugin is not being used.

--BOUNDARY-1
Content-Type: image/x-icon; name="attachment.ico"
Content-Transfer-Encoding: base64
Content-Disposition: attachment; filename="attachment.ico"

$emlAttachment
--BOUNDARY-1--
"@

# 字体：拷两个系统字体（不涉及任何个人文件）
$fontSources = @(
    (Join-Path $env:WINDIR 'Fonts\consola.ttf'),
    (Join-Path $env:WINDIR 'Fonts\msyh.ttc')
) | Where-Object { Test-Path -LiteralPath $_ }
$index = 1
foreach ($font in $fontSources) {
    $target = Join-Path $dirOther ('52-字体{0}{1}' -f $index, [IO.Path]::GetExtension($font))
    Copy-Item -LiteralPath $font -Destination $target -Force
    $index++
}

# STL / OBJ：立方体
Write-Utf8 (Join-Path $dirOther '53-三维模型.stl') @'
solid cube
  facet normal 0 0 -1
    outer loop
      vertex 0 0 0
      vertex 0 1 0
      vertex 1 1 0
    endloop
  endfacet
  facet normal 0 0 -1
    outer loop
      vertex 0 0 0
      vertex 1 1 0
      vertex 1 0 0
    endloop
  endfacet
  facet normal 0 0 1
    outer loop
      vertex 0 0 1
      vertex 1 0 1
      vertex 1 1 1
    endloop
  endfacet
  facet normal 0 0 1
    outer loop
      vertex 0 0 1
      vertex 1 1 1
      vertex 0 1 1
    endloop
  endfacet
  facet normal -1 0 0
    outer loop
      vertex 0 0 0
      vertex 0 1 0
      vertex 0 1 1
    endloop
  endfacet
  facet normal -1 0 0
    outer loop
      vertex 0 0 0
      vertex 0 1 1
      vertex 0 0 1
    endloop
  endfacet
  facet normal 1 0 0
    outer loop
      vertex 1 0 0
      vertex 1 1 0
      vertex 1 1 1
    endloop
  endfacet
  facet normal 1 0 0
    outer loop
      vertex 1 0 0
      vertex 1 1 1
      vertex 1 0 1
    endloop
  endfacet
endsolid cube
'@

Write-Utf8 (Join-Path $dirOther '54-三维模型.obj') @'
# 立方体
v 0 0 0
v 1 0 0
v 1 1 0
v 0 1 0
v 0 0 1
v 1 0 1
v 1 1 1
v 0 1 1
f 1 2 3 4
f 5 6 7 8
f 1 2 6 5
f 2 3 7 6
f 3 4 8 7
f 4 1 5 8
'@

# EPUB（必须带 toc.ncx 并在 spine 上声明 toc，否则 EpubViewer 报 "TOC is missing"）
New-ZipFromText -Path (Join-Path $dirOther '55-电子书.epub') -MimeType 'application/epub+zip' -Entries @{
    'META-INF/container.xml' = '<?xml version="1.0"?><container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container"><rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles></container>'
    'OEBPS/content.opf'      = '<?xml version="1.0" encoding="utf-8"?><package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="id"><metadata xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:identifier id="id">urn:uuid:00000000-0000-0000-0000-000000000001</dc:identifier><dc:title>预览测试电子书</dc:title><dc:language>zh-CN</dc:language></metadata><manifest><item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/><item id="ncx" href="toc.ncx" media-type="application/x-dtbncx+xml"/><item id="c1" href="chapter1.xhtml" media-type="application/xhtml+xml"/></manifest><spine toc="ncx"><itemref idref="c1"/></spine></package>'
    'OEBPS/toc.ncx'          = '<?xml version="1.0" encoding="utf-8"?><ncx xmlns="http://www.daisy.org/z3986/2005/ncx/" version="2005-1"><head><meta name="dtb:uid" content="urn:uuid:00000000-0000-0000-0000-000000000001"/></head><docTitle><text>预览测试电子书</text></docTitle><navMap><navPoint id="np1" playOrder="1"><navLabel><text>第一章</text></navLabel><content src="chapter1.xhtml"/></navPoint></navMap></ncx>'
    'OEBPS/nav.xhtml'        = '<?xml version="1.0" encoding="utf-8"?><html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops"><head><title>目录</title></head><body><nav epub:type="toc"><ol><li><a href="chapter1.xhtml">第一章</a></li></ol></nav></body></html>'
    'OEBPS/chapter1.xhtml'   = '<?xml version="1.0"?><html xmlns="http://www.w3.org/1999/xhtml"><head><title>第一章</title></head><body><h1>第一章</h1><p>这是电子书的第一段，用来检查 EPUB 预览是否正常分页与排版。</p><p>Second paragraph in English.</p></body></html>'
}

# Torrent（bencode）—— 每个字节串都按真实长度写出，长度写错会让解析器读串位、预览直接 NRE
$announce = 'http://tracker.example.com/announce'
$torrentName = 'sample-torrent.bin'
$pieceHash = 'a' * 20
$torrent = 'd8:announce' + $announce.Length + ':' + $announce +
    '4:infod6:lengthi1799e4:name' + $torrentName.Length + ':' + $torrentName +
    '12:piece lengthi16384e6:pieces' + $pieceHash.Length + ':' + $pieceHash + 'ee'
Write-Utf8 (Join-Path $dirOther '56-种子.torrent') $torrent

# XMind（Zen 格式的最小包；必须带 Thumbnails/thumbnail.png，否则缩略图预览一片黑）
$thumbPath = Join-Path $OutDir 'xmind-thumb.png'
New-ZipFromText -Path (Join-Path $dirOther '57-脑图.xmind') -Entries @{
    'content.json' = '[{"id":"sheet1","title":"预览测试脑图","rootTopic":{"id":"root","title":"中心主题","children":{"attached":[{"id":"a","title":"分支一"},{"id":"b","title":"分支二"}]}}}]'
    'metadata.json' = '{"creator":{"name":"ql-office-bake","version":"1.0"}}'
    'manifest.json' = '{"file-entries":{"content.json":{},"metadata.json":{},"Thumbnails/thumbnail.png":{}}}'
}

$thumbnail = New-TestBitmap -Width 640 -Height 400
$thumbGraphics = [Drawing.Graphics]::FromImage($thumbnail)
try {
    $thumbGraphics.Clear([Drawing.Color]::White)
    $thumbFont = New-Object Drawing.Font('Microsoft YaHei', 14)
    $thumbGraphics.FillEllipse((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(70, 130, 180))), 220, 160, 200, 60)
    $thumbGraphics.DrawString('中心主题', $thumbFont, [Drawing.Brushes]::White, 262, 176)
    foreach ($branch in @(@{ X = 60; Y = 60; T = '分支一' }, @{ X = 60; Y = 280; T = '分支二' })) {
        $thumbGraphics.DrawLine((New-Object Drawing.Pen([Drawing.Color]::FromArgb(70, 130, 180), 2)), 220, 190, ($branch.X + 140), ($branch.Y + 25))
        $thumbGraphics.FillRectangle((New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(175, 216, 245))), $branch.X, $branch.Y, 140, 50)
        $thumbGraphics.DrawString($branch.T, $thumbFont, [Drawing.Brushes]::Black, ($branch.X + 25), ($branch.Y + 14))
    }
    $thumbFont.Dispose()
}
finally { $thumbGraphics.Dispose() }
Save-Bitmap -Bitmap $thumbnail -Path $thumbPath -Format Png
$thumbnail.Dispose()

$stream = [IO.File]::Open((Join-Path $dirOther '57-脑图.xmind'), [IO.FileMode]::Open)
try {
    $archive = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $entry = $archive.CreateEntry('Thumbnails/thumbnail.png', [IO.Compression.CompressionLevel]::Optimal)
        $out = $entry.Open()
        try {
            $bytes = [IO.File]::ReadAllBytes($thumbPath)
            $out.Write($bytes, 0, $bytes.Length)
        }
        finally { $out.Dispose() }
    }
    finally { $archive.Dispose() }
}
finally { $stream.Dispose() }

# APK（结构最小，安卓清单是文本，属于"看起来像但不是合法二进制"的样本）
New-ZipFromText -Path (Join-Path $dirOther '58-安卓包.apk') -Entries @{
    'AndroidManifest.xml' = '<?xml version="1.0" encoding="utf-8"?><manifest xmlns:android="http://schemas.android.com/apk/res/android" package="com.example.sample"><application android:label="Sample"/></manifest>'
    'classes.dex'         = 'not-a-real-dex'
    'resources.arsc'      = 'not-a-real-arsc'
}

# 可执行文件 / 库（用我们自己的产物，不涉及系统文件）
$exe = Join-Path (Split-Path -Parent $PSScriptRoot) 'target\release\qlbake.exe'
if (-not (Test-Path -LiteralPath $exe)) {
    $metadata = & cargo metadata --format-version 1 --no-deps 2>$null | ConvertFrom-Json
    if ($metadata) { $exe = Join-Path $metadata.target_directory 'release\qlbake.exe' }
}
if (Test-Path -LiteralPath $exe) {
    Copy-Item $exe (Join-Path $dirOther '59-可执行文件.exe') -Force
}
$dll = Join-Path $env:APPDATA 'pooi.moe\QuickLook\QuickLook.Plugin\QuickLook.Plugin.OfficeBake\QuickLook.Plugin.OfficeBake.dll'
if (Test-Path -LiteralPath $dll) {
    Copy-Item $dll (Join-Path $dirOther '60-程序集.dll') -Force
}

Get-ChildItem -LiteralPath $OutDir -Recurse -File | Group-Object { Split-Path $_.DirectoryName -Leaf } |
    Select-Object Name, Count, @{n = 'SizeMB'; e = {[math]::Round((($_.Group | Measure-Object Length -Sum).Sum / 1MB), 1)}} |
    Format-Table -AutoSize
Write-Host ('样本目录：' + $OutDir)
