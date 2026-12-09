# 生成 QuickLook 预览测试样本：Word 图片变换 + Excel 公式缓存。
#
#   .\tools\make-samples.ps1 [-OutDir <folder>]
#
# 样本全部由脚本现场拼装成 OOXML 包，不含任何真实业务数据。

param(
    [string]$OutDir = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'QuickLook预览测试')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
$NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
$NS_S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'

function New-ZipPackage {
    param([string]$Path, [hashtable]$Entries)

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in ($Entries.Keys | Sort-Object)) {
                $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
                try { $writer.Write([string]$Entries[$name]) } finally { $writer.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
}

function New-ZipPackageWithBinary {
    param([string]$Path, [hashtable]$Entries, [hashtable]$BinaryEntries)

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in ($Entries.Keys | Sort-Object)) {
                $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
                try { $writer.Write([string]$Entries[$name]) } finally { $writer.Dispose() }
            }
            foreach ($name in ($BinaryEntries.Keys | Sort-Object)) {
                $entry = $zip.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $out = $entry.Open()
                try { $bytes = [byte[]]$BinaryEntries[$name]; $out.Write($bytes, 0, $bytes.Length) } finally { $out.Dispose() }
            }
        }
        finally { $zip.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ---------------------------------------------------------------- marker image

function New-MarkerPng {
    param([string]$Path, [int]$Width = 600, [int]$Height = 300)

    $bitmap = New-Object Drawing.Bitmap($Width, $Height)
    $graphics = [Drawing.Graphics]::FromImage($bitmap)
    try {
        $graphics.Clear([Drawing.Color]::White)
        $graphics.TextRenderingHint = [Drawing.Text.TextRenderingHint]::AntiAlias

        # 四条不同颜色的边：旋转/翻转后一眼能看出方向
        $graphics.FillRectangle([Drawing.Brushes]::Crimson, 0, 0, 60, $Height)             # 左 红
        $graphics.FillRectangle([Drawing.Brushes]::RoyalBlue, 0, 0, $Width, 40)             # 上 蓝
        $graphics.FillRectangle([Drawing.Brushes]::SeaGreen, $Width - 60, 0, 60, $Height)   # 右 绿
        $graphics.FillRectangle([Drawing.Brushes]::Goldenrod, 0, $Height - 40, $Width, 40)  # 下 黄

        $font = New-Object Drawing.Font('Arial', 48, [Drawing.FontStyle]::Bold)
        $small = New-Object Drawing.Font('Arial', 20)
        $format = New-Object Drawing.StringFormat
        $format.Alignment = [Drawing.StringAlignment]::Center
        $format.LineAlignment = [Drawing.StringAlignment]::Center
        try {
            $graphics.DrawString('UP', $font, [Drawing.Brushes]::Black, (New-Object Drawing.RectangleF(60, 40, ($Width - 120), 100)), $format)
            $graphics.DrawString('DOWN', $font, [Drawing.Brushes]::DimGray, (New-Object Drawing.RectangleF(60, ($Height - 140), ($Width - 120), 100)), $format)
            $graphics.DrawString('LEFT', $small, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF(0, 140, 60, 30)), $format)
            $graphics.DrawString('RIGHT', $small, [Drawing.Brushes]::White, (New-Object Drawing.RectangleF(($Width - 60), 140, 60, 30)), $format)
        }
        finally {
            $font.Dispose(); $small.Dispose(); $format.Dispose()
        }

        $bitmap.Save($Path, [Drawing.Imaging.ImageFormat]::Png)
    }
    finally {
        $graphics.Dispose(); $bitmap.Dispose()
    }
}

# ---------------------------------------------------------------- docx helpers

function New-PictureXml {
    param(
        [int]$Id,
        [string]$RelationshipId,
        [long]$Cx,
        [long]$Cy,
        [int]$Rotation = 0,
        [bool]$FlipH = $false,
        [bool]$FlipV = $false,
        [string]$CropLeft = '',
        [bool]$Inline = $false
    )

    $transform = '<a:xfrm'
    $attributes = @()
    if ($Rotation -ne 0) { $attributes += ('rot="{0}"' -f $Rotation) }
    if ($FlipH) { $attributes += 'flipH="1"' }
    if ($FlipV) { $attributes += 'flipV="1"' }
    if ($attributes.Count -gt 0) { $transform += ' ' + ($attributes -join ' ') }
    $transform += ('><a:off x="0" y="0"/><a:ext cx="{0}" cy="{1}"/></a:xfrm>' -f $Cx, $Cy)

    $sourceRect = ''
    if ($CropLeft -ne '') { $sourceRect = ('<a:srcRect l="{0}"/>' -f $CropLeft) }

    $graphic = @"
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="$Id" name="marker$Id"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="$RelationshipId"/>$sourceRect<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr>$transform<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>
"@

    if ($Inline) {
        return @"
<w:r xmlns:a="$NS_A" xmlns:pic="$NS_PIC" xmlns:wp="$NS_WP"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="$Cx" cy="$Cy"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="$Id" name="Picture $Id"/><wp:cNvGraphicFramePr/>$graphic</wp:inline></w:drawing></w:r>
"@
    }

    return @"
<w:r xmlns:a="$NS_A" xmlns:pic="$NS_PIC" xmlns:wp="$NS_WP"><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="25$Id" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="$Cx" cy="$Cy"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="$Id" name="Picture $Id"/><wp:cNvGraphicFramePr/>$graphic</wp:anchor></w:drawing></w:r>
"@
}

# Word 不接受"只有 document.xml"的极简包，这里拿仓库里的 template.docx
# （含 styles/settings/theme/fontTable/docProps 的空壳）当模板，只替换正文与图片关系。
$script:DocxSkeleton = Join-Path $PSScriptRoot 'template.docx'

function Get-SkeletonText {
    param([string]$PartName)

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($script:DocxSkeleton)
    try {
        $entry = $zip.GetEntry($PartName)
        if ($null -eq $entry) { throw "骨架包缺少部件：$PartName" }
        $reader = New-Object IO.StreamReader($entry.Open())
        try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    finally { $zip.Dispose() }
}

function New-Docx {
    param(
        [string]$Path,
        [string]$Body,
        [string]$HeaderPart = ''
    )

    Add-Type -AssemblyName System.IO.Compression.FileSystem

    # 骨架包的全部部件原样带走（二进制），后面按需覆盖
    $binary = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($script:DocxSkeleton)
    try {
        foreach ($entry in $zip.Entries) {
            if ($entry.FullName.EndsWith('/')) { continue }
            $stream = $entry.Open()
            try {
                $memory = New-Object IO.MemoryStream
                $stream.CopyTo($memory)
                $binary[$entry.FullName] = $memory.ToArray()
                $memory.Dispose()
            }
            finally { $stream.Dispose() }
        }
    }
    finally { $zip.Dispose() }

    $documentTag = [regex]::Match([Text.Encoding]::UTF8.GetString($binary['word/document.xml']), '<w:document\b[^>]*>').Value
    if ($documentTag -eq '') { throw '骨架 document.xml 缺少 w:document 根元素' }

    $headerReference = ''
    if ($HeaderPart -ne '') {
        $headerReference = '<w:headerReference w:type="default" r:id="rIdHdr1"/>'
    }

    $bodyXml = '<w:body>' + $Body + '<w:sectPr>' + $headerReference +
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr></w:body>'

    $text = @{}
    $binary['word/document.xml'] = [Text.Encoding]::UTF8.GetBytes('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" + $documentTag + $bodyXml + '</w:document>')
    $binary['word/media/marker.png'] = $script:markerBytes

    # 图片关系挂在 document.xml.rels 上，保留骨架原有的 styles/settings 等关系
    $relsXml = [Text.Encoding]::UTF8.GetString($binary['word/_rels/document.xml.rels'])
    $extraRels = '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/marker.png"/>'
    if ($HeaderPart -ne '') {
        $extraRels += '<Relationship Id="rIdHdr1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
    }
    $binary['word/_rels/document.xml.rels'] = [Text.Encoding]::UTF8.GetBytes($relsXml.Replace('</Relationships>', $extraRels + '</Relationships>'))

    if ($HeaderPart -ne '') {
        $binary['word/header1.xml'] = [Text.Encoding]::UTF8.GetBytes($HeaderPart)
        $binary['word/_rels/header1.xml.rels'] = [Text.Encoding]::UTF8.GetBytes(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $NS_PKG_REL +
            '"><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/marker.png"/></Relationships>')
        $typesXml = [Text.Encoding]::UTF8.GetString($binary['[Content_Types].xml'])
        if ($typesXml -notmatch 'header\+xml') {
            $typesXml = $typesXml.Replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>')
            $binary['[Content_Types].xml'] = [Text.Encoding]::UTF8.GetBytes($typesXml)
        }
    }

    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $stream = [IO.File]::Open($Path, [IO.FileMode]::CreateNew)
    try {
        $archive = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in ($binary.Keys | Sort-Object)) {
                $entry = $archive.CreateEntry($name, [IO.Compression.CompressionLevel]::Optimal)
                $out = $entry.Open()
                try { $bytes = [byte[]]$binary[$name]; $out.Write($bytes, 0, $bytes.Length) } finally { $out.Dispose() }
            }
        }
        finally { $archive.Dispose() }
    }
    finally { $stream.Dispose() }
}

# ---------------------------------------------------------------- xlsx helpers

function New-Xlsx {
    param([string]$Path, [array]$Sheets)

    # $Sheets: @( @{ Name='Sheet1'; Xml='<sheetData>...' } )

    $sheetEntries = @{}
    $sheetTags = @()
    $sheetRels = @()
    $overrides = @()

    for ($i = 0; $i -lt $Sheets.Count; $i++) {
        $index = $i + 1
        $name = $Sheets[$i].Name
        $sheetTags += ('<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f $name, $index)
        $sheetRels += ('<Relationship Id="rId{0}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $index)
        $overrides += ('<Override PartName="/xl/worksheets/sheet{0}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' -f $index)

        $sheetEntries["xl/worksheets/sheet$index.xml"] = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="$NS_S">$($Sheets[$i].Xml)</worksheet>
"@
    }

    $workbook = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="$NS_S" xmlns:r="$NS_R"><sheets>$($sheetTags -join '')</sheets></workbook>
"@

    $workbookRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="$NS_PKG_REL">$($sheetRels -join '')</Relationships>
"@

    $contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>$($overrides -join '')</Types>
"@

    $rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="$NS_PKG_REL"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>
"@

    $entries = @{
        '[Content_Types].xml'            = $contentTypes
        '_rels/.rels'                    = $rootRels
        'xl/workbook.xml'                = $workbook
        'xl/_rels/workbook.xml.rels'     = $workbookRels
    }
    foreach ($key in $sheetEntries.Keys) { $entries[$key] = $sheetEntries[$key] }

    New-ZipPackage -Path $Path -Entries $entries
}

function Cell([string]$Ref, [string]$Inner) { '<c r="{0}">{1}</c>' -f $Ref, $Inner }
function Num([string]$Ref, [double]$Value) { Cell $Ref ('<v>{0}</v>' -f $Value) }
function Text([string]$Ref, [string]$Value) { '<c r="{0}" t="inlineStr"><is><t>{1}</t></is></c>' -f $Ref, $Value }
function Formula([string]$Ref, [string]$Expression) { Cell $Ref ('<f>{0}</f><v/></c>' -f $Expression) }
function FormulaCached([string]$Ref, [string]$Expression, [double]$Value) { Cell $Ref ('<f>{0}</f><v>{1}</v>' -f $Expression, $Value) }
function Row([int]$Index, [string]$Cells) { '<row r="{0}">{1}</row>' -f $Index, $Cells }

# ---------------------------------------------------------------- build

if (-not (Test-Path -LiteralPath $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
Get-ChildItem -LiteralPath $OutDir -File | Remove-Item -Force

$markerPath = Join-Path $OutDir 'marker.png'
New-MarkerPng -Path $markerPath
$script:markerBytes = [IO.File]::ReadAllBytes($markerPath)
Remove-Item -LiteralPath $markerPath -Force

$cx = 5715000
$cy = 2857500

$heading = '<w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr><w:t>WORD 图片变换样本</w:t></w:r></w:p>'
$caption = { param($text) '<w:p><w:r><w:t>' + $text + '</w:t></w:r></w:p>' }

# 01 90°
New-Docx -Path (Join-Path $OutDir '01-旋转90度.docx') -Body ($heading + (& $caption '期望：预览里图片竖起来，蓝色边在上、红色边在左。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000) + '</w:p>')

# 02 180°
New-Docx -Path (Join-Path $OutDir '02-旋转180度.docx') -Body ($heading + (& $caption '期望：预览里图片上下颠倒，黄色边在上、蓝色边在下。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 10800000) + '</w:p>')

# 03 270°
New-Docx -Path (Join-Path $OutDir '03-旋转270度.docx') -Body ($heading + (& $caption '期望：预览里图片竖起来，蓝色边在右、红色边在右下方。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 16200000) + '</w:p>')

# 04 水平翻转
New-Docx -Path (Join-Path $OutDir '04-水平翻转.docx') -Body ($heading + (& $caption '期望：红边在右、绿边在左，文字左右镜像。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -FlipH $true) + '</w:p>')

# 05 垂直翻转
New-Docx -Path (Join-Path $OutDir '05-垂直翻转.docx') -Body ($heading + (& $caption '期望：蓝边在下、黄边在上，文字上下镜像。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -FlipV $true) + '</w:p>')

# 06 旋转 90 + 水平翻转
New-Docx -Path (Join-Path $OutDir '06-旋转90加水平翻转.docx') -Body ($heading + (& $caption '期望：竖图，且与原 90 度样本左右相反。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000 -FlipH $true) + '</w:p>')

# 07 非 90 倍数（预期不处理，保持原样）
New-Docx -Path (Join-Path $OutDir '07-旋转35度-预期不处理.docx') -Body ($heading + (& $caption '期望：预览可能与 Word 不同（插件只处理 90/180/270），用于确认不会被改坏。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 2100000) + '</w:p>')

# 08 两张图：一张正放，一张 90 度
$twoPictures = (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy) + (New-PictureXml -Id 2 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000)
New-Docx -Path (Join-Path $OutDir '08-两图混合.docx') -Body ($heading + (& $caption '期望：第一张正放不动，第二张竖起来。') + '<w:p>' + $twoPictures + '</w:p>')

# 09 页眉里的旋转图
$headerPicture = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="$NS_W" xmlns:r="$NS_R" xmlns:wp="$NS_WP" xmlns:a="$NS_A" xmlns:pic="$NS_PIC"><w:p>$(New-PictureXml -Id 9 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000)</w:p></w:hdr>
"@
New-Docx -Path (Join-Path $OutDir '09-页眉旋转图.docx') -Body ($heading + (& $caption '期望：页眉里的图片同样竖起来。')) -HeaderPart $headerPicture

# 10 裁剪 + 旋转（预期不处理）
New-Docx -Path (Join-Path $OutDir '10-裁剪加旋转-预期不处理.docx') -Body ($heading + (& $caption '期望：插件跳过裁剪图，预览可能与 Word 不同。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000 -CropLeft '15000') + '</w:p>')

# 11 嵌入式（inline）+ 文字环绕
New-Docx -Path (Join-Path $OutDir '11-嵌入式图片.docx') -Body ($heading + (& $caption '期望：嵌入式图片同样竖起来，段落排版不乱。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Rotation 5400000 -Inline $true) + '</w:p>')

# 12 完全没有变换（对照）
New-Docx -Path (Join-Path $OutDir '12-无变换-对照.docx') -Body ($heading + (& $caption '期望：原样预览，插件不应介入。') + '<w:p>' + (New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx $cx -Cy $cy -Inline $true) + '</w:p>')

# 13 表格里的旋转图
$tableRows = @"
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>左列文字</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p>$(New-PictureXml -Id 1 -RelationshipId 'rIdImg1' -Cx 2857500 -Cy 1428750 -Rotation 10800000 -Inline $true)</w:p></w:tc></w:tr></w:tbl>
"@
New-Docx -Path (Join-Path $OutDir '13-表格内旋转图.docx') -Body ($heading + (& $caption '期望：表格里的图片旋转 180 度后正常显示，列宽不变。') + $tableRows)

# ---- Excel 样本（单独文件，点源加载）
. (Join-Path $PSScriptRoot 'samples-xlsx.ps1')

Get-ChildItem -LiteralPath $OutDir -File | Select-Object Name, Length | Format-Table -AutoSize
Write-Host ("样本目录：" + $OutDir)
