# 把 QuickLook 预览的结果和"用 Word/Excel 正式打开"的结果做自动对比。
#
#   .\tools\verify-samples.ps1 [-Dir <样本目录>] [-Exe <qlbake.exe>]
#
# Word 侧：用 COM 打开原始文档与烘焙后的文档，比较每个图片的旋转、显示尺寸与中心位置。
# Excel 侧：用 Excel COM 取公式的真实计算结果，与插件写回的缓存值逐格比对。
#
# 需要本机装有 Word/Excel（WPS 也可以，但需要把 ProgID 换掉）。

param(
    [string]$Dir = (Join-Path ([Environment]::GetFolderPath('Desktop')) 'QuickLook预览测试'),
    [string]$Exe = '',
    [string]$Work = (Join-Path $env:TEMP 'qlbake-verify')
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

# Default to the release build next to this checkout; cargo puts it elsewhere
# when CARGO_TARGET_DIR is set, so ask cargo where its target directory is.
if (-not $Exe) {
    $Exe = Join-Path (Split-Path -Parent $PSScriptRoot) 'target\release\qlbake.exe'
    if (-not (Test-Path -LiteralPath $Exe)) {
        $metadata = & cargo metadata --format-version 1 --no-deps 2>$null | ConvertFrom-Json
        if ($metadata) { $Exe = Join-Path $metadata.target_directory 'release\qlbake.exe' }
    }
}

if (-not (Test-Path -LiteralPath $Exe)) { throw "找不到 qlbake.exe：$Exe" }
if (-not (Test-Path -LiteralPath $Dir)) { throw "找不到样本目录：$Dir" }
if (-not (Test-Path -LiteralPath $Work)) { New-Item -ItemType Directory -Force -Path $Work | Out-Null }

function Invoke-Qlbake {
    param([string[]]$Arguments)

    $output = & $Exe @Arguments 2>&1
    [pscustomobject]@{ Code = $LASTEXITCODE; Output = ($output -join "`n") }
}

function Get-DocxGeometry {
    param($Word, [string]$Path)

    $document = $Word.Documents.Open($Path, $false, $true)
    try {
        $items = @()
        foreach ($shape in $document.Shapes) {
            $items += [pscustomobject]@{
                Kind = 'anchor'
                Name = [string]$shape.Name
                Rotation = [double]$shape.Rotation
                Width = [double]$shape.Width
                Height = [double]$shape.Height
                Left = [double]$shape.Left
                Top = [double]$shape.Top
            }
        }
        foreach ($shape in $document.InlineShapes) {
            $items += [pscustomobject]@{
                Kind = 'inline'
                Name = [string]$shape.Range.Start
                Rotation = $null
                Width = [double]$shape.Width
                Height = [double]$shape.Height
                Left = $null
                Top = $null
            }
        }
        foreach ($shape in $document.Sections.Item(1).Headers.Item(1).Shapes) {
            $items += [pscustomobject]@{
                Kind = 'header'
                Name = [string]$shape.Name
                Rotation = [double]$shape.Rotation
                Width = [double]$shape.Width
                Height = [double]$shape.Height
                Left = [double]$shape.Left
                Top = [double]$shape.Top
            }
        }
        return $items
    }
    finally { $document.Close($false) }
}

function Compare-Docx {
    param($Word, [string]$Path, [string]$Name)

    $source = Join-Path $Work ($Name + '.src.docx')
    $baked = Join-Path $Work ($Name + '.baked.docx')
    Copy-Item -LiteralPath $Path -Destination $source -Force
    if (Test-Path -LiteralPath $baked) { Remove-Item -LiteralPath $baked -Force }

    $before = Get-DocxGeometry -Word $Word -Path $source
    $run = Invoke-Qlbake @('rotation', $source, $baked)

    if ($run.Code -eq 1) {
        return [pscustomobject]@{ Name = $Name; Kind = 'docx'; Result = 'INFO'; Detail = '未改（按设计跳过或无需处理）' }
    }
    if ($run.Code -ne 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'docx'; Result = 'FAIL'; Detail = 'qlbake 出错：' + ($run.Output -replace "`n", ' ') }
    }

    $after = Get-DocxGeometry -Word $Word -Path $baked
    if ($before.Count -ne $after.Count) {
        return [pscustomobject]@{ Name = $Name; Kind = 'docx'; Result = 'FAIL'; Detail = "图片数量变了：$($before.Count) -> $($after.Count)" }
    }

    $problems = @()
    for ($i = 0; $i -lt $before.Count; $i++) {
        $b = $before[$i]; $a = $after[$i]

        if ($b.Kind -eq 'inline') {
            # Word 的 InlineShape 不暴露旋转角，内联图只比较"尺寸是原样还是被转了 90 度"。
            $sameSize = ([math]::Abs($a.Width - $b.Width) -le 1.5 -and [math]::Abs($a.Height - $b.Height) -le 1.5)
            $rotatedSize = ([math]::Abs($a.Width - $b.Height) -le 1.5 -and [math]::Abs($a.Height - $b.Width) -le 1.5)
            if (-not ($sameSize -or $rotatedSize)) {
                $problems += ("#{0} inline 尺寸 {1:N1}x{2:N1} 与原始 {3:N1}x{4:N1} 不匹配" -f $i, $a.Width, $a.Height, $b.Width, $b.Height)
            }
            continue
        }

        $swapped = ($b.Rotation -eq 90 -or $b.Rotation -eq 270)
        $expectWidth = if ($swapped) { $b.Height } else { $b.Width }
        $expectHeight = if ($swapped) { $b.Width } else { $b.Height }

        if ([math]::Abs($a.Width - $expectWidth) -gt 1.5) {
            $problems += ("#{0} {1} 宽 {2:N1} != 期望 {3:N1}" -f $i, $b.Kind, $a.Width, $expectWidth)
        }
        if ([math]::Abs($a.Height - $expectHeight) -gt 1.5) {
            $problems += ("#{0} {1} 高 {2:N1} != 期望 {3:N1}" -f $i, $b.Kind, $a.Height, $expectHeight)
        }
        if ($null -ne $a.Rotation -and $a.Rotation -ne 0) {
            $problems += ("#{0} {1} 旋转未清除：{2}" -f $i, $b.Kind, $a.Rotation)
        }
        $dx = [math]::Abs(($a.Left + $a.Width / 2) - ($b.Left + $b.Width / 2))
        $dy = [math]::Abs(($a.Top + $a.Height / 2) - ($b.Top + $b.Height / 2))
        if ($dx -gt 1.5 -or $dy -gt 1.5) {
            $problems += ("#{0} {1} 中心偏移 {2:N1}/{3:N1}pt" -f $i, $b.Kind, $dx, $dy)
        }
    }

    if ($problems.Count -eq 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'docx'; Result = 'PASS'; Detail = ("{0} 个图片，几何一致" -f $before.Count) }
    }
    return [pscustomobject]@{ Name = $Name; Kind = 'docx'; Result = 'FAIL'; Detail = ($problems -join '；') }
}

function Get-SheetCellValues {
    param([string]$Path, [hashtable]$Wanted)

    # Wanted: 部件名 -> 单元格引用数组
    $values = @{}
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        foreach ($part in $Wanted.Keys) {
            $entry = $zip.GetEntry($part)
            if ($null -eq $entry) { continue }
            $reader = New-Object IO.StreamReader($entry.Open())
            try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
            foreach ($ref in $Wanted[$part]) {
                $pattern = '<c r="' + [regex]::Escape($ref) + '"[^>]*>(?:(?!</c>).)*?<v[^>]*>(.*?)</v>'
                $match = [regex]::Match($xml, $pattern, [Text.RegularExpressions.RegexOptions]::Singleline)
                $values[$ref] = if ($match.Success) { $match.Groups[1].Value } else { $null }
            }
        }
    }
    finally { $zip.Dispose() }
    return $values
}

function Compare-Xlsx {
    param($Excel, [string]$Path, [string]$Name)

    $scan = Invoke-Qlbake @('scan', $Path)
    if ($scan.Code -ne 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'FAIL'; Detail = 'scan 出错：' + $scan.Output }
    }
    $scanData = $scan.Output | ConvertFrom-Json
    $total = 0
    foreach ($sheet in $scanData.sheets) { $total += $sheet.cells.Count }
    if ($total -eq 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'INFO'; Detail = '没有需要补值的公式单元格' }
    }

    # 真实计算结果
    $truth = @{}
    $textTruth = @{}
    $workbook = $Excel.Workbooks.Open($Path, 0, $true)
    try {
        foreach ($sheet in $scanData.sheets) {
            $worksheet = $workbook.Worksheets.Item($sheet.sheet)
            foreach ($ref in $sheet.cells) {
                $truth["$($sheet.sheet)!$ref"] = $worksheet.Range($ref).Value2
                $textTruth["$($sheet.sheet)!$ref"] = [string]$worksheet.Range($ref).Text
            }
        }
    }
    finally { $workbook.Close($false) }

    # 插件求值
    $valuesJson = Join-Path $Work ($Name + '.values.json')
    $computed = & pwsh -NoProfile -File (Join-Path $PSScriptRoot 'compute-values.ps1') $Path
    if ($LASTEXITCODE -ne 0 -or -not $computed) {
        return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'FAIL'; Detail = 'XlsIO 求值失败' }
    }
    Set-Content -LiteralPath $valuesJson -Value $computed -Encoding utf8NoBOM
    $computedData = $computed | ConvertFrom-Json

    # 写回并回读
    $baked = Join-Path $Work ($Name + '.baked.xlsx')
    if (Test-Path -LiteralPath $baked) { Remove-Item -LiteralPath $baked -Force }
    $run = Invoke-Qlbake @('formula', $Path, $baked, $valuesJson)
    if ($run.Code -ne 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'FAIL'; Detail = '写回失败：' + ($run.Output -replace "`n", ' ') }
    }

    $wanted = @{}
    foreach ($sheet in $scanData.sheets) { $wanted[$sheet.part] = @($sheet.cells) }
    # 回读时按部件取，键会重名，这里按 sheet 顺序逐表读
    $problems = @()
    foreach ($sheet in $scanData.sheets) {
        $cached = Get-SheetCellValues -Path $baked -Wanted @{ $sheet.part = @($sheet.cells) }
        foreach ($ref in $sheet.cells) {
            $key = "$($sheet.sheet)!$ref"
            $expected = $truth[$key]
            $raw = $cached[$ref]
            if ($null -eq $raw -or $raw -eq '') {
                $problems += "$key 预览为空（Excel=$expected）"
                continue
            }
            $node = $computedData.($sheet.sheet).($ref)
            if ($node.k -eq 'n') {
                $actual = [double]$raw
                if ($expected -is [double] -or $expected -is [int]) {
                    if ([math]::Abs($actual - [double]$expected) -gt [math]::Max(1e-9, [math]::Abs([double]$expected) * 1e-9)) {
                        $problems += ("{0} 预览={1} Excel={2}" -f $key, $actual, $expected)
                    }
                }
                else {
                    $problems += ("{0} 预览是数值 {1}，Excel 是 {2}" -f $key, $actual, $expected)
                }
            }
            elseif ($node.k -eq 'str') {
                if ([string]$expected -ne [string]$node.v) { $problems += ("{0} 预览='{1}' Excel='{2}'" -f $key, $node.v, $expected) }
            }
            elseif ($node.k -eq 'b') {
                $truthBool = [bool]$expected
                if ($truthBool -ne [bool]$node.v) { $problems += ("{0} 预览={1} Excel={2}" -f $key, $node.v, $expected) }
            }
            elseif ($node.k -eq 'e') {
                # 错误值比显示文本（Excel 里 #DIV/0! 之类）
                if ([string]$raw -ne [string]$textTruth[$key]) {
                    $problems += ("{0} 预览='{1}' Excel='{2}'" -f $key, $raw, $textTruth[$key])
                }
            }
            else {
                $problems += ("{0} 预览类型未知：{1}" -f $key, $node.k)
            }
        }
    }

    if ($problems.Count -eq 0) {
        return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'PASS'; Detail = ("{0} 个公式单元格与 Excel 一致" -f $total) }
    }
    return [pscustomobject]@{ Name = $Name; Kind = 'xlsx'; Result = 'FAIL'; Detail = ($problems -join '；') }
}

$word = $null
$excel = $null
$results = @()
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($file in (Get-ChildItem -LiteralPath $Dir -Filter *.docx | Sort-Object Name)) {
        $results += Compare-Docx -Word $word -Path $file.FullName -Name $file.BaseName
        Write-Host ("[{0}] {1} - {2}" -f $results[-1].Result, $file.Name, $results[-1].Detail)
    }
    $word.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
    $word = $null

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    foreach ($file in (Get-ChildItem -LiteralPath $Dir -Filter *.xlsx | Sort-Object Name)) {
        $results += Compare-Xlsx -Excel $excel -Path $file.FullName -Name $file.BaseName
        Write-Host ("[{0}] {1} - {2}" -f $results[-1].Result, $file.Name, $results[-1].Detail)
    }
}
finally {
    if ($excel) { $excel.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) }
    if ($word) { $word.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
    [GC]::Collect()
}

$failed = @($results | Where-Object { $_.Result -eq 'FAIL' })
Write-Host ''
Write-Host ("PASS {0} / FAIL {1} / INFO {2}" -f @($results | Where-Object Result -eq 'PASS').Count, $failed.Count, @($results | Where-Object Result -eq 'INFO').Count)
if ($failed.Count -gt 0) {
    Write-Host '失败明细：'
    $failed | ForEach-Object { Write-Host ("  {0}：{1}" -f $_.Name, $_.Detail) }
    exit 1
}
