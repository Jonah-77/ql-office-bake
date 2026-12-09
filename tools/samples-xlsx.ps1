# Excel 样本（由 make-samples.ps1 以点源方式加载，共用 $OutDir 与命名空间变量）

function CellXml {
    param([string]$Ref, [string]$Inner)
    '<c r="' + $Ref + '">' + $Inner + '</c>'
}

function CNum {
    param([string]$Ref, [double]$Value)
    CellXml $Ref ('<v>' + $Value + '</v>')
}

function CStr {
    param([string]$Ref, [string]$Value)
    '<c r="' + $Ref + '" t="inlineStr"><is><t>' + $Value + '</t></is></c>'
}

function CForm {
    param([string]$Ref, [string]$Expr)
    '<c r="' + $Ref + '"><f>' + $Expr + '</f><v/></c>'
}

function CFormCached {
    param([string]$Ref, [string]$Expr, [double]$Value)
    '<c r="' + $Ref + '"><f>' + $Expr + '</f><v>' + $Value + '</v></c>'
}

function RowXml {
    param(
        [int]$Index,
        [Parameter(ValueFromRemainingArguments = $true)][string[]]$Cells
    )
    '<row r="' + $Index + '">' + ($Cells -join '') + '</row>'
}

function New-Xlsx {
    param([string]$Path, [array]$Sheets)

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

        $sheetEntries["xl/worksheets/sheet$index.xml"] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
            '<worksheet xmlns="' + $NS_S + '">' + $Sheets[$i].Xml + '</worksheet>'
    }

    $workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<workbook xmlns="' + $NS_S + '" xmlns:r="' + $NS_R + '"><sheets>' + ($sheetTags -join '') + '</sheets></workbook>'

    $workbookRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Relationships xmlns="' + $NS_PKG_REL + '">' + ($sheetRels -join '') + '</Relationships>'

    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        ($overrides -join '') + '</Types>'

    $rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<Relationships xmlns="' + $NS_PKG_REL + '">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

    $entries = @{
        '[Content_Types].xml'        = $contentTypes
        '_rels/.rels'                = $rootRels
        'xl/workbook.xml'            = $workbook
        'xl/_rels/workbook.xml.rels' = $workbookRels
    }
    foreach ($key in $sheetEntries.Keys) { $entries[$key] = $sheetEntries[$key] }

    New-ZipPackage -Path $Path -Entries $entries
}

# 20 基础公式（无缓存值）
$sheet20 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '项目') (CStr 'B1' '数量') (CStr 'C1' '单价') (CStr 'D1' '金额')) +
    (RowXml 2 (CStr 'A2' '帆布包') (CNum 'B2' 12) (CNum 'C2' 35.5) (CForm 'D2' 'B2*C2')) +
    (RowXml 3 (CStr 'A3' '棉T恤') (CNum 'B3' 8) (CNum 'C3' 22) (CForm 'D3' 'B3*C3')) +
    (RowXml 4 (CStr 'A4' '帽子') (CNum 'B4' 15) (CNum 'C4' 18.5) (CForm 'D4' 'B4*C4')) +
    (RowXml 5 (CStr 'A5' '合计') (CForm 'D5' 'SUM(D2:D4)')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '20-基础公式无缓存.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet20 })

# 21 三个工作表，不同函数分布
$sheet21a = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '第一季度') (CNum 'B1' 120)) +
    (RowXml 2 (CStr 'A2' '第二季度') (CNum 'B2' 98)) +
    (RowXml 3 (CStr 'A3' '合计') (CForm 'B3' 'SUM(B1:B2)')) +
    '</sheetData>'
$sheet21b = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '品名') (CStr 'B1' '备注')) +
    (RowXml 2 (CStr 'A2' '帆布包') (CForm 'B2' 'A2&amp;"-已核对"')) +
    (RowXml 3 (CStr 'A3' '帽子') (CForm 'B3' 'LEN(A3)')) +
    '</sheetData>'
$sheet21c = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '起始') (CForm 'B1' 'DATE(2026,12,9)')) +
    (RowXml 2 (CStr 'A2' '年') (CForm 'B2' 'YEAR(B1)')) +
    (RowXml 3 (CStr 'A3' '月') (CForm 'B3' 'MONTH(B1)')) +
    (RowXml 4 (CStr 'A4' '格式化为文本') (CForm 'B4' 'TEXT(B1,"yyyy年mm月dd日")')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '21-三个工作表.xlsx') -Sheets @(
    @{ Name = '汇总'; Xml = $sheet21a },
    @{ Name = '明细'; Xml = $sheet21b },
    @{ Name = '日期'; Xml = $sheet21c }
)

# 22 文本函数
$sheet22 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '帆布包') (CNum 'B1' 12)) +
    (RowXml 2 (CStr 'A2' '拼接') (CForm 'C2' 'A1&amp;"-"&amp;B1&amp;"件"')) +
    (RowXml 3 (CStr 'A3' '左两字') (CForm 'C3' 'LEFT(A1,2)')) +
    (RowXml 4 (CStr 'A4' '长度') (CForm 'C4' 'LEN(A1)')) +
    (RowXml 5 (CStr 'A5' '大写') (CForm 'C5' 'UPPER("abc")')) +
    (RowXml 6 (CStr 'A6' '保留两位') (CForm 'C6' 'TEXT(1234.5,"0.00")')) +
    (RowXml 7 (CStr 'A7' '去空格') (CForm 'C7' 'TRIM("  去掉空格  ")')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '22-文本函数.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet22 })

# 23 日期函数
$sheet23 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' 'DATE') (CForm 'B1' 'DATE(2026,12,9)')) +
    (RowXml 2 (CStr 'A2' '年') (CForm 'B2' 'YEAR(B1)')) +
    (RowXml 3 (CStr 'A3' '月') (CForm 'B3' 'MONTH(B1)')) +
    (RowXml 4 (CStr 'A4' '日') (CForm 'B4' 'DAY(B1)')) +
    (RowXml 5 (CStr 'A5' '三个月后') (CForm 'B5' 'EDATE(B1,3)')) +
    (RowXml 6 (CStr 'A6' '加30天') (CForm 'B6' 'B1+30')) +
    (RowXml 7 (CStr 'A7' '格式化为文本') (CForm 'B7' 'TEXT(B1,"yyyy-mm-dd")')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '23-日期函数.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet23 })

# 24 查找与条件统计
$sheet24 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '品名') (CStr 'B1' '单价')) +
    (RowXml 2 (CStr 'A2' '帆布包') (CNum 'B2' 35.5)) +
    (RowXml 3 (CStr 'A3' '棉T恤') (CNum 'B3' 22)) +
    (RowXml 4 (CStr 'A4' '帽子') (CNum 'B4' 18.5)) +
    (RowXml 5 (CStr 'A5' 'VLOOKUP 帽子') (CForm 'C5' 'VLOOKUP("帽子",A2:B4,2,FALSE)')) +
    (RowXml 6 (CStr 'A6' 'INDEX+MATCH 棉T恤') (CForm 'C6' 'INDEX(B2:B4,MATCH("棉T恤",A2:A4,0))')) +
    (RowXml 7 (CStr 'A7' 'IFERROR 未找到') (CForm 'C7' 'IFERROR(VLOOKUP("不存在",A2:B4,2,FALSE),"未找到")')) +
    (RowXml 8 (CStr 'A8' 'SUMIF 帽子') (CForm 'C8' 'SUMIF(A2:A4,"帽子",B2:B4)')) +
    (RowXml 9 (CStr 'A9' 'COUNTIF 大于20') (CForm 'C9' 'COUNTIF(B2:B4,"&gt;20")')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '24-查找与条件统计.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet24 })

# 25 布尔与错误值
$sheet25 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '数量') (CNum 'B1' 12)) +
    (RowXml 2 (CStr 'A2' 'IF') (CForm 'C2' 'IF(B1&gt;10,"多","少")')) +
    (RowXml 3 (CStr 'A3' 'ISNUMBER') (CForm 'C3' 'ISNUMBER(B1)')) +
    (RowXml 4 (CStr 'A4' 'AND') (CForm 'C4' 'AND(B1&gt;10,B1&lt;20)')) +
    (RowXml 5 (CStr 'A5' '1/0 应为错误') (CForm 'C5' '1/0')) +
    (RowXml 6 (CStr 'A6' 'IFERROR 捕获') (CForm 'C6' 'IFERROR(1/0,"已捕获")')) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '25-布尔与错误.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet25 })

# 26 已有缓存值（对照组，插件不该接管）
$sheet26 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '项目') (CStr 'B1' '数量')) +
    (RowXml 2 (CStr 'A2' '帆布包') (CNum 'B2' 12)) +
    (RowXml 3 (CStr 'A3' '合计') (CFormCached 'B3' 'SUM(B2:B2)' 12)) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '26-已有缓存-对照.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet26 })

# 27 合并单元格（mergeCells 必须在 sheetData 之后）
$sheet27 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '合并标题：装箱明细')) +
    (RowXml 2 (CStr 'A2' '品名') (CStr 'B2' '数量') (CStr 'C2' '单价') (CStr 'D2' '金额')) +
    (RowXml 3 (CStr 'A3' '帆布包') (CNum 'B3' 20) (CNum 'C3' 30) (CForm 'D3' 'B3*C3')) +
    (RowXml 4 (CStr 'A4' '合计') (CForm 'D4' 'SUM(D3:D3)')) +
    '</sheetData><mergeCells count="1"><mergeCell ref="A1:D1"/></mergeCells>'
New-Xlsx -Path (Join-Path $OutDir '27-合并单元格.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet27 })

# 28 三百行大表
$rows = New-Object Text.StringBuilder
[void]$rows.Append((RowXml 1 (CStr 'A1' '序号') (CStr 'B1' '数量') (CStr 'C1' '单价') (CStr 'D1' '金额')))
for ($i = 2; $i -le 301; $i++) {
    [void]$rows.Append((RowXml $i (CNum "A$i" $i) (CNum "B$i" ($i % 17 + 1)) (CNum "C$i" 12.5) (CForm "D$i" "B$i*C$i")))
}
[void]$rows.Append((RowXml 302 (CStr 'A302' '合计') (CForm 'D302' 'SUM(D2:D301)')))
New-Xlsx -Path (Join-Path $OutDir '28-三百行大表.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = '<sheetData>' + $rows.ToString() + '</sheetData>' })

# 29 无公式对照组
$sheet29 = '<sheetData>' +
    (RowXml 1 (CStr 'A1' '没有公式，插件不该介入')) +
    (RowXml 2 (CNum 'A2' 42)) +
    '</sheetData>'
New-Xlsx -Path (Join-Path $OutDir '29-无公式-对照.xlsx') -Sheets @(@{ Name = 'Sheet1'; Xml = $sheet29 })
