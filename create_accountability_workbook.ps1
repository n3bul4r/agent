$ErrorActionPreference = 'Stop'

function Escape-Xml {
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    return [System.Security.SecurityElement]::Escape($Text)
}

function New-InlineCell {
    param(
        [string]$Ref,
        [string]$Text,
        [int]$Style = 0
    )
    $escaped = Escape-Xml $Text
    return "<c r=`"$Ref`" t=`"inlineStr`" s=`"$Style`"><is><t xml:space=`"preserve`">$escaped</t></is></c>"
}

function New-NumberCell {
    param(
        [string]$Ref,
        [string]$Value,
        [int]$Style = 0
    )
    return "<c r=`"$Ref`" s=`"$Style`"><v>$Value</v></c>"
}

function New-FormulaCell {
    param(
        [string]$Ref,
        [string]$Formula,
        [int]$Style = 0,
        [string]$Value = '0'
    )
    return "<c r=`"$Ref`" s=`"$Style`"><f>$Formula</f><v>$Value</v></c>"
}

function Excel-SerialDate {
    param([datetime]$Date)
    return [int]([math]::Round(($Date - [datetime]'1899-12-30').TotalDays, 0))
}

function New-RowXml {
    param(
        [int]$RowNumber,
        [string[]]$Cells
    )
    return "<row r=`"$RowNumber`">" + ($Cells -join '') + "</row>"
}

function Write-Utf8File {
    param(
        [string]$Path,
        [string]$Content
    )
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $utf8)
}

$outputPath = Join-Path $PSScriptRoot 'Omega_Accountability_Budget.xlsx'
$tempRoot = Join-Path $PSScriptRoot 'tmp_accountability_xlsx'
$packageRoot = Join-Path $tempRoot 'package'

if (Test-Path $tempRoot) {
    Remove-Item $tempRoot -Recurse -Force
}
if (Test-Path $outputPath) {
    Remove-Item $outputPath -Force
}

New-Item -ItemType Directory -Path $packageRoot | Out-Null
New-Item -ItemType Directory -Path (Join-Path $packageRoot '_rels') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $packageRoot 'docProps') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $packageRoot 'xl') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $packageRoot 'xl\_rels') | Out-Null
New-Item -ItemType Directory -Path (Join-Path $packageRoot 'xl\worksheets') | Out-Null

$today = Get-Date
$monthStart = Get-Date -Year $today.Year -Month $today.Month -Day 1
$created = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")

$stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="mmm yyyy"/>
    <numFmt numFmtId="165" formatCode="$$#,##0.00"/>
  </numFmts>
  <fonts count="2">
    <font>
      <sz val="11"/>
      <name val="Calibri"/>
      <family val="2"/>
    </font>
    <font>
      <b/>
      <sz val="11"/>
      <name val="Calibri"/>
      <family val="2"/>
    </font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill>
      <patternFill patternType="solid">
        <fgColor rgb="FFD9EAF7"/>
        <bgColor indexed="64"/>
      </patternFill>
    </fill>
  </fills>
  <borders count="2">
    <border>
      <left/><right/><top/><bottom/><diagonal/>
    </border>
    <border>
      <left style="thin"><color auto="1"/></left>
      <right style="thin"><color auto="1"/></right>
      <top style="thin"><color auto="1"/></top>
      <bottom style="thin"><color auto="1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">
      <alignment horizontal="center" vertical="center"/>
    </xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
</styleSheet>
"@

$setupRows = @()
$setupRows += New-RowXml 1 @(
    (New-InlineCell 'A1' 'Omega Dubai Accountability Setup' 4)
)
$setupRows += New-RowXml 3 @(
    (New-InlineCell 'A3' 'Input' 1),
    (New-InlineCell 'B3' 'Value' 1),
    (New-InlineCell 'C3' 'Notes' 1)
)
$setupRows += New-RowXml 4 @(
    (New-InlineCell 'A4' 'Base salary (monthly)' 5),
    (New-NumberCell 'B4' '11000' 2),
    (New-InlineCell 'C4' 'Current fixed salary before incentives.' 7)
)
$setupRows += New-RowXml 5 @(
    (New-InlineCell 'A5' 'Rent payment (every 2 months)' 5),
    (New-NumberCell 'B5' '10416' 2),
    (New-InlineCell 'C5' 'Prefilled into the tracker every second month.' 7)
)
$setupRows += New-RowXml 6 @(
    (New-InlineCell 'A6' 'Side expenses low estimate' 5),
    (New-NumberCell 'B6' '2500' 2),
    (New-InlineCell 'C6' 'Lower end of your usual personal expenses.' 7)
)
$setupRows += New-RowXml 7 @(
    (New-InlineCell 'A7' 'Side expenses high estimate' 5),
    (New-NumberCell 'B7' '2800' 2),
    (New-InlineCell 'C7' 'Upper end of your usual personal expenses.' 7)
)
$setupRows += New-RowXml 8 @(
    (New-InlineCell 'A8' 'Default monthly side expenses' 5),
    (New-FormulaCell 'B8' 'AVERAGE(B6:B7)' 2 '2650'),
    (New-InlineCell 'C8' 'Tracker uses this as the default each month. Overwrite any month if needed.' 7)
)
$setupRows += New-RowXml 9 @(
    (New-InlineCell 'A9' 'Rent cycle in months' 5),
    (New-NumberCell 'B9' '2' 7),
    (New-InlineCell 'C9' 'Keep as 2 unless your payment cycle changes.' 7)
)
$setupRows += New-RowXml 10 @(
    (New-InlineCell 'A10' 'First tracker month is a rent month' 5),
    (New-NumberCell 'B10' '1' 7),
    (New-InlineCell 'C10' '1 = yes, so the first row in Tracker starts with rent due. Change if needed.' 7)
)
$setupRows += New-RowXml 11 @(
    (New-InlineCell 'A11' 'Monthly savings goal' 5),
    (New-NumberCell 'B11' '3000' 2),
    (New-InlineCell 'C11' 'Editable target for the Goal Tracker on the Summary sheet.' 7)
)
$setupRows += New-RowXml 12 @(
    (New-InlineCell 'A12' 'Annual savings goal' 5),
    (New-FormulaCell 'B12' 'B11*12' 2 '36000'),
    (New-InlineCell 'C12' 'Auto-calculated from the monthly goal.' 7)
)

$setupSheetXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:C12"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="32" customWidth="1"/>
    <col min="2" max="2" width="16" customWidth="1"/>
    <col min="3" max="3" width="62" customWidth="1"/>
  </cols>
  <sheetData>
    $($setupRows -join "`n    ")
  </sheetData>
</worksheet>
"@

$trackerRows = @()
$trackerRows += New-RowXml 1 @(
    (New-InlineCell 'A1' 'Monthly Accountability Tracker' 4)
)
$trackerRows += New-RowXml 2 @(
    (New-InlineCell 'A2' 'Fill in incentives, extra expenses, and actual savings each month. The rest updates automatically.' 7)
)
$trackerRows += New-RowXml 4 @(
    (New-InlineCell 'A4' 'Month' 1),
    (New-InlineCell 'B4' 'Base Salary' 1),
    (New-InlineCell 'C4' 'Incentives' 1),
    (New-InlineCell 'D4' 'Other Income' 1),
    (New-InlineCell 'E4' 'Total Income' 1),
    (New-InlineCell 'F4' 'Rent' 1),
    (New-InlineCell 'G4' 'Side Expenses' 1),
    (New-InlineCell 'H4' 'Extra Expenses' 1),
    (New-InlineCell 'I4' 'Total Expenses' 1),
    (New-InlineCell 'J4' 'Net Cash Flow' 1),
    (New-InlineCell 'K4' 'Actual Savings' 1),
    (New-InlineCell 'L4' 'Buffer Left' 1),
    (New-InlineCell 'M4' 'Notes' 1)
)

for ($i = 0; $i -lt 24; $i++) {
    $row = 5 + $i
    $date = $monthStart.AddMonths($i)
    $serial = Excel-SerialDate $date
    $rowOffset = $row - 5
    $trackerRows += New-RowXml $row @(
        (New-NumberCell "A$row" "$serial" 3),
        (New-FormulaCell "B$row" 'Setup!$B$4' 2 '11000'),
        (New-NumberCell "C$row" '0' 2),
        (New-NumberCell "D$row" '0' 2),
        (New-FormulaCell "E$row" "SUM(B$row:D$row)" 2 '11000'),
        (New-FormulaCell "F$row" "IF(MOD(ROW()-5-Setup!`$B`$10+1,Setup!`$B`$9)=0,Setup!`$B`$5,0)" 2 $(if ($rowOffset % 2 -eq 0) { '10416' } else { '0' })),
        (New-FormulaCell "G$row" 'Setup!$B$8' 2 '2650'),
        (New-NumberCell "H$row" '0' 2),
        (New-FormulaCell "I$row" "SUM(F$row:H$row)" 2 $(if ($rowOffset % 2 -eq 0) { '13066' } else { '2650' })),
        (New-FormulaCell "J$row" "E$row-I$row" 2 $(if ($rowOffset % 2 -eq 0) { '-2066' } else { '8350' })),
        (New-NumberCell "K$row" '0' 2),
        (New-FormulaCell "L$row" "J$row-K$row" 2 $(if ($rowOffset % 2 -eq 0) { '-2066' } else { '8350' })),
        (New-InlineCell "M$row" '' 7)
    )
}

$trackerSheetXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:M28"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="14" customWidth="1"/>
    <col min="2" max="12" width="14" customWidth="1"/>
    <col min="13" max="13" width="28" customWidth="1"/>
  </cols>
  <sheetData>
    $($trackerRows -join "`n    ")
  </sheetData>
</worksheet>
"@

$summaryRows = @()
$summaryRows += New-RowXml 1 @(
    (New-InlineCell 'A1' 'Financial Summary' 4)
)
$summaryRows += New-RowXml 3 @(
    (New-InlineCell 'A3' 'Metric' 1),
    (New-InlineCell 'B3' 'Value' 1)
)
$summaryRows += New-RowXml 4 @(
    (New-InlineCell 'A4' 'Total income (24 months)' 5),
    (New-FormulaCell 'B4' 'SUM(Tracker!E5:E28)' 2 '0')
)
$summaryRows += New-RowXml 5 @(
    (New-InlineCell 'A5' 'Total expenses (24 months)' 5),
    (New-FormulaCell 'B5' 'SUM(Tracker!I5:I28)' 2 '0')
)
$summaryRows += New-RowXml 6 @(
    (New-InlineCell 'A6' 'Net cash flow (24 months)' 5),
    (New-FormulaCell 'B6' 'SUM(Tracker!J5:J28)' 2 '0')
)
$summaryRows += New-RowXml 7 @(
    (New-InlineCell 'A7' 'Actual savings total' 5),
    (New-FormulaCell 'B7' 'SUM(Tracker!K5:K28)' 2 '0')
)
$summaryRows += New-RowXml 8 @(
    (New-InlineCell 'A8' 'Buffer left total' 5),
    (New-FormulaCell 'B8' 'SUM(Tracker!L5:L28)' 2 '0')
)
$summaryRows += New-RowXml 9 @(
    (New-InlineCell 'A9' 'Average monthly expenses' 5),
    (New-FormulaCell 'B9' 'AVERAGE(Tracker!I5:I28)' 2 '0')
)
$summaryRows += New-RowXml 10 @(
    (New-InlineCell 'A10' 'Savings rate' 5),
    (New-FormulaCell 'B10' 'IF(B4=0,0,B7/B4)' 6 '0')
)
$summaryRows += New-RowXml 12 @(
    (New-InlineCell 'A12' 'Goal Tracker' 1),
    (New-InlineCell 'B12' 'Value' 1)
)
$summaryRows += New-RowXml 13 @(
    (New-InlineCell 'A13' 'Monthly savings goal' 5),
    (New-FormulaCell 'B13' 'Setup!B11' 2 '3000')
)
$summaryRows += New-RowXml 14 @(
    (New-InlineCell 'A14' 'Annual savings goal' 5),
    (New-FormulaCell 'B14' 'Setup!B12' 2 '36000')
)
$summaryRows += New-RowXml 15 @(
    (New-InlineCell 'A15' 'Average actual savings per month' 5),
    (New-FormulaCell 'B15' 'AVERAGE(Tracker!K5:K28)' 2 '0')
)
$summaryRows += New-RowXml 16 @(
    (New-InlineCell 'A16' 'Savings goal gap' 5),
    (New-FormulaCell 'B16' 'B14-B7' 2 '0')
)
$summaryRows += New-RowXml 18 @(
    (New-InlineCell 'A18' 'How to use it' 1)
)
$summaryRows += New-RowXml 19 @(
    (New-InlineCell 'A19' 'Update incentives, extra expenses, and actual savings monthly. Adjust the Setup sheet if rent timing or regular expenses change.' 7)
)

$summarySheetXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:B19"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="15"/>
  <cols>
    <col min="1" max="1" width="32" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
  </cols>
  <sheetData>
    $($summaryRows -join "`n    ")
  </sheetData>
</worksheet>
"@

$instructionsRows = @()
$instructionsRows += New-RowXml 1 @(
    (New-InlineCell 'A1' 'How To Use This Workbook' 4)
)
$instructionsRows += New-RowXml 3 @(
    (New-InlineCell 'A3' '1. Review the Setup sheet and change the assumptions if your salary, rent timing, or expense baseline changes.' 7)
)
$instructionsRows += New-RowXml 4 @(
    (New-InlineCell 'A4' '2. On the Tracker sheet, update Incentives, Other Income, Extra Expenses, and Actual Savings each month.' 7)
)
$instructionsRows += New-RowXml 5 @(
    (New-InlineCell 'A5' '3. Use Notes to tag travel, big purchases, bonuses, or anything you want to remember later.' 7)
)
$instructionsRows += New-RowXml 6 @(
    (New-InlineCell 'A6' '4. The Summary sheet gives you your income, spending, savings, and remaining buffer at a glance.' 7)
)
$instructionsRows += New-RowXml 7 @(
    (New-InlineCell 'A7' '5. If you want, we can add incentive logic, charts, AED conversion, or debt / investment tracking next.' 7)
)

$instructionsSheetXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <dimension ref="A1:A7"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="18"/>
  <cols>
    <col min="1" max="1" width="110" customWidth="1"/>
  </cols>
  <sheetData>
    $($instructionsRows -join "`n    ")
  </sheetData>
</worksheet>
"@

$workbookXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <fileVersion appName="xl"/>
  <workbookPr defaultThemeVersion="166925"/>
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000"/>
  </bookViews>
  <sheets>
    <sheet name="Instructions" sheetId="1" r:id="rId1"/>
    <sheet name="Setup" sheetId="2" r:id="rId2"/>
    <sheet name="Tracker" sheetId="3" r:id="rId3"/>
    <sheet name="Summary" sheetId="4" r:id="rId4"/>
  </sheets>
</workbook>
"@

$workbookRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"@

$rootRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@

$contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>
"@

$coreXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:creator>Codex</dc:creator>
  <cp:lastModifiedBy>Codex</cp:lastModifiedBy>
  <dcterms:created xsi:type="dcterms:W3CDTF">$created</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">$created</dcterms:modified>
</cp:coreProperties>
"@

$appXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Microsoft Excel</Application>
</Properties>
"@

Write-Utf8File -Path (Join-Path $packageRoot '[Content_Types].xml') -Content $contentTypesXml
Write-Utf8File -Path (Join-Path $packageRoot '_rels\.rels') -Content $rootRelsXml
Write-Utf8File -Path (Join-Path $packageRoot 'docProps\core.xml') -Content $coreXml
Write-Utf8File -Path (Join-Path $packageRoot 'docProps\app.xml') -Content $appXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\workbook.xml') -Content $workbookXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\styles.xml') -Content $stylesXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\_rels\workbook.xml.rels') -Content $workbookRelsXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\worksheets\sheet1.xml') -Content $instructionsSheetXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\worksheets\sheet2.xml') -Content $setupSheetXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\worksheets\sheet3.xml') -Content $trackerSheetXml
Write-Utf8File -Path (Join-Path $packageRoot 'xl\worksheets\sheet4.xml') -Content $summarySheetXml

Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($packageRoot, $outputPath)

Remove-Item $tempRoot -Recurse -Force

Write-Output "Created: $outputPath"
