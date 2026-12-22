$ErrorActionPreference = "Stop"

$outDir = "C:\Users\prave.LENOVO\.gemini\antigravity\scratch\employee-task-tracker"
$outFile = Join-Path $outDir "Employee_Task_Tracker_Dashboard.xlsx"
$stageDir = Join-Path $outDir "_xlsx_stage"

if (Test-Path $stageDir) { Remove-Item -Recurse -Force $stageDir }
if (Test-Path $outFile) { Remove-Item -Force $outFile }

New-Item -ItemType Directory -Force -Path $stageDir | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "xl\_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "xl\worksheets\_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "xl\drawings\_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $stageDir "xl\charts") | Out-Null

function Write-Utf8NoBom($path, $content) {
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($path, $content, $utf8NoBom)
}

function Esc-Xml([string]$s) {
    if ($null -eq $s) { return "" }
    return $s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

function Col-Letter([int]$colIdx) {
    $name = ""
    $c = $colIdx
    while ($c -gt 0) {
        $rem = ($c - 1) % 26
        $name = [char](65 + $rem) + $name
        $c = [math]::Floor(($c - 1) / 26)
    }
    return $name
}

function Excel-Date([string]$dateStr) {
    $dt = [datetime]::ParseExact($dateStr, "yyyy-MM-dd", $null)
    $epoch = [datetime]::ParseExact("1899-12-30", "yyyy-MM-dd", $null)
    return [int](($dt - $epoch).TotalDays)
}

function Cell-Str([string]$ref, [string]$val, [int]$style = 0) {
    $esc = Esc-Xml $val
    return "<c r=`"$ref`" t=`"inlineStr`" s=`"$style`"><is><t>$esc</t></is></c>"
}

function Cell-Num([string]$ref, $val, [int]$style = 0) {
    return "<c r=`"$ref`" s=`"$style`"><v>$val</v></c>"
}

function Cell-Formula([string]$ref, [string]$formula, [int]$style = 0) {
    $esc = Esc-Xml $formula
    return "<c r=`"$ref`" s=`"$style`"><f>$esc</f></c>"
}

function Cell-Empty([string]$ref, [int]$style = 0) {
    return "<c r=`"$ref`" s=`"$style`"/>"
}

# 1. [Content_Types].xml
$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
  <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/xl/charts/chart3.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
</Types>
'@
Write-Utf8NoBom (Join-Path $stageDir "[Content_Types].xml") $contentTypes

# 2. _rels/.rels
$rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
Write-Utf8NoBom (Join-Path $stageDir "_rels\.rels") $rootRels

# 3. xl/workbook.xml
$workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <bookViews>
    <workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14000" activeTab="0"/>
  </bookViews>
  <sheets>
    <sheet name="Dashboard" sheetId="1" r:id="rId1"/>
    <sheet name="Task Tracker" sheetId="2" r:id="rId2"/>
    <sheet name="Team &amp; Settings" sheetId="3" r:id="rId3"/>
  </sheets>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\workbook.xml") $workbookXml

# 4. xl/_rels/workbook.xml.rels
$workbookRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\_rels\workbook.xml.rels") $workbookRels

# 5. xl/styles.xml
# Style Index Reference:
# 0: Default (Calibri 10, #1E293B)
# 1: Banner Title (Calibri 18 Bold, White on #1E293B)
# 2: Banner Subtitle (Calibri 10 Italic, #CBD5E1 on #1E293B)
# 3: Section Header (Calibri 11 Bold, #1E293B on #E2E8F0, bottom border)
# 4: Table Header (Calibri 10 Bold, White on #334155, centered)
# 5: Table Header Left (Calibri 10 Bold, White on #334155, left)
# 6: KPI Label (Calibri 9 Bold, #64748B on #F8FAFC, centered)
# 7: KPI Value Int (Calibri 20 Bold, #0F172A on #F8FAFC, centered, #,##0)
# 8: KPI Value Green (Calibri 20 Bold, #059669 on #ECFDF5, centered, #,##0)
# 9: KPI Value Blue (Calibri 20 Bold, #2563EB on #EFF6FF, centered, #,##0)
# 10: KPI Value Red (Calibri 20 Bold, #DC2626 on #FEF2F2, centered, #,##0)
# 11: KPI Value Pct (Calibri 20 Bold, #4F46E5 on #EEF2FF, centered, 0.0%)
# 12: KPI Value Hours (Calibri 20 Bold, #D97706 on #FFFBEB, centered, #,##0.0)
# 13: Data Text Left (Calibri 10, #1E293B, thin border)
# 14: Data Text Center (Calibri 10, #1E293B, centered, thin border)
# 15: Data Int (Calibri 10, #1E293B, right/center, #,##0, thin border)
# 16: Data Decimal (Calibri 10, #1E293B, right, #,##0.0, thin border)
# 17: Data Pct (Calibri 10, #1E293B, right, 0.0%, thin border)
# 18: Data Date (Calibri 10, #1E293B, centered, yyyy-mm-dd, thin border)
# 19: Total Row Label (Calibri 10 Bold, #0F172A on #F1F5F9, thin border)
# 20: Total Row Int (Calibri 10 Bold, #0F172A on #F1F5F9, #,##0, thin border)
# 21: Total Row Pct (Calibri 10 Bold, #0F172A on #F1F5F9, 0.0%, thin border)
# 22: Total Row Dec (Calibri 10 Bold, #0F172A on #F1F5F9, #,##0.0, thin border)
# 23: KPI Label Green (Calibri 9 Bold, #065F46 on #ECFDF5, centered)
# 24: KPI Label Blue (Calibri 9 Bold, #1E40AF on #EFF6FF, centered)
# 25: KPI Label Red (Calibri 9 Bold, #991B1B on #FEF2F2, centered)
# 26: KPI Label Indigo (Calibri 9 Bold, #3730A3 on #EEF2FF, centered)
# 27: KPI Label Amber (Calibri 9 Bold, #92400E on #FFFBEB, centered)
# 28: Banner Date (Calibri 10 Bold, #F8FAFC on #1E293B, right, yyyy-mm-dd)
# 29: Zebra Text Left (Calibri 10, #1E293B on #F8FAFC, thin border)
# 30: Zebra Text Center (Calibri 10, #1E293B on #F8FAFC, centered, thin border)
# 31: Zebra Int (Calibri 10, #1E293B on #F8FAFC, centered, #,##0, thin border)
# 32: Zebra Dec (Calibri 10, #1E293B on #F8FAFC, right, #,##0.0, thin border)
# 33: Zebra Pct (Calibri 10, #1E293B on #F8FAFC, right, 0.0%, thin border)
# 34: Zebra Date (Calibri 10, #1E293B on #F8FAFC, centered, yyyy-mm-dd, thin border)

$stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="165" formatCode="#,##0.0"/>
    <numFmt numFmtId="166" formatCode="0.0%"/>
    <numFmt numFmtId="167" formatCode="#,##0"/>
  </numFmts>
  <fonts count="13">
    <font><sz val="10"/><color rgb="FF1E293B"/><name val="Calibri"/></font>
    <font><b/><sz val="16"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="10"/><color rgb="FFCBD5E1"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="9"/><color rgb="FF64748B"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FF059669"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FF2563EB"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FFDC2626"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FF4F46E5"/><name val="Calibri"/></font>
    <font><b/><sz val="20"/><color rgb="FFD97706"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="12">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF334155"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEFF6FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF2FF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFBEB"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
  </fills>
  <borders count="4">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFE2E8F0"/></left>
      <right style="thin"><color rgb="FFE2E8F0"/></right>
      <top style="thin"><color rgb="FFE2E8F0"/></top>
      <bottom style="thin"><color rgb="FFE2E8F0"/></bottom>
    </border>
    <border>
      <left/><right/><top/>
      <bottom style="medium"><color rgb="FF94A3B8"/></bottom>
    </border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="35">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="6" fillId="5" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="7" fillId="6" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="8" fillId="7" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="9" fillId="8" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="166" fontId="10" fillId="9" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="165" fontId="11" fillId="10" borderId="3" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="12" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left"/></xf>
    <xf numFmtId="167" fontId="12" fillId="11" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="166" fontId="12" fillId="11" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="165" fontId="12" fillId="11" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="0" fontId="5" fillId="6" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="7" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="8" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="9" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="10" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="2" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="left" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="166" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
    <xf numFmtId="164" fontId="0" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center"/></xf>
  </cellXfs>
  <cellStyles count="1">
    <cellStyle name="Normal" xfId="0" builtinId="0"/>
  </cellStyles>
  <dxfs count="10">
    <dxf><font><color rgb="FF065F46"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFD1FAE5"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF1E40AF"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFDBEAFE"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF5B21B6"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFEDE9FE"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF991B1B"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFEE2E2"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF334155"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFF1F5F9"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF92400E"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFEF3C7"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF9A3412"/><b/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFFEDD5"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF854D0E"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFFEF9C3"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF065F46"/></font><fill><patternFill patternType="solid"><bgColor rgb="FFECFDF5"/></patternFill></fill></dxf>
    <dxf><font><color rgb="FF64748B"/><i/></font><fill><patternFill patternType="solid"><bgColor rgb="FFF8FAFC"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\styles.xml") $stylesXml

# Data Definitions
$employees = @(
    @("Alice Johnson",   "Senior Backend Engineer",  "Engineering", 40),
    @("Brian Chen",      "Frontend Tech Lead",       "Engineering", 40),
    @("Clara Martinez",  "Product Manager",          "Product",     40),
    @("David Kim",       "UX/UI Designer",           "Design",      40),
    @("Elena Patel",     "QA Automation Lead",       "Engineering", 40),
    @("Frank O'Connor",  "DevOps Engineer",          "Operations",  40),
    @("Grace Liu",       "Growth Marketing Lead",    "Marketing",   40),
    @("Hassan Al-Mansoor","Data Analyst",            "Product",     40),
    @("Isabel Rossi",    "People Operations Partner", "HR",          40),
    @("James Wright",    "Operations Coordinator",   "Operations",  40)
)

$statuses = @("Not Started", "In Progress", "In Review", "Blocked", "Completed", "Cancelled")
$priorities = @("Critical", "High", "Medium", "Low")
$departments = @("Engineering", "Product", "Design", "Marketing", "Operations", "HR")

$tasks = @(
    @("TSK-001", "Migrate Auth Service to OAuth 2.1",       "Security Q4",      "Alice Johnson",    "Critical", "Completed",   "2026-12-01", "2026-12-15", 24.0, 22.5, 1.00, "Deployed to production with zero downtime."),
    @("TSK-002", "Redesign Onboarding Checklist Flow",      "Growth UX",        "David Kim",        "High",     "In Review",   "2026-12-05", "2026-12-23", 16.0, 14.0, 0.90, "Awaiting final stakeholder sign-off."),
    @("TSK-003", "Build Real-Time Analytics Webhook",       "Core Platform",    "Alice Johnson",    "High",     "In Progress", "2026-12-10", "2026-12-28", 20.0, 11.5, 0.60, "Retry queue implementation underway."),
    @("TSK-004", "Q1 Product Roadmap Prioritization",       "Planning 2027",    "Clara Martinez",   "Critical", "In Progress", "2026-12-08", "2026-12-20", 12.0, 10.0, 0.75, "Pending final engineering capacity estimates."),
    @("TSK-005", "Automated E2E Regression Suite",          "QA Modernization", "Elena Patel",      "High",     "Completed",   "2026-12-02", "2026-12-18", 30.0, 28.0, 1.00, "142 tests passing in CI pipeline."),
    @("TSK-006", "Kubernetes Cluster Autoscaler Tuning",    "Infra Reliability","Frank O'Connor",   "Medium",   "Blocked",     "2026-12-09", "2026-12-19", 14.0,  6.0, 0.40, "Blocked on cloud quota increase ticket."),
    @("TSK-007", "Holiday Campaign Landing Page",           "Q4 Launch",        "Grace Liu",        "High",     "Completed",   "2026-12-01", "2026-12-12", 18.0, 19.5, 1.00, "Conversion rate exceeded 4.2% target."),
    @("TSK-008", "Customer Churn Cohort Analysis",          "BI Insights",      "Hassan Al-Mansoor","Medium",   "In Review",   "2026-12-11", "2026-12-24", 15.0, 13.0, 0.85, "Draft deck shared with VP Product."),
    @("TSK-009", "Annual Performance Review Cycle Setup",   "People Ops",       "Isabel Rossi",     "High",     "In Progress", "2026-12-12", "2026-12-30", 22.0,  9.0, 0.45, "Templates finalized; manager training next."),
    @("TSK-010", "Vendor SOC2 Compliance Audit",            "Compliance",       "James Wright",     "Critical", "In Progress", "2026-12-04", "2026-12-21", 25.0, 21.0, 0.80, "2 vendor questionnaires still outstanding."),
    @("TSK-011", "React 19 Component Library Upgrade",      "Frontend Core",    "Brian Chen",       "Medium",   "In Progress", "2026-12-10", "2026-12-29", 28.0, 15.0, 0.55, "DatePicker & Modal components migrated."),
    @("TSK-012", "Design System Dark Mode Tokens",          "Design Ops",       "David Kim",        "Low",      "Not Started", "2026-12-23", "2027-01-08", 12.0,  0.0, 0.00, "Scheduled after onboarding flow sign-off."),
    @("TSK-013", "API Rate Limiting & Throttling",          "Core Platform",    "Brian Chen",       "High",     "Completed",   "2026-12-03", "2026-12-16", 16.0, 15.0, 1.00, "Redis sliding window deployed."),
    @("TSK-014", "SEO Technical Audit & Schema Markup",     "Growth",           "Grace Liu",        "Medium",   "In Progress", "2026-12-14", "2026-12-27", 10.0,  4.5, 0.50, "JSON-LD added to top 20 landing pages."),
    @("TSK-015", "Load Testing for 10x Peak Traffic",       "QA Modernization", "Elena Patel",      "Critical", "Not Started", "2026-12-24", "2027-01-05", 20.0,  0.0, 0.00, "K6 scripts prepared; staging slot booked."),
    @("TSK-016", "Disaster Recovery Failover Drill",         "Infra Reliability","Frank O'Connor",   "High",     "Completed",   "2026-12-06", "2026-12-17", 12.0, 11.0, 1.00, "RTO achieved in 4m 12s."),
    @("TSK-017", "New Hire Equipment Provisioning SOP",     "People Ops",       "Isabel Rossi",     "Low",      "Completed",   "2026-12-01", "2026-12-10",  8.0,  7.5, 1.00, "Published in internal Notion wiki."),
    @("TSK-018", "Executive KPI Dashboard Spec",            "BI Insights",      "Clara Martinez",   "Medium",   "In Review",   "2026-12-13", "2026-12-23", 10.0,  9.0, 0.90, "Reviewing metric definitions with Finance."),
    @("TSK-019", "Legacy Billing Export Deprecation",       "Core Platform",    "Hassan Al-Mansoor","Low",      "Cancelled",   "2026-12-05", "2026-12-20",  8.0,  2.0, 0.25, "Superseded by new Stripe data pipeline."),
    @("TSK-020", "Office Security Badge Access Audit",      "Compliance",       "James Wright",     "Medium",   "Not Started", "2026-12-26", "2027-01-04",  6.0,  0.0, 0.00, "Physical badge logs requested from facilities.")
)

# ==============================================================================
# SHEET 3: Team & Settings
# ==============================================================================
$s3Rows = New-Object System.Text.StringBuilder
[void]$s3Rows.AppendLine("<row r=`"1`" ht=`"34`" customHeight=`"1`">" + (Cell-Str "A1" "TEAM DIRECTORY &amp; TRACKER SETTINGS" 1) + (Cell-Empty "B1" 1) + (Cell-Empty "C1" 1) + (Cell-Empty "D1" 1) + (Cell-Empty "E1" 1) + (Cell-Empty "F1" 1) + (Cell-Empty "G1" 1) + (Cell-Empty "H1" 1) + (Cell-Empty "I1" 1) + (Cell-Empty "J1" 1) + "</row>")
[void]$s3Rows.AppendLine("<row r=`"2`" ht=`"20`" customHeight=`"1`">" + (Cell-Str "A2" "Maintain employee roster and dropdown lists here. Changes automatically sync to Task Tracker dropdowns and Dashboard." 2) + (Cell-Empty "B2" 2) + (Cell-Empty "C2" 2) + (Cell-Empty "D2" 2) + (Cell-Empty "E2" 2) + (Cell-Empty "F2" 2) + (Cell-Empty "G2" 2) + (Cell-Empty "H2" 2) + (Cell-Empty "I2" 2) + (Cell-Empty "J2" 2) + "</row>")
[void]$s3Rows.AppendLine("<row r=`"3`" ht=`"10`" customHeight=`"1`"/>")
[void]$s3Rows.AppendLine("<row r=`"4`" ht=`"26`" customHeight=`"1`">" +
    (Cell-Str "A4" "Employee Name" 5) +
    (Cell-Str "B4" "Role / Title" 5) +
    (Cell-Str "C4" "Department" 4) +
    (Cell-Str "D4" "Weekly Capacity (h)" 4) +
    (Cell-Str "F4" "Status Options" 4) +
    (Cell-Str "H4" "Priority Options" 4) +
    (Cell-Str "J4" "Departments" 4) +
"</row>")

$maxRows3 = [math]::Max($employees.Count, [math]::Max($statuses.Count, $departments.Count))
for ($i = 0; $i -lt $maxRows3; $i++) {
    $r = 5 + $i
    $rowXml = "<row r=`"$r`" ht=`"22`" customHeight=`"1`">"
    if ($i -lt $employees.Count) {
        $emp = $employees[$i]
        $rowXml += (Cell-Str "A$r" $emp[0] 13) + (Cell-Str "B$r" $emp[1] 13) + (Cell-Str "C$r" $emp[2] 14) + (Cell-Num "D$r" $emp[3] 15)
    }
    if ($i -lt $statuses.Count) {
        $rowXml += (Cell-Str "F$r" $statuses[$i] 14)
    }
    if ($i -lt $priorities.Count) {
        $rowXml += (Cell-Str "H$r" $priorities[$i] 14)
    }
    if ($i -lt $departments.Count) {
        $rowXml += (Cell-Str "J$r" $departments[$i] 14)
    }
    $rowXml += "</row>"
    [void]$s3Rows.AppendLine($rowXml)
}

$sheet3Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView workbookViewId="0"/>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="28" customWidth="1"/>
    <col min="3" max="3" width="16" customWidth="1"/>
    <col min="4" max="4" width="20" customWidth="1"/>
    <col min="5" max="5" width="4" customWidth="1"/>
    <col min="6" max="6" width="18" customWidth="1"/>
    <col min="7" max="7" width="4" customWidth="1"/>
    <col min="8" max="8" width="18" customWidth="1"/>
    <col min="9" max="9" width="4" customWidth="1"/>
    <col min="10" max="10" width="18" customWidth="1"/>
  </cols>
  <sheetData>
$($s3Rows.ToString())
  </sheetData>
  <mergeCells count="2">
    <mergeCell ref="A1:J1"/>
    <mergeCell ref="A2:J2"/>
  </mergeCells>
</worksheet>
"@
Write-Utf8NoBom (Join-Path $stageDir "xl\worksheets\sheet3.xml") $sheet3Xml

# ==============================================================================
# SHEET 2: Task Tracker
# ==============================================================================
$s2Rows = New-Object System.Text.StringBuilder

# Banner rows 1-2
$banner1 = "<row r=`"1`" ht=`"34`" customHeight=`"1`">"
$banner2 = "<row r=`"2`" ht=`"20`" customHeight=`"1`">"
for ($c = 1; $c -le 15; $c++) {
    $col = Col-Letter $c
    if ($c -eq 1) {
        $banner1 += (Cell-Str "${col}1" "EMPLOYEE TASK TRACKER - MASTER LOG" 1)
        $banner2 += (Cell-Str "${col}2" "Add or update tasks below. Department, Days Remaining, and Schedule Health calculate automatically." 2)
    } else {
        $banner1 += (Cell-Empty "${col}1" 1)
        $banner2 += (Cell-Empty "${col}2" 2)
    }
}
$banner1 += "</row>"
$banner2 += "</row>"
[void]$s2Rows.AppendLine($banner1)
[void]$s2Rows.AppendLine($banner2)
[void]$s2Rows.AppendLine("<row r=`"3`" ht=`"10`" customHeight=`"1`"/>")

$headers2 = @(
    "Task ID", "Task Title", "Project / Category", "Assigned To", "Department",
    "Priority", "Status", "Start Date", "Due Date", "Days Left",
    "Est. Hours", "Actual Hours", "% Complete", "Schedule Health", "Notes"
)
$hdrRow = "<row r=`"4`" ht=`"28`" customHeight=`"1`">"
for ($c = 1; $c -le $headers2.Count; $c++) {
    $col = Col-Letter $c
    $st = if ($c -in @(2,3,4,15)) { 5 } else { 4 }
    $hdrRow += (Cell-Str "${col}4" $headers2[$c-1] $st)
}
$hdrRow += "</row>"
[void]$s2Rows.AppendLine($hdrRow)

for ($i = 0; $i -lt 100; $i++) {
    $r = 5 + $i
    $isZebra = ($i % 2 -eq 1)
    $stLeft   = if ($isZebra) { 29 } else { 13 }
    $stCenter = if ($isZebra) { 30 } else { 14 }
    $stInt    = if ($isZebra) { 31 } else { 15 }
    $stDec    = if ($isZebra) { 32 } else { 16 }
    $stPct    = if ($isZebra) { 33 } else { 17 }
    $stDate   = if ($isZebra) { 34 } else { 18 }

    $rowXml = "<row r=`"$r`" ht=`"22`" customHeight=`"1`">"
    if ($i -lt $tasks.Count) {
        $t = $tasks[$i]
        $sd = Excel-Date $t[6]
        $dd = Excel-Date $t[7]
        $rowXml += (Cell-Str "A$r" $t[0] $stCenter)
        $rowXml += (Cell-Str "B$r" $t[1] $stLeft)
        $rowXml += (Cell-Str "C$r" $t[2] $stLeft)
        $rowXml += (Cell-Str "D$r" $t[3] $stLeft)
        $rowXml += (Cell-Formula "E$r" "IF(D$r=`"`",`"`",IFERROR(INDEX('Team &amp; Settings'!`$C`$5:`$C`$14,MATCH(D$r,'Team &amp; Settings'!`$A`$5:`$A`$14,0)),`"`"))" $stCenter)
        $rowXml += (Cell-Str "F$r" $t[4] $stCenter)
        $rowXml += (Cell-Str "G$r" $t[5] $stCenter)
        $rowXml += (Cell-Num "H$r" $sd $stDate)
        $rowXml += (Cell-Num "I$r" $dd $stDate)
        $rowXml += (Cell-Formula "J$r" "IF(A$r=`"`",`"`",IF(G$r=`"Completed`",`"Done`",IF(G$r=`"Cancelled`",`"Cancelled`",IF(I$r=`"`",`"`",I$r-TODAY()))))" $stInt)
        $rowXml += (Cell-Num "K$r" $t[8] $stDec)
        $rowXml += (Cell-Num "L$r" $t[9] $stDec)
        $rowXml += (Cell-Num "M$r" $t[10] $stPct)
        $rowXml += (Cell-Formula "N$r" "IF(A$r=`"`",`"`",IF(G$r=`"Completed`",`"On Track`",IF(G$r=`"Cancelled`",`"Cancelled`",IF(I$r=`"`",`"No Due Date`",IF(I$r&lt;TODAY(),`"Overdue`",IF(I$r-TODAY()&lt;=3,`"Due Soon`",`"On Track`"))))))" $stCenter)
        $rowXml += (Cell-Str "O$r" $t[11] $stLeft)
    } else {
        $rowXml += (Cell-Empty "A$r" $stCenter)
        $rowXml += (Cell-Empty "B$r" $stLeft)
        $rowXml += (Cell-Empty "C$r" $stLeft)
        $rowXml += (Cell-Empty "D$r" $stLeft)
        $rowXml += (Cell-Formula "E$r" "IF(D$r=`"`",`"`",IFERROR(INDEX('Team &amp; Settings'!`$C`$5:`$C`$14,MATCH(D$r,'Team &amp; Settings'!`$A`$5:`$A`$14,0)),`"`"))" $stCenter)
        $rowXml += (Cell-Empty "F$r" $stCenter)
        $rowXml += (Cell-Empty "G$r" $stCenter)
        $rowXml += (Cell-Empty "H$r" $stDate)
        $rowXml += (Cell-Empty "I$r" $stDate)
        $rowXml += (Cell-Formula "J$r" "IF(A$r=`"`",`"`",IF(G$r=`"Completed`",`"Done`",IF(G$r=`"Cancelled`",`"Cancelled`",IF(I$r=`"`",`"`",I$r-TODAY()))))" $stInt)
        $rowXml += (Cell-Empty "K$r" $stDec)
        $rowXml += (Cell-Empty "L$r" $stDec)
        $rowXml += (Cell-Empty "M$r" $stPct)
        $rowXml += (Cell-Formula "N$r" "IF(A$r=`"`",`"`",IF(G$r=`"Completed`",`"On Track`",IF(G$r=`"Cancelled`",`"Cancelled`",IF(I$r=`"`",`"No Due Date`",IF(I$r&lt;TODAY(),`"Overdue`",IF(I$r-TODAY()&lt;=3,`"Due Soon`",`"On Track`"))))))" $stCenter)
        $rowXml += (Cell-Empty "O$r" $stLeft)
    }
    $rowXml += "</row>"
    [void]$s2Rows.AppendLine($rowXml)
}

$sheet2Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews>
    <sheetView workbookViewId="0">
      <pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="11" customWidth="1"/>
    <col min="2" max="2" width="34" customWidth="1"/>
    <col min="3" max="3" width="19" customWidth="1"/>
    <col min="4" max="4" width="20" customWidth="1"/>
    <col min="5" max="5" width="15" customWidth="1"/>
    <col min="6" max="6" width="12" customWidth="1"/>
    <col min="7" max="7" width="14" customWidth="1"/>
    <col min="8" max="8" width="13" customWidth="1"/>
    <col min="9" max="9" width="13" customWidth="1"/>
    <col min="10" max="10" width="12" customWidth="1"/>
    <col min="11" max="11" width="12" customWidth="1"/>
    <col min="12" max="12" width="13" customWidth="1"/>
    <col min="13" max="13" width="12" customWidth="1"/>
    <col min="14" max="14" width="16" customWidth="1"/>
    <col min="15" max="15" width="38" customWidth="1"/>
  </cols>
  <sheetData>
$($s2Rows.ToString())
  </sheetData>
  <autoFilter ref="A4:O104"/>
  <mergeCells count="2">
    <mergeCell ref="A1:O1"/>
    <mergeCell ref="A2:O2"/>
  </mergeCells>
  <conditionalFormatting sqref="G5:G104">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="equal"><formula>"Completed"</formula></cfRule>
    <cfRule type="cellIs" dxfId="1" priority="2" operator="equal"><formula>"In Progress"</formula></cfRule>
    <cfRule type="cellIs" dxfId="2" priority="3" operator="equal"><formula>"In Review"</formula></cfRule>
    <cfRule type="cellIs" dxfId="3" priority="4" operator="equal"><formula>"Blocked"</formula></cfRule>
    <cfRule type="cellIs" dxfId="4" priority="5" operator="equal"><formula>"Not Started"</formula></cfRule>
    <cfRule type="cellIs" dxfId="9" priority="6" operator="equal"><formula>"Cancelled"</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="F5:F104">
    <cfRule type="cellIs" dxfId="3" priority="7" operator="equal"><formula>"Critical"</formula></cfRule>
    <cfRule type="cellIs" dxfId="6" priority="8" operator="equal"><formula>"High"</formula></cfRule>
    <cfRule type="cellIs" dxfId="7" priority="9" operator="equal"><formula>"Medium"</formula></cfRule>
    <cfRule type="cellIs" dxfId="8" priority="10" operator="equal"><formula>"Low"</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="N5:N104">
    <cfRule type="cellIs" dxfId="3" priority="11" operator="equal"><formula>"Overdue"</formula></cfRule>
    <cfRule type="cellIs" dxfId="5" priority="12" operator="equal"><formula>"Due Soon"</formula></cfRule>
    <cfRule type="cellIs" dxfId="0" priority="13" operator="equal"><formula>"On Track"</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="3">
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="D5:D104">
      <formula1>'Team &amp; Settings'!`$A`$5:`$A`$14</formula1>
    </dataValidation>
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="F5:F104">
      <formula1>'Team &amp; Settings'!`$H`$5:`$H`$8</formula1>
    </dataValidation>
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="G5:G104">
      <formula1>'Team &amp; Settings'!`$F`$5:`$F`$10</formula1>
    </dataValidation>
  </dataValidations>
</worksheet>
"@
Write-Utf8NoBom (Join-Path $stageDir "xl\worksheets\sheet2.xml") $sheet2Xml

# ==============================================================================
# SHEET 1: Dashboard
# ==============================================================================
$s1Rows = New-Object System.Text.StringBuilder

# Row 1: Title Banner (B1:L1) + Date (M1:N1)
$r1 = "<row r=`"1`" ht=`"36`" customHeight=`"1`">"
$r1 += (Cell-Empty "A1" 0)
$r1 += (Cell-Str "B1" "EMPLOYEE TASK TRACKER &amp; WORKLOAD DASHBOARD" 1)
for ($c = 3; $c -le 12; $c++) { $r1 += (Cell-Empty "$(Col-Letter $c)1" 1) }
$r1 += (Cell-Formula "M1" "TODAY()" 28)
$r1 += (Cell-Empty "N1" 1)
$r1 += "</row>"
[void]$s1Rows.AppendLine($r1)

# Row 2: Subtitle
$r2 = "<row r=`"2`" ht=`"20`" customHeight=`"1`">"
$r2 += (Cell-Empty "A2" 0)
$r2 += (Cell-Str "B2" "Executive summary of task progress, schedule health, and team capacity (auto-updates from Task Tracker)" 2)
for ($c = 3; $c -le 14; $c++) { $r2 += (Cell-Empty "$(Col-Letter $c)2" 2) }
$r2 += "</row>"
[void]$s1Rows.AppendLine($r2)

# Row 3: Spacer
[void]$s1Rows.AppendLine("<row r=`"3`" ht=`"10`" customHeight=`"1`"/>")

# Row 4: Section Header - Key Metrics
$r4 = "<row r=`"4`" ht=`"24`" customHeight=`"1`">" + (Cell-Str "B4" "KEY PERFORMANCE INDICATORS" 3)
for ($c = 3; $c -le 14; $c++) { $r4 += (Cell-Empty "$(Col-Letter $c)4" 3) }
$r4 += "</row>"
[void]$s1Rows.AppendLine($r4)

[void]$s1Rows.AppendLine("<row r=`"5`" ht=`"8`" customHeight=`"1`"/>")

# KPI Cards (Rows 6-7): 6 cards across B-C, D-E, F-G, H-I, J-K, L-M (each 2 cols wide)
$r6 = "<row r=`"6`" ht=`"20`" customHeight=`"1`">" +
    (Cell-Str "B6" "TOTAL TASKS" 6)      + (Cell-Empty "C6" 6) +
    (Cell-Str "D6" "COMPLETED" 23)       + (Cell-Empty "E6" 23) +
    (Cell-Str "F6" "IN PROGRESS" 24)     + (Cell-Empty "G6" 24) +
    (Cell-Str "H6" "OVERDUE TASKS" 25)   + (Cell-Empty "I6" 25) +
    (Cell-Str "J6" "COMPLETION RATE" 26) + (Cell-Empty "K6" 26) +
    (Cell-Str "L6" "TOTAL EST. HOURS" 27)+ (Cell-Empty "M6" 27) +
"</row>"
[void]$s1Rows.AppendLine($r6)

$r7 = "<row r=`"7`" ht=`"34`" customHeight=`"1`">" +
    (Cell-Formula "B7" "COUNTA('Task Tracker'!A5:A104)" 7) + (Cell-Empty "C7" 7) +
    (Cell-Formula "D7" "COUNTIF('Task Tracker'!G5:G104,`"Completed`")" 8) + (Cell-Empty "E7" 8) +
    (Cell-Formula "F7" "COUNTIF('Task Tracker'!G5:G104,`"In Progress`")" 9) + (Cell-Empty "G7" 9) +
    (Cell-Formula "H7" "COUNTIFS('Task Tracker'!G5:G104,`"&lt;&gt;Completed`",'Task Tracker'!G5:G104,`"&lt;&gt;Cancelled`",'Task Tracker'!I5:I104,`"&lt;`"&amp;TODAY(),'Task Tracker'!I5:I104,`"&gt;0`")" 10) + (Cell-Empty "I7" 10) +
    (Cell-Formula "J7" "IFERROR(D7/B7,0)" 11) + (Cell-Empty "K7" 11) +
    (Cell-Formula "L7" "SUM('Task Tracker'!K5:K104)" 12) + (Cell-Empty "M7" 12) +
"</row>"
[void]$s1Rows.AppendLine($r7)

[void]$s1Rows.AppendLine("<row r=`"8`" ht=`"14`" customHeight=`"1`"/>")

# Row 9: Section Headers for Summary Tables (B9:E9 = Status, G9:J9 = Priority)
$r9 = "<row r=`"9`" ht=`"24`" customHeight=`"1`">" +
    (Cell-Str "B9" "TASKS BY STATUS" 3) + (Cell-Empty "C9" 3) + (Cell-Empty "D9" 3) + (Cell-Empty "E9" 3) +
    (Cell-Str "G9" "TASKS BY PRIORITY" 3) + (Cell-Empty "H9" 3) + (Cell-Empty "I9" 3) + (Cell-Empty "J9" 3) +
"</row>"
[void]$s1Rows.AppendLine($r9)

# Row 10: Table Headers
$r10 = "<row r=`"10`" ht=`"24`" customHeight=`"1`">" +
    (Cell-Str "B10" "Status" 5) + (Cell-Str "C10" "Count" 4) + (Cell-Str "D10" "% Share" 4) + (Cell-Str "E10" "Est. Hrs" 4) +
    (Cell-Str "G10" "Priority" 5) + (Cell-Str "H10" "Count" 4) + (Cell-Str "I10" "% Share" 4) + (Cell-Str "J10" "Overdue" 4) +
"</row>"
[void]$s1Rows.AppendLine($r10)

# Rows 11-16: Status rows (6) & Priority rows (4 + Total at 15)
for ($i = 0; $i -lt 6; $i++) {
    $r = 11 + $i
    $st = $statuses[$i]
    $rowXml = "<row r=`"$r`" ht=`"21`" customHeight=`"1`">"
    $rowXml += (Cell-Str "B$r" $st 13)
    $rowXml += (Cell-Formula "C$r" "COUNTIF('Task Tracker'!`$G`$5:`$G`$104,B$r)" 15)
    $rowXml += (Cell-Formula "D$r" "IFERROR(C$r/`$C`$17,0)" 17)
    $rowXml += (Cell-Formula "E$r" "SUMIF('Task Tracker'!`$G`$5:`$G`$104,B$r,'Task Tracker'!`$K`$5:`$K`$104)" 16)

    if ($i -lt 4) {
        $pr = $priorities[$i]
        $rowXml += (Cell-Str "G$r" $pr 13)
        $rowXml += (Cell-Formula "H$r" "COUNTIF('Task Tracker'!`$F`$5:`$F`$104,G$r)" 15)
        $rowXml += (Cell-Formula "I$r" "IFERROR(H$r/`$H`$15,0)" 17)
        $rowXml += (Cell-Formula "J$r" "COUNTIFS('Task Tracker'!`$F`$5:`$F`$104,G$r,'Task Tracker'!`$N`$5:`$N`$104,`"Overdue`")" 15)
    } elseif ($i -eq 4) {
        # Row 15: Priority Total Row
        $rowXml += (Cell-Str "G15" "Total" 19)
        $rowXml += (Cell-Formula "H15" "SUM(H11:H14)" 20)
        $rowXml += (Cell-Formula "I15" "SUM(I11:I14)" 21)
        $rowXml += (Cell-Formula "J15" "SUM(J11:J14)" 20)
    }
    $rowXml += "</row>"
    [void]$s1Rows.AppendLine($rowXml)
}

# Row 17: Status Total Row
$r17 = "<row r=`"17`" ht=`"22`" customHeight=`"1`">" +
    (Cell-Str "B17" "Total" 19) +
    (Cell-Formula "C17" "SUM(C11:C16)" 20) +
    (Cell-Formula "D17" "SUM(D11:D16)" 21) +
    (Cell-Formula "E17" "SUM(E11:E16)" 22) +
"</row>"
[void]$s1Rows.AppendLine($r17)

[void]$s1Rows.AppendLine("<row r=`"18`" ht=`"14`" customHeight=`"1`"/>")

# Row 19: Section Header - Department Summary (B19:G19)
$r19 = "<row r=`"19`" ht=`"24`" customHeight=`"1`">" +
    (Cell-Str "B19" "DEPARTMENT BREAKDOWN" 3) + (Cell-Empty "C19" 3) + (Cell-Empty "D19" 3) + (Cell-Empty "E19" 3) + (Cell-Empty "F19" 3) + (Cell-Empty "G19" 3) +
"</row>"
[void]$s1Rows.AppendLine($r19)

# Row 20: Department Headers
$r20 = "<row r=`"20`" ht=`"24`" customHeight=`"1`">" +
    (Cell-Str "B20" "Department" 5) +
    (Cell-Str "C20" "Total Tasks" 4) +
    (Cell-Str "D20" "Completed" 4) +
    (Cell-Str "E20" "In Progress" 4) +
    (Cell-Str "F20" "Overdue" 4) +
    (Cell-Str "G20" "Completion %" 4) +
"</row>"
[void]$s1Rows.AppendLine($r20)

# Rows 21-26: Departments
for ($i = 0; $i -lt $departments.Count; $i++) {
    $r = 21 + $i
    $dept = $departments[$i]
    $rowXml = "<row r=`"$r`" ht=`"21`" customHeight=`"1`">" +
        (Cell-Str "B$r" $dept 13) +
        (Cell-Formula "C$r" "COUNTIF('Task Tracker'!`$E`$5:`$E`$104,B$r)" 15) +
        (Cell-Formula "D$r" "COUNTIFS('Task Tracker'!`$E`$5:`$E`$104,B$r,'Task Tracker'!`$G`$5:`$G`$104,`"Completed`")" 15) +
        (Cell-Formula "E$r" "COUNTIFS('Task Tracker'!`$E`$5:`$E`$104,B$r,'Task Tracker'!`$G`$5:`$G`$104,`"In Progress`")" 15) +
        (Cell-Formula "F$r" "COUNTIFS('Task Tracker'!`$E`$5:`$E`$104,B$r,'Task Tracker'!`$N`$5:`$N`$104,`"Overdue`")" 15) +
        (Cell-Formula "G$r" "IFERROR(D$r/C$r,0)" 17) +
    "</row>"
    [void]$s1Rows.AppendLine($rowXml)
}

# Row 27: Department Total
$r27 = "<row r=`"27`" ht=`"22`" customHeight=`"1`">" +
    (Cell-Str "B27" "Total" 19) +
    (Cell-Formula "C27" "SUM(C21:C26)" 20) +
    (Cell-Formula "D27" "SUM(D21:D26)" 20) +
    (Cell-Formula "E27" "SUM(E21:E26)" 20) +
    (Cell-Formula "F27" "SUM(F21:F26)" 20) +
    (Cell-Formula "G27" "IFERROR(D27/C27,0)" 21) +
"</row>"
[void]$s1Rows.AppendLine($r27)

[void]$s1Rows.AppendLine("<row r=`"28`" ht=`"14`" customHeight=`"1`"/>")

# Row 29: Section Header - Employee Workload Matrix (B29:K29)
$r29 = "<row r=`"29`" ht=`"24`" customHeight=`"1`">" + (Cell-Str "B29" "EMPLOYEE WORKLOAD &amp; PERFORMANCE MATRIX" 3)
for ($c = 3; $c -le 11; $c++) { $r29 += (Cell-Empty "$(Col-Letter $c)29" 3) }
$r29 += "</row>"
[void]$s1Rows.AppendLine($r29)

# Row 30: Employee Matrix Headers
$empHeaders = @("Employee Name", "Role", "Department", "Assigned", "Completed", "In Progress", "Overdue", "Est. Hrs", "Actual Hrs", "Completion %")
$r30 = "<row r=`"30`" ht=`"26`" customHeight=`"1`">"
for ($c = 0; $c -lt $empHeaders.Count; $c++) {
    $col = Col-Letter (2 + $c)
    $st = if ($c -le 1) { 5 } else { 4 }
    $r30 += (Cell-Str "${col}30" $empHeaders[$c] $st)
}
$r30 += "</row>"
[void]$s1Rows.AppendLine($r30)

# Rows 31-40: 10 Employees linked to Team & Settings
for ($i = 0; $i -lt $employees.Count; $i++) {
    $r = 31 + $i
    $tsRow = 5 + $i
    $isZebra = ($i % 2 -eq 1)
    $stL = if ($isZebra) { 29 } else { 13 }
    $stC = if ($isZebra) { 30 } else { 14 }
    $stI = if ($isZebra) { 31 } else { 15 }
    $stD = if ($isZebra) { 32 } else { 16 }
    $stP = if ($isZebra) { 33 } else { 17 }

    $rowXml = "<row r=`"$r`" ht=`"21`" customHeight=`"1`">" +
        (Cell-Formula "B$r" "'Team &amp; Settings'!A$tsRow" $stL) +
        (Cell-Formula "C$r" "'Team &amp; Settings'!B$tsRow" $stL) +
        (Cell-Formula "D$r" "'Team &amp; Settings'!C$tsRow" $stC) +
        (Cell-Formula "E$r" "COUNTIF('Task Tracker'!`$D`$5:`$D`$104,B$r)" $stI) +
        (Cell-Formula "F$r" "COUNTIFS('Task Tracker'!`$D`$5:`$D`$104,B$r,'Task Tracker'!`$G`$5:`$G`$104,`"Completed`")" $stI) +
        (Cell-Formula "G$r" "COUNTIFS('Task Tracker'!`$D`$5:`$D`$104,B$r,'Task Tracker'!`$G`$5:`$G`$104,`"In Progress`")" $stI) +
        (Cell-Formula "H$r" "COUNTIFS('Task Tracker'!`$D`$5:`$D`$104,B$r,'Task Tracker'!`$N`$5:`$N`$104,`"Overdue`")" $stI) +
        (Cell-Formula "I$r" "SUMIF('Task Tracker'!`$D`$5:`$D`$104,B$r,'Task Tracker'!`$K`$5:`$K`$104)" $stD) +
        (Cell-Formula "J$r" "SUMIF('Task Tracker'!`$D`$5:`$D`$104,B$r,'Task Tracker'!`$L`$5:`$L`$104)" $stD) +
        (Cell-Formula "K$r" "IFERROR(F$r/E$r,0)" $stP) +
    "</row>"
    [void]$s1Rows.AppendLine($rowXml)
}

# Row 41: Employee Matrix Total
$r41 = "<row r=`"41`" ht=`"22`" customHeight=`"1`">" +
    (Cell-Str "B41" "Total / Overall" 19) + (Cell-Empty "C41" 19) + (Cell-Empty "D41" 19) +
    (Cell-Formula "E41" "SUM(E31:E40)" 20) +
    (Cell-Formula "F41" "SUM(F31:F40)" 20) +
    (Cell-Formula "G41" "SUM(G31:G40)" 20) +
    (Cell-Formula "H41" "SUM(H31:H40)" 20) +
    (Cell-Formula "I41" "SUM(I31:I40)" 22) +
    (Cell-Formula "J41" "SUM(J31:J40)" 22) +
    (Cell-Formula "K41" "IFERROR(F41/E41,0)" 21) +
"</row>"
[void]$s1Rows.AppendLine($r41)

$sheet1Xml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetViews>
    <sheetView showGridLines="0" workbookViewId="0"/>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="3" customWidth="1"/>
    <col min="2" max="2" width="20" customWidth="1"/>
    <col min="3" max="3" width="24" customWidth="1"/>
    <col min="4" max="4" width="14" customWidth="1"/>
    <col min="5" max="5" width="11" customWidth="1"/>
    <col min="6" max="6" width="11" customWidth="1"/>
    <col min="7" max="7" width="14" customWidth="1"/>
    <col min="8" max="8" width="11" customWidth="1"/>
    <col min="9" max="9" width="11" customWidth="1"/>
    <col min="10" max="10" width="11" customWidth="1"/>
    <col min="11" max="11" width="13" customWidth="1"/>
    <col min="12" max="12" width="11" customWidth="1"/>
    <col min="13" max="13" width="14" customWidth="1"/>
    <col min="14" max="14" width="3" customWidth="1"/>
  </cols>
  <sheetData>
$($s1Rows.ToString())
  </sheetData>
  <mergeCells count="19">
    <mergeCell ref="B1:L1"/>
    <mergeCell ref="M1:N1"/>
    <mergeCell ref="B2:N2"/>
    <mergeCell ref="B4:N4"/>
    <mergeCell ref="B6:C6"/><mergeCell ref="B7:C7"/>
    <mergeCell ref="D6:E6"/><mergeCell ref="D7:E7"/>
    <mergeCell ref="F6:G6"/><mergeCell ref="F7:G7"/>
    <mergeCell ref="H6:I6"/><mergeCell ref="H7:I7"/>
    <mergeCell ref="J6:K6"/><mergeCell ref="J7:K7"/>
    <mergeCell ref="L6:M6"/><mergeCell ref="L7:M7"/>
    <mergeCell ref="B9:E9"/><mergeCell ref="G9:J9"/>
    <mergeCell ref="B19:G19"/>
    <mergeCell ref="B29:K29"/>
  </mergeCells>
  <drawing r:id="rId1"/>
</worksheet>
"@
Write-Utf8NoBom (Join-Path $stageDir "xl\worksheets\sheet1.xml") $sheet1Xml

# sheet1.xml.rels -> drawing1.xml
$sheet1Rels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\worksheets\_rels\sheet1.xml.rels") $sheet1Rels

# ==============================================================================
# CHARTS & DRAWING (drawing1.xml + chart1..3.xml)
# ==============================================================================
$drawing1Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>19</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="2" name="Tasks by Status"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>21</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>19</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>34</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="3" name="Workload by Employee"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId2"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>35</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>19</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>47</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:graphicFrame macro="">
      <xdr:nvGraphicFramePr>
        <xdr:cNvPr id="4" name="Tasks by Priority"/>
        <xdr:cNvGraphicFramePr/>
      </xdr:nvGraphicFramePr>
      <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
      <a:graphic>
        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
          <c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId3"/>
        </a:graphicData>
      </a:graphic>
    </xdr:graphicFrame>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\drawings\drawing1.xml") $drawing1Xml

$drawing1Rels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart3.xml"/>
</Relationships>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\drawings\_rels\drawing1.xml.rels") $drawing1Rels

# Chart 1: Column Chart - Tasks by Status
$chart1Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>Tasks by Status</a:t></a:r></a:p></c:rich></c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:f>Dashboard!$C$10</c:f></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="3B82F6"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>Dashboard!$B$11:$B$16</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Dashboard!$C$11:$C$16</c:f></c:numRef></c:val>
        </c:ser>
        <c:axId val="1001"/><c:axId val="1002"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>
        <c:axPos val="b"/><c:crossAx val="1002"/><c:crosses val="autoZero"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>
        <c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1001"/><c:crosses val="autoZero"/>
      </c:valAx>
    </c:plotArea>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\charts\chart1.xml") $chart1Xml

# Chart 2: Clustered Bar Chart - Employee Workload (Assigned vs Completed)
$chart2Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>Workload by Employee (Assigned vs Completed)</a:t></a:r></a:p></c:rich></c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="bar"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:f>Dashboard!$E$30</c:f></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="6366F1"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>Dashboard!$B$31:$B$40</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Dashboard!$E$31:$E$40</c:f></c:numRef></c:val>
        </c:ser>
        <c:ser>
          <c:idx val="1"/><c:order val="1"/>
          <c:tx><c:strRef><c:f>Dashboard!$F$30</c:f></c:strRef></c:tx>
          <c:spPr><a:solidFill><a:srgbClr val="10B981"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:f>Dashboard!$B$31:$B$40</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Dashboard!$F$31:$F$40</c:f></c:numRef></c:val>
        </c:ser>
        <c:axId val="2001"/><c:axId val="2002"/>
      </c:barChart>
      <c:catAx>
        <c:axId val="2001"/><c:scaling><c:orientation val="maxMin"/></c:scaling><c:delete val="0"/>
        <c:axPos val="l"/><c:crossAx val="2002"/><c:crosses val="autoZero"/>
      </c:catAx>
      <c:valAx>
        <c:axId val="2002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>
        <c:axPos val="b"/><c:majorGridlines/><c:crossAx val="2001"/><c:crosses val="autoZero"/>
      </c:valAx>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\charts\chart2.xml") $chart2Xml

# Chart 3: Doughnut Chart - Tasks by Priority
$chart3Xml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200" b="1"/><a:t>Tasks by Priority</a:t></a:r></a:p></c:rich></c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea>
      <c:layout/>
      <c:doughnutChart>
        <c:varyColors val="1"/>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:strRef><c:f>Dashboard!$H$10</c:f></c:strRef></c:tx>
          <c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:srgbClr val="EF4444"/></a:solidFill></c:spPr></c:dPt>
          <c:dPt><c:idx val="1"/><c:spPr><a:solidFill><a:srgbClr val="F97316"/></a:solidFill></c:spPr></c:dPt>
          <c:dPt><c:idx val="2"/><c:spPr><a:solidFill><a:srgbClr val="EAB308"/></a:solidFill></c:spPr></c:dPt>
          <c:dPt><c:idx val="3"/><c:spPr><a:solidFill><a:srgbClr val="22C55E"/></a:solidFill></c:spPr></c:dPt>
          <c:cat><c:strRef><c:f>Dashboard!$G$11:$G$14</c:f></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Dashboard!$H$11:$H$14</c:f></c:numRef></c:val>
        </c:ser>
        <c:holeSize val="50"/>
      </c:doughnutChart>
    </c:plotArea>
    <c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend>
    <c:plotVisOnly val="1"/>
  </c:chart>
</c:chartSpace>
'@
Write-Utf8NoBom (Join-Path $stageDir "xl\charts\chart3.xml") $chart3Xml

# Package into .xlsx using System.IO.Compression.ZipFile
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $outFile)

# Clean up staging folder
Remove-Item -Recurse -Force $stageDir

Write-Output "Successfully generated: $outFile"
