[CmdletBinding()]
param(
    [int]$BedRoomId = 40,
    [long]$FromTime = 20260101000000,
    [long]$ToTime = 20260131235959,
    [string]$OutputPath = "C:\Users\backup\Documents\DS_BenhNhan_BuongNoiTru_NgoaiCT_01_2026.xlsx",
    [string]$Username = $env:HIS_USER,
    [string]$Password = $env:HIS_PASS
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

Import-Module (Join-Path $PSScriptRoot "HisApi.psm1") -Force

if ([string]::IsNullOrWhiteSpace($Username) -or [string]::IsNullOrWhiteSpace($Password)) {
    throw "Thiếu HIS_USER hoặc HIS_PASS trong môi trường/tham số."
}

function Get-SafeProp {
    param([AllowNull()]$Obj, [Parameter(Mandatory = $true)][string]$Name)
    if ($null -eq $Obj) { return $null }
    $p = $Obj.PSObject.Properties[$Name]
    if ($null -eq $p) { return $null }
    return $p.Value
}

function Get-ColLetters {
    param([int]$Index)
    $s = ""
    $n = $Index
    while ($n -gt 0) {
        $rem = [int](($n - 1) % 26)
        $s = [string][char]([int]65 + $rem) + $s
        $n = [int][Math]::Floor(($n - 1) / 26)
    }
    return $s
}

function Escape-XmlText {
    param([AllowEmptyString()][string]$Text)
    if ($null -eq $Text) { return "" }
    # Remove invalid XML 1.0 control chars
    $clean = [regex]::Replace($Text, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '')
    return [System.Security.SecurityElement]::Escape($clean)
}

function Format-Icd {
    param($RowObj)
    $code = ([string](Get-SafeProp $RowObj "ICD_CODE")).Trim()
    $name = ([string](Get-SafeProp $RowObj "ICD_NAME")).Trim()
    $main = (@($code, $name) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " - "

    $subCode = (([string](Get-SafeProp $RowObj "ICD_SUB_CODE")).Trim() -replace '^;+', '').Trim()
    $subText = (([string](Get-SafeProp $RowObj "ICD_TEXT")).Trim() -replace '^;+', '').Trim()
    if (-not [string]::IsNullOrWhiteSpace($subCode) -or -not [string]::IsNullOrWhiteSpace($subText)) {
        $sub = (@($subCode, $subText) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " - "
        if ($main) { return "$main | Kèm: $sub" }
        return $sub
    }
    return $main
}

# 1. Fetch data from HIS
$config = Get-HisToolConfig
$session = Connect-HisAcs -Username $Username -Password $Password -Config $config

$allRows = New-Object System.Collections.Generic.List[object]
$seenIds = New-Object 'System.Collections.Generic.HashSet[string]'
try {
    $mosUri = [string]$session.Config.MosBaseUri
    $start = 0
    $limit = 500
    while ($true) {
        $payload = @{
            CommonParam = @{ Start = $start; Limit = $limit }
            ApiData     = @{
                BED_ROOM_ID   = $BedRoomId
                ADD_TIME_FROM = $FromTime
                ADD_TIME_TO   = $ToTime
            }
        }
        $json = $payload | ConvertTo-Json -Depth 10 -Compress
        $b64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($json))
        $enc = [Uri]::EscapeDataString($b64)
        $url = "$($mosUri.TrimEnd('/'))/api/HisTreatmentBedRoom/GetLView?param=$enc"
        $resp = Invoke-RestMethod -Uri $url -Method Get -Headers @{
            TokenCode       = $session.TokenCode
            ApplicationCode = $session.Config.ApplicationCode
        } -TimeoutSec 30

        if (-not $resp -or -not $resp.Success) {
            throw "Gọi api/HisTreatmentBedRoom/GetLView thất bại tại Start=$start."
        }
        $batch = @(if ($resp.Data) { $resp.Data })
        if ($batch.Count -eq 0) { break }
        foreach ($item in $batch) {
            $idStr = [string](Get-SafeProp $item "ID")
            if ($seenIds.Add($idStr)) {
                [void]$allRows.Add($item)
            }
        }
        Write-Host "Đã lấy Start=$start -> $($batch.Count) bản ghi (tổng $($allRows.Count))"
        if ($batch.Count -lt $limit) { break }
        $start += $limit
    }
}
finally {
    Disconnect-HisAcs -Session $session
    Write-Host "Đã đăng xuất ACS."
}

# 2. Deduplicate by patient (TDL_PATIENT_CODE, fallback PATIENT_ID)
$groups = @($allRows | Group-Object {
    $pc = ([string](Get-SafeProp $_ "TDL_PATIENT_CODE")).Trim()
    if (-not [string]::IsNullOrWhiteSpace($pc)) { $pc } else { "PID_" + [string](Get-SafeProp $_ "PATIENT_ID") }
})

$dedupRecords = New-Object System.Collections.Generic.List[object]
$dupDetailRecords = New-Object System.Collections.Generic.List[object]

foreach ($g in $groups) {
    $sorted = @($g.Group | Sort-Object @{ Expression = { [long](Get-SafeProp $_ "ADD_TIME") } }, @{ Expression = { [long](Get-SafeProp $_ "ID") } })
    $earliest = $sorted[0]
    $latest = $sorted[-1]

    $treatCodes = New-Object System.Collections.Generic.List[string]
    foreach ($it in $sorted) {
        $tc = ([string](Get-SafeProp $it "TREATMENT_CODE")).Trim()
        if (-not [string]::IsNullOrWhiteSpace($tc) -and -not $treatCodes.Contains($tc)) {
            [void]$treatCodes.Add($tc)
        }
    }

    $earliestAdd = Get-SafeProp $earliest "ADD_TIME"
    $latestRem = Get-SafeProp $latest "REMOVE_TIME"

    $dobFormatted = Format-HisTime -TimeValue (Get-SafeProp $latest "TDL_PATIENT_DOB") -Mode "Date"
    $addFormatted = Format-HisTime -TimeValue $earliestAdd -Mode "DateTime"
    $remFormatted = Format-HisTime -TimeValue $latestRem -Mode "DateTime"
    $inFormatted  = Format-HisTime -TimeValue (Get-SafeProp $latest "IN_TIME") -Mode "DateTime"
    $outFormatted = Format-HisTime -TimeValue (Get-SafeProp $latest "OUT_TIME") -Mode "DateTime"

    [void]$dedupRecords.Add([PSCustomObject]@{
        SortAddTime     = [long]$earliestAdd
        SortTreatCode   = ($treatCodes -join ", ")
        PatientCode     = ([string](Get-SafeProp $latest "TDL_PATIENT_CODE")).Trim()
        TreatmentCode   = ($treatCodes -join ", ")
        HoTen           = ([string](Get-SafeProp $latest "TDL_PATIENT_NAME")).Trim()
        NgaySinh        = $dobFormatted
        GioiTinh        = ([string](Get-SafeProp $latest "TDL_PATIENT_GENDER_NAME")).Trim()
        CCCD            = ([string](Get-SafeProp $latest "TDL_PATIENT_CCCD_NUMBER")).Trim()
        SDT             = ([string](Get-SafeProp $latest "TDL_PATIENT_PHONE")).Trim()
        DiaChi          = ([string](Get-SafeProp $latest "TDL_PATIENT_ADDRESS")).Trim()
        SoTheBHYT       = ([string](Get-SafeProp $latest "TDL_HEIN_CARD_NUMBER")).Trim()
        DoiTuong        = ([string](Get-SafeProp $latest "PATIENT_TYPE_NAME")).Trim()
        VaoBuong        = $addFormatted
        RoiBuong        = $remFormatted
        VaoVien         = $inFormatted
        RaVien          = $outFormatted
        ChanDoan        = (Format-Icd -RowObj $latest)
        SoLuotVaoBuong  = $sorted.Count
    })

    if ($sorted.Count -ge 2) {
        foreach ($it in $sorted) {
            [void]$dupDetailRecords.Add([PSCustomObject]@{
                SortAddTime   = [long](Get-SafeProp $it "ADD_TIME")
                PatientCode   = ([string](Get-SafeProp $it "TDL_PATIENT_CODE")).Trim()
                TreatmentCode = ([string](Get-SafeProp $it "TREATMENT_CODE")).Trim()
                HoTen         = ([string](Get-SafeProp $it "TDL_PATIENT_NAME")).Trim()
                NgaySinh      = Format-HisTime -TimeValue (Get-SafeProp $it "TDL_PATIENT_DOB") -Mode "Date"
                GioiTinh      = ([string](Get-SafeProp $it "TDL_PATIENT_GENDER_NAME")).Trim()
                VaoBuong      = Format-HisTime -TimeValue (Get-SafeProp $it "ADD_TIME") -Mode "DateTime"
                RoiBuong      = Format-HisTime -TimeValue (Get-SafeProp $it "REMOVE_TIME") -Mode "DateTime"
                VaoVien       = Format-HisTime -TimeValue (Get-SafeProp $it "IN_TIME") -Mode "DateTime"
                RaVien        = Format-HisTime -TimeValue (Get-SafeProp $it "OUT_TIME") -Mode "DateTime"
                ChanDoan      = (Format-Icd -RowObj $it)
                SoLuotCuaBN   = $sorted.Count
            })
        }
    }
}

$dedupSorted = @($dedupRecords | Sort-Object SortAddTime, SortTreatCode)
$dupSorted = @($dupDetailRecords | Sort-Object PatientCode, SortAddTime)
$dupPatientCount = @($groups | Where-Object { $_.Count -ge 2 }).Count

Write-Host "Tổng lượt gốc: $($allRows.Count) | Bệnh nhân duy nhất: $($dedupSorted.Count) | BN có >=2 lượt (đã lọc $($allRows.Count - $dedupSorted.Count) lượt trùng): $dupPatientCount"

# 3. Build XLSX via OpenXML
$sharedList = New-Object System.Collections.Generic.List[string]
$sharedMap = New-Object 'System.Collections.Generic.Dictionary[string,int]'
$script:TotalStringRefs = 0

function Add-SharedString {
    param([AllowEmptyString()][string]$Text)
    if ($null -eq $Text) { $Text = "" }
    $script:TotalStringRefs++
    if ($sharedMap.ContainsKey($Text)) {
        return $sharedMap[$Text]
    }
    $idx = $sharedList.Count
    [void]$sharedList.Add($Text)
    $sharedMap[$Text] = $idx
    return $idx
}

function Build-WorksheetXml {
    param(
        [object[]]$Columns,
        [object[]]$Rows,
        [switch]$AutoIncrementStt
    )
    $colCount = $Columns.Count
    $lastCol = Get-ColLetters -Index $colCount
    $totalRows = 1 + $Rows.Count

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append("<dimension ref=`"A1:$lastCol$totalRows`"/>")
    [void]$sb.Append('<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>')
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="20"/>')

    [void]$sb.Append('<cols>')
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $cNum = $ci + 1
        $w = $Columns[$ci].Width
        [void]$sb.Append("<col min=`"$cNum`" max=`"$cNum`" width=`"$w`" customWidth=`"1`"/>")
    }
    [void]$sb.Append('</cols>')

    [void]$sb.Append('<sheetData>')
    # Header row
    [void]$sb.Append('<row r="1" ht="28" customHeight="1">')
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $ref = "$(Get-ColLetters ($ci + 1))1"
        $idx = Add-SharedString -Text $Columns[$ci].Header
        [void]$sb.Append("<c r=`"$ref`" s=`"1`" t=`"s`"><v>$idx</v></c>")
    }
    [void]$sb.Append('</row>')

    # Data rows
    for ($ri = 0; $ri -lt $Rows.Count; $ri++) {
        $rowObj = $Rows[$ri]
        $rowNum = $ri + 2
        $isAlt = (($rowNum % 2) -eq 1)
        [void]$sb.Append("<row r=`"$rowNum`">")
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            $colSpec = $Columns[$ci]
            $colL = Get-ColLetters ($ci + 1)
            $ref = "$colL$rowNum"
            $val = if ($AutoIncrementStt -and $colSpec.Key -eq "_STT") { $ri + 1 } else { Get-SafeProp $rowObj $colSpec.Key }

            $styleId = if ($colSpec.Align -eq "Center") {
                if ($isAlt) { 7 } else { 6 }
            } elseif ($colSpec.Wrap) {
                if ($isAlt) { 5 } else { 4 }
            } else {
                if ($isAlt) { 3 } else { 2 }
            }

            if ($colSpec.Type -eq "Number" -and $null -ne $val -and "$val" -ne "") {
                [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`"><v>$val</v></c>")
            } else {
                $strVal = if ($null -eq $val) { "" } else { [string]$val }
                if ([string]::IsNullOrEmpty($strVal)) {
                    [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`"/>")
                } else {
                    $idx = Add-SharedString -Text $strVal
                    [void]$sb.Append("<c r=`"$ref`" s=`"$styleId`" t=`"s`"><v>$idx</v></c>")
                }
            }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')
    [void]$sb.Append("<autoFilter ref=`"A1:$lastCol$totalRows`"/>")
    [void]$sb.Append('</worksheet>')
    return $sb.ToString()
}

$colsSheet1 = @(
    @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
    @{ Header = "Mã bệnh nhân (PATIENT_CODE)"; Key = "PatientCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Mã điều trị (TREATMENT_CODE)"; Key = "TreatmentCode"; Width = 18; Type = "String"; Align = "Center"; Wrap = $true },
    @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
    @{ Header = "Ngày sinh"; Key = "NgaySinh"; Width = 13; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Giới tính"; Key = "GioiTinh"; Width = 10; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "CCCD"; Key = "CCCD"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "SĐT"; Key = "SDT"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Địa chỉ"; Key = "DiaChi"; Width = 38; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Số thẻ BHYT"; Key = "SoTheBHYT"; Width = 19; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Đối tượng"; Key = "DoiTuong"; Width = 12; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Thời gian vào buồng"; Key = "VaoBuong"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Thời gian rời buồng"; Key = "RoiBuong"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Vào viện"; Key = "VaoVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Ra viện"; Key = "RaVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Chẩn đoán (ICD)"; Key = "ChanDoan"; Width = 44; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Số lượt vào buồng"; Key = "SoLuotVaoBuong"; Width = 14; Type = "Number"; Align = "Center"; Wrap = $false }
)

$colsSheet2 = @(
    @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
    @{ Header = "Mã bệnh nhân"; Key = "PatientCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Mã điều trị"; Key = "TreatmentCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
    @{ Header = "Ngày sinh"; Key = "NgaySinh"; Width = 13; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Giới tính"; Key = "GioiTinh"; Width = 10; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Vào buồng"; Key = "VaoBuong"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Rời buồng"; Key = "RoiBuong"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Vào viện"; Key = "VaoVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Ra viện"; Key = "RaVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Chẩn đoán (ICD)"; Key = "ChanDoan"; Width = 44; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Tổng lượt của BN"; Key = "SoLuotCuaBN"; Width = 15; Type = "Number"; Align = "Center"; Wrap = $false }
)

$sheet1Xml = Build-WorksheetXml -Columns $colsSheet1 -Rows $dedupSorted -AutoIncrementStt
$sheet2Xml = Build-WorksheetXml -Columns $colsSheet2 -Rows $dupSorted -AutoIncrementStt

# Build sharedStrings.xml
$ssSb = New-Object System.Text.StringBuilder
[void]$ssSb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$ssSb.Append("<sst xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" count=`"$($script:TotalStringRefs)`" uniqueCount=`"$($sharedList.Count)`">")
foreach ($s in $sharedList) {
    $esc = Escape-XmlText -Text $s
    if ($s.StartsWith(" ") -or $s.EndsWith(" ")) {
        [void]$ssSb.Append("<si><t xml:space=`"preserve`">$esc</t></si>")
    } else {
        [void]$ssSb.Append("<si><t>$esc</t></si>")
    }
}
[void]$ssSb.Append('</sst>')

$contentTypesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>
'@

$relsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@

$workbookXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="DS_BenhNhan_DaLoc" sheetId="1" r:id="rId1"/>
    <sheet name="ChiTiet_LuotTrung" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>
'@

$workbookRelsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>
'@

$stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF9FAFB"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD9D9D9"/></left>
      <right style="thin"><color rgb="FFD9D9D9"/></right>
      <top style="thin"><color rgb="FFD9D9D9"/></top>
      <bottom style="thin"><color rgb="FFD9D9D9"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>
'@

$outDir = [System.IO.Path]::GetDirectoryName($OutputPath)
if (-not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}
$tmpPath = "$OutputPath.tmp.xlsx"
if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force }

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$zip = [System.IO.Compression.ZipFile]::Open($tmpPath, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $entries = @{
        "[Content_Types].xml"          = $contentTypesXml
        "_rels/.rels"                  = $relsXml
        "xl/workbook.xml"              = $workbookXml
        "xl/_rels/workbook.xml.rels"   = $workbookRelsXml
        "xl/styles.xml"                = $stylesXml
        "xl/sharedStrings.xml"         = $ssSb.ToString()
        "xl/worksheets/sheet1.xml"     = $sheet1Xml
        "xl/worksheets/sheet2.xml"     = $sheet2Xml
    }
    foreach ($kv in $entries.GetEnumerator()) {
        $e = $zip.CreateEntry($kv.Key, [System.IO.Compression.CompressionLevel]::Optimal)
        $sw = New-Object System.IO.StreamWriter($e.Open(), $utf8NoBom)
        $sw.Write($kv.Value)
        $sw.Close()
    }
} finally {
    $zip.Dispose()
}

Move-Item -LiteralPath $tmpPath -Destination $OutputPath -Force
Write-Host "Đã xuất thành công file Excel: $OutputPath"
