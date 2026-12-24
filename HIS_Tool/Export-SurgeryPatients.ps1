[CmdletBinding()]
param(
    [int]$BedRoomId = 40,
    [long]$FromTime = 20260101000000,
    [long]$ToTime = 20260131235959,
    [string]$OutputPath = "C:\Users\backup\Documents\DS_BN_PhauThuat_KHX_NoiSoi_ThayKhop_NgoaiCT_01_2026.xlsx",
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

function Invoke-MosGet {
    param($Session, [string]$UriPath, [hashtable]$Filter, [int]$Start = 0, [int]$Limit = 500)
    $mosUri = [string]$Session.Config.MosBaseUri
    $payload = @{ CommonParam = @{ Start = $Start; Limit = $Limit }; ApiData = $Filter }
    $json = $payload | ConvertTo-Json -Depth 10 -Compress
    $b64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($json))
    $enc = [Uri]::EscapeDataString($b64)
    $url = "$($mosUri.TrimEnd('/'))/$($UriPath.TrimStart('/'))?param=$enc"
    return Invoke-RestMethod -Uri $url -Method Get -Headers @{
        TokenCode       = $Session.TokenCode
        ApplicationCode = $Session.Config.ApplicationCode
    } -TimeoutSec 30
}

function Get-SurgeryCategories {
    param([string]$ServiceName, [string]$RealMethodName, [string]$MethodName)
    $cats = New-Object System.Collections.Generic.List[string]
    $combined = ConvertTo-NormalizedText -Text (@($ServiceName, $RealMethodName, $MethodName) -join " | ")

    if ($combined -match '(\bkhx\b|ket hop xuong)' -and $combined -notmatch '(rut dinh|thao phuong tien|thao nep|thao vit)') {
        [void]$cats.Add("Kết hợp xương")
    }
    if ($combined -match 'noi soi') {
        [void]$cats.Add("Nội soi")
    }
    if ($combined -match 'thay\s+(toan bo\s+|ban phan\s+)?khop') {
        [void]$cats.Add("Thay khớp")
    }
    return $cats.ToArray()
}

# 1. Fetch BedRoom patients, PT SereServ, SereServPttt, ServiceReq
$config = Get-HisToolConfig
$session = Connect-HisAcs -Username $Username -Password $Password -Config $config

$treatMap = @{}
$ptList = New-Object System.Collections.Generic.List[object]
$ptttMap = @{}
$reqMap = @{}

try {
    # 1a. BedRoom entries
    $start = 0
    $limit = 500
    $brCount = 0
    while ($true) {
        $brResp = Invoke-MosGet -Session $session -UriPath "api/HisTreatmentBedRoom/GetLView" -Filter @{
            BED_ROOM_ID   = $BedRoomId
            ADD_TIME_FROM = $FromTime
            ADD_TIME_TO   = $ToTime
        } -Start $start -Limit $limit
        if (-not $brResp -or -not $brResp.Success) { throw "Lỗi gọi api/HisTreatmentBedRoom/GetLView" }
        $batch = @(if ($brResp.Data) { $brResp.Data })
        if ($batch.Count -eq 0) { break }
        $brCount += $batch.Count
        foreach ($row in $batch) {
            $tid = [string](Get-SafeProp $row "TREATMENT_ID")
            $addT = [long](Get-SafeProp $row "ADD_TIME")
            if (-not $treatMap.ContainsKey($tid)) {
                $treatMap[$tid] = [PSCustomObject]@{
                    Row          = $row
                    EarliestAdd  = $addT
                }
            } else {
                if ($addT -lt $treatMap[$tid].EarliestAdd) {
                    $treatMap[$tid].EarliestAdd = $addT
                }
                # Prefer row with larger ID/OUT_TIME for latest clinical summary
                if ([long](Get-SafeProp $row "ID") -gt [long](Get-SafeProp $treatMap[$tid].Row "ID")) {
                    $treatMap[$tid].Row = $row
                }
            }
        }
        if ($batch.Count -lt $limit) { break }
        $start += $limit
    }
    Write-Host "Tổng lượt vào buồng: $brCount | Số hồ sơ điều trị duy nhất: $($treatMap.Count)"

    # 1b. Query HIS_SERE_SERV for PT (TDL_SERVICE_TYPE_ID = 11, HAS_EXECUTE = true)
    $treatIds = @($treatMap.Keys | ForEach-Object { [long]$_ })
    for ($i = 0; $i -lt $treatIds.Count; $i += 50) {
        $end = [Math]::Min($i + 49, $treatIds.Count - 1)
        $chunk = @($treatIds[$i..$end])
        $ssResp = Invoke-MosGet -Session $session -UriPath "api/HisSereServ/Get" -Filter @{
            TREATMENT_IDs       = $chunk
            TDL_SERVICE_TYPE_ID = 11
            HAS_EXECUTE         = $true
        } -Start 0 -Limit 1000
        if (-not $ssResp -or -not $ssResp.Success) { throw "Lỗi gọi api/HisSereServ/Get" }
        foreach ($ss in @(if ($ssResp.Data) { $ssResp.Data })) {
            $isNoExec = Get-SafeProp $ss "IS_NO_EXECUTE"
            if ($null -eq $isNoExec -or [int]$isNoExec -eq 0) {
                [void]$ptList.Add($ss)
            }
        }
    }
    Write-Host "Tổng dịch vụ PT (HAS_EXECUTE=true, không hủy): $($ptList.Count)"

    # 1c. Fetch HisSereServPttt and HisServiceReq in batches of 50
    $ssIds = @($ptList | ForEach-Object { [long](Get-SafeProp $_ "ID") } | Select-Object -Unique)
    for ($i = 0; $i -lt $ssIds.Count; $i += 50) {
        $end = [Math]::Min($i + 49, $ssIds.Count - 1)
        $chunk = @($ssIds[$i..$end])
        $pResp = Invoke-MosGet -Session $session -UriPath "api/HisSereServPttt/GetView" -Filter @{ SERE_SERV_IDs = $chunk } -Start 0 -Limit 500
        if (-not $pResp -or -not $pResp.Success) { throw "Lỗi gọi api/HisSereServPttt/GetView" }
        foreach ($p in @(if ($pResp.Data) { $pResp.Data })) {
            $ptttMap[[string](Get-SafeProp $p "SERE_SERV_ID")] = $p
        }
    }

    $reqIds = @($ptList | ForEach-Object { [long](Get-SafeProp $_ "SERVICE_REQ_ID") } | Select-Object -Unique)
    for ($i = 0; $i -lt $reqIds.Count; $i += 50) {
        $end = [Math]::Min($i + 49, $reqIds.Count - 1)
        $chunk = @($reqIds[$i..$end])
        $rResp = Invoke-MosGet -Session $session -UriPath "api/HisServiceReq/Get" -Filter @{ IDs = $chunk } -Start 0 -Limit 500
        if (-not $rResp -or -not $rResp.Success) { throw "Lỗi gọi api/HisServiceReq/Get" }
        foreach ($rq in @(if ($rResp.Data) { $rResp.Data })) {
            $reqMap[[string](Get-SafeProp $rq "ID")] = $rq
        }
    }
}
finally {
    Disconnect-HisAcs -Session $session
    Write-Host "Đã đăng xuất ACS."
}

# 2. Filter matching surgery records (STT_ID in 2,3 and in 3 target categories)
$matchedEvents = New-Object System.Collections.Generic.List[object]
$excludedNotExecuted = 0

foreach ($ss in $ptList) {
    $ssId = [string](Get-SafeProp $ss "ID")
    $reqId = [string](Get-SafeProp $ss "SERVICE_REQ_ID")
    $tid = [string](Get-SafeProp $ss "TDL_TREATMENT_ID")

    $rq = if ($reqMap.ContainsKey($reqId)) { $reqMap[$reqId] } else { $null }
    $sttId = if ($rq) { [int](Get-SafeProp $rq "SERVICE_REQ_STT_ID") } else { 0 }

    $pttt = if ($ptttMap.ContainsKey($ssId)) { $ptttMap[$ssId] } else { $null }
    $svcName = ([string](Get-SafeProp $ss "TDL_SERVICE_NAME")).Trim()
    $realMethod = if ($pttt) { ([string](Get-SafeProp $pttt "REAL_PTTT_METHOD_NAME")).Trim() } else { "" }
    $ptttMethod = if ($pttt) { ([string](Get-SafeProp $pttt "PTTT_METHOD_NAME")).Trim() } else { "" }

    $cats = @(Get-SurgeryCategories -ServiceName $svcName -RealMethodName $realMethod -MethodName $ptttMethod)
    if ($cats.Count -eq 0) { continue }

    if ($sttId -notin @(2, 3)) {
        $excludedNotExecuted++
        Write-Host "  Bỏ qua chưa thực hiện (STT=$sttId): $svcName (TreatmentID=$tid)"
        continue
    }

    $startT = if ($rq -and (Get-SafeProp $rq "START_TIME")) {
        [long](Get-SafeProp $rq "START_TIME")
    } else {
        [long](Get-SafeProp $ss "TDL_INTRUCTION_TIME")
    }
    $ptttGroup = if ($pttt) { ([string](Get-SafeProp $pttt "PTTT_GROUP_NAME")).Trim() } else { "" }
    $execUser = if ($rq) { ([string](Get-SafeProp $rq "EXECUTE_USERNAME")).Trim() } else { "" }

    $trInfo = $treatMap[$tid]
    $brRow = $trInfo.Row

    [void]$matchedEvents.Add([PSCustomObject]@{
        PatientKey    = ([string](Get-SafeProp $brRow "TDL_PATIENT_CODE")).Trim()
        PatientCode   = ([string](Get-SafeProp $brRow "TDL_PATIENT_CODE")).Trim()
        TreatmentCode = ([string](Get-SafeProp $brRow "TREATMENT_CODE")).Trim()
        HoTen         = ([string](Get-SafeProp $brRow "TDL_PATIENT_NAME")).Trim()
        NgaySinh      = Format-HisTime -TimeValue (Get-SafeProp $brRow "TDL_PATIENT_DOB") -Mode "Date"
        GioiTinh      = ([string](Get-SafeProp $brRow "TDL_PATIENT_GENDER_NAME")).Trim()
        CCCD          = ([string](Get-SafeProp $brRow "TDL_PATIENT_CCCD_NUMBER")).Trim()
        SDT           = ([string](Get-SafeProp $brRow "TDL_PATIENT_PHONE")).Trim()
        DiaChi        = ([string](Get-SafeProp $brRow "TDL_PATIENT_ADDRESS")).Trim()
        SoTheBHYT     = ([string](Get-SafeProp $brRow "TDL_HEIN_CARD_NUMBER")).Trim()
        VaoBuong      = Format-HisTime -TimeValue $trInfo.EarliestAdd -Mode "DateTime"
        VaoVien       = Format-HisTime -TimeValue (Get-SafeProp $brRow "IN_TIME") -Mode "DateTime"
        RaVien        = Format-HisTime -TimeValue (Get-SafeProp $brRow "OUT_TIME") -Mode "DateTime"
        ChanDoan      = (Format-Icd -RowObj $brRow)
        Categories    = $cats
        ServiceName   = $svcName
        PtttGroup     = $ptttGroup
        StartTimeNum  = $startT
        StartTimeStr  = Format-HisTime -TimeValue $startT -Mode "DateTime"
        ExecuteUser   = $execUser
    })
}

Write-Host "Tổng lượt PT khớp 3 nhóm (đã thực hiện): $($matchedEvents.Count) | Đã loại do chưa thực hiện (STT!=2,3): $excludedNotExecuted"

function Build-DedupPatientRows {
    param(
        [object[]]$Events,
        [string]$FilterCategory = ""
    )
    $filtered = if ([string]::IsNullOrWhiteSpace($FilterCategory)) {
        $Events
    } else {
        @($Events | Where-Object { $_.Categories -contains $FilterCategory })
    }

    $grouped = @($filtered | Group-Object PatientKey)
    $out = New-Object System.Collections.Generic.List[object]
    foreach ($g in $grouped) {
        $sorted = @($g.Group | Sort-Object StartTimeNum, TreatmentCode)
        $first = $sorted[0]
        $last = $sorted[-1]

        $catList = New-Object System.Collections.Generic.List[string]
        $svcList = New-Object System.Collections.Generic.List[string]
        $grpList = New-Object System.Collections.Generic.List[string]
        $docList = New-Object System.Collections.Generic.List[string]
        $tcList  = New-Object System.Collections.Generic.List[string]

        foreach ($ev in $sorted) {
            foreach ($c in $ev.Categories) {
                if ([string]::IsNullOrWhiteSpace($FilterCategory) -or $c -eq $FilterCategory) {
                    if (-not $catList.Contains($c)) { [void]$catList.Add($c) }
                }
            }
            if (-not $svcList.Contains($ev.ServiceName)) { [void]$svcList.Add($ev.ServiceName) }
            if (-not [string]::IsNullOrWhiteSpace($ev.PtttGroup) -and -not $grpList.Contains($ev.PtttGroup)) { [void]$grpList.Add($ev.PtttGroup) }
            if (-not [string]::IsNullOrWhiteSpace($ev.ExecuteUser) -and -not $docList.Contains($ev.ExecuteUser)) { [void]$docList.Add($ev.ExecuteUser) }
            if (-not $tcList.Contains($ev.TreatmentCode)) { [void]$tcList.Add($ev.TreatmentCode) }
        }

        [void]$out.Add([PSCustomObject]@{
            SortTime      = $first.StartTimeNum
            NhomPT        = ($catList -join ", ")
            TenPT         = ($svcList -join "; ")
            LoaiPT        = ($grpList -join ", ")
            ThoiGianPT    = $first.StartTimeStr
            BacSiPT       = ($docList -join ", ")
            PatientCode   = $last.PatientCode
            TreatmentCode = ($tcList -join ", ")
            HoTen         = $last.HoTen
            NgaySinh      = $last.NgaySinh
            GioiTinh      = $last.GioiTinh
            CCCD          = $last.CCCD
            SDT           = $last.SDT
            DiaChi        = $last.DiaChi
            SoTheBHYT     = $last.SoTheBHYT
            VaoBuong      = $first.VaoBuong
            VaoVien       = $last.VaoVien
            RaVien        = $last.RaVien
            ChanDoan      = $last.ChanDoan
        })
    }
    return @($out | Sort-Object SortTime, TreatmentCode)
}

$rowsAll      = @(Build-DedupPatientRows -Events $matchedEvents.ToArray())
$rowsKhx      = @(Build-DedupPatientRows -Events $matchedEvents.ToArray() -FilterCategory "Kết hợp xương")
$rowsNoiSoi   = @(Build-DedupPatientRows -Events $matchedEvents.ToArray() -FilterCategory "Nội soi")
$rowsThayKhop = @(Build-DedupPatientRows -Events $matchedEvents.ToArray() -FilterCategory "Thay khớp")

Write-Host "Sau lọc trùng theo BN -> Tổng hợp: $($rowsAll.Count) | Kết hợp xương: $($rowsKhx.Count) | Nội soi: $($rowsNoiSoi.Count) | Thay khớp: $($rowsThayKhop.Count)"

# 3. Export 4-sheet XLSX
$sharedList = New-Object System.Collections.Generic.List[string]
$sharedMap = New-Object 'System.Collections.Generic.Dictionary[string,int]'
$script:TotalStringRefs = 0

function Add-SharedString {
    param([AllowEmptyString()][string]$Text)
    if ($null -eq $Text) { $Text = "" }
    $script:TotalStringRefs++
    if ($sharedMap.ContainsKey($Text)) { return $sharedMap[$Text] }
    $idx = $sharedList.Count
    [void]$sharedList.Add($Text)
    $sharedMap[$Text] = $idx
    return $idx
}

$cols = @(
    @{ Header = "STT"; Key = "_STT"; Width = 6; Type = "Number"; Align = "Center"; Wrap = $false },
    @{ Header = "Nhóm phẫu thuật"; Key = "NhomPT"; Width = 18; Type = "String"; Align = "Center"; Wrap = $true },
    @{ Header = "Tên phẫu thuật"; Key = "TenPT"; Width = 44; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Loại PT"; Key = "LoaiPT"; Width = 10; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Thời gian PT"; Key = "ThoiGianPT"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Bác sĩ thực hiện"; Key = "BacSiPT"; Width = 22; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Mã bệnh nhân (PATIENT_CODE)"; Key = "PatientCode"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Mã điều trị (TREATMENT_CODE)"; Key = "TreatmentCode"; Width = 17; Type = "String"; Align = "Center"; Wrap = $true },
    @{ Header = "Họ và tên"; Key = "HoTen"; Width = 24; Type = "String"; Align = "Left"; Wrap = $false },
    @{ Header = "Ngày sinh"; Key = "NgaySinh"; Width = 13; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Giới tính"; Key = "GioiTinh"; Width = 10; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "CCCD"; Key = "CCCD"; Width = 16; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "SĐT"; Key = "SDT"; Width = 14; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Địa chỉ"; Key = "DiaChi"; Width = 36; Type = "String"; Align = "Left"; Wrap = $true },
    @{ Header = "Số thẻ BHYT"; Key = "SoTheBHYT"; Width = 19; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Vào buồng"; Key = "VaoBuong"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Vào viện"; Key = "VaoVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Ra viện"; Key = "RaVien"; Width = 18; Type = "String"; Align = "Center"; Wrap = $false },
    @{ Header = "Chẩn đoán (ICD)"; Key = "ChanDoan"; Width = 42; Type = "String"; Align = "Left"; Wrap = $true }
)

function Build-SheetXml {
    param([object[]]$Rows, [switch]$Selected)
    $colCount = $cols.Count
    $lastCol = Get-ColLetters -Index $colCount
    $totalRows = 1 + $Rows.Count
    $selAttr = if ($Selected) { 'tabSelected="1" ' } else { '' }

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append("<dimension ref=`"A1:$lastCol$totalRows`"/>")
    [void]$sb.Append("<sheetViews><sheetView ${selAttr}workbookViewId=`"0`"><pane ySplit=`"1`" topLeftCell=`"A2`" activePane=`"bottomLeft`" state=`"frozen`"/></sheetView></sheetViews>")
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="20"/>')
    [void]$sb.Append('<cols>')
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        [void]$sb.Append("<col min=`"$($ci + 1)`" max=`"$($ci + 1)`" width=`"$($cols[$ci].Width)`" customWidth=`"1`"/>")
    }
    [void]$sb.Append('</cols><sheetData>')

    [void]$sb.Append('<row r="1" ht="28" customHeight="1">')
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $ref = "$(Get-ColLetters ($ci + 1))1"
        $idx = Add-SharedString -Text $cols[$ci].Header
        [void]$sb.Append("<c r=`"$ref`" s=`"1`" t=`"s`"><v>$idx</v></c>")
    }
    [void]$sb.Append('</row>')

    for ($ri = 0; $ri -lt $Rows.Count; $ri++) {
        $rowObj = $Rows[$ri]
        $rowNum = $ri + 2
        $isAlt = (($rowNum % 2) -eq 1)
        [void]$sb.Append("<row r=`"$rowNum`">")
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            $colSpec = $cols[$ci]
            $ref = "$(Get-ColLetters ($ci + 1))$rowNum"
            $val = if ($colSpec.Key -eq "_STT") { $ri + 1 } else { Get-SafeProp $rowObj $colSpec.Key }
            $styleId = if ($colSpec.Align -eq "Center") { if ($isAlt) { 7 } else { 6 } } elseif ($colSpec.Wrap) { if ($isAlt) { 5 } else { 4 } } else { if ($isAlt) { 3 } else { 2 } }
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
    [void]$sb.Append("</sheetData><autoFilter ref=`"A1:$lastCol$totalRows`"/></worksheet>")
    return $sb.ToString()
}

$s1Xml = Build-SheetXml -Rows $rowsAll -Selected
$s2Xml = Build-SheetXml -Rows $rowsKhx
$s3Xml = Build-SheetXml -Rows $rowsNoiSoi
$s4Xml = Build-SheetXml -Rows $rowsThayKhop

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
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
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
    <sheet name="TongHop_DaLoc" sheetId="1" r:id="rId1"/>
    <sheet name="KetHopXuong" sheetId="2" r:id="rId2"/>
    <sheet name="NoiSoi" sheetId="3" r:id="rId3"/>
    <sheet name="ThayKhop" sheetId="4" r:id="rId4"/>
  </sheets>
</workbook>
'@

$workbookRelsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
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

$tmpPath = "$OutputPath.tmp.xlsx"
if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force }
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$zip = [System.IO.Compression.ZipFile]::Open($tmpPath, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $entries = @{
        "[Content_Types].xml"        = $contentTypesXml
        "_rels/.rels"                = $relsXml
        "xl/workbook.xml"            = $workbookXml
        "xl/_rels/workbook.xml.rels" = $workbookRelsXml
        "xl/styles.xml"              = $stylesXml
        "xl/sharedStrings.xml"       = $ssSb.ToString()
        "xl/worksheets/sheet1.xml"   = $s1Xml
        "xl/worksheets/sheet2.xml"   = $s2Xml
        "xl/worksheets/sheet3.xml"   = $s3Xml
        "xl/worksheets/sheet4.xml"   = $s4Xml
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
