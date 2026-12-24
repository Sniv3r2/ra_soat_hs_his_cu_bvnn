[CmdletBinding()]
param(
    [string]$WorkbookPath = "C:\Users\backup\Documents\ds cuoi.xlsx",
    [string]$DataRoot = "C:\Users\backup\Documents\data",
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

if (-not (Test-Path -LiteralPath $WorkbookPath)) {
    throw "Không tìm thấy file Excel: $WorkbookPath"
}

$backupPath = [System.IO.Path]::Combine(
    [System.IO.Path]::GetDirectoryName($WorkbookPath),
    ([System.IO.Path]::GetFileNameWithoutExtension($WorkbookPath) + ".backup.xlsx")
)
if (-not (Test-Path -LiteralPath $backupPath)) {
    Copy-Item -LiteralPath $WorkbookPath -Destination $backupPath -Force
    Write-Host "Đã tạo bản sao lưu gốc: $backupPath"
}

function Get-ColIndex {
    param([string]$ColLetters)
    $sum = 0
    foreach ($ch in $ColLetters.ToCharArray()) {
        $sum = $sum * 26 + ([int][char]$ch - [int][char]'A' + 1)
    }
    return $sum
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

function Get-SiText {
    param([System.Xml.XmlElement]$SiNode)
    if ($null -eq $SiNode) { return "" }
    $sb = New-Object System.Text.StringBuilder
    foreach ($tNode in $SiNode.SelectNodes(".//*[local-name()='t']")) {
        [void]$sb.Append($tNode.InnerText)
    }
    return $sb.ToString()
}

function Split-SlashPair {
    param([string]$Value)
    if ([string]::IsNullOrWhiteSpace($Value)) { return @("", "") }
    $parts = $Value -split '\s+/\s+', 2
    if ($parts.Count -eq 1) {
        $parts = $Value -split '\s*/\s*', 2
    }
    if ($parts.Count -eq 1) { return @($parts[0].Trim(), "") }
    return @($parts[0].Trim(), $parts[1].Trim())
}

function Test-NamesCompatible {
    param([string]$ExcelName, [string]$HisName)
    $a = ConvertTo-NormalizedText -Text $ExcelName
    $b = ConvertTo-NormalizedText -Text $HisName
    if ([string]::IsNullOrWhiteSpace($a) -or [string]::IsNullOrWhiteSpace($b)) { return $false }
    if ($a -eq $b -or $a.Contains($b) -or $b.Contains($a)) { return $true }
    $wa = @($a -split '\s+')
    $wb = @($b -split '\s+')
    if ($wa.Count -ge 2 -and $wb.Count -ge 2) {
        if ($wa[-1] -eq $wb[-1] -and $wa[0] -eq $wb[0]) { return $true }
    }
    return $false
}

# 1. Read original workbook XML
$zipIn = [System.IO.Compression.ZipFile]::OpenRead($WorkbookPath)
try {
    $srSs = New-Object System.IO.StreamReader($zipIn.GetEntry("xl/sharedStrings.xml").Open(), [System.Text.Encoding]::UTF8)
    $ssXmlText = $srSs.ReadToEnd(); $srSs.Close()

    $srS1 = New-Object System.IO.StreamReader($zipIn.GetEntry("xl/worksheets/sheet1.xml").Open(), [System.Text.Encoding]::UTF8)
    $s1XmlText = $srS1.ReadToEnd(); $srS1.Close()
} finally {
    $zipIn.Dispose()
}

[xml]$ssDoc = $ssXmlText
$ssNs = New-Object System.Xml.XmlNamespaceManager($ssDoc.NameTable)
$ssNs.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

$sharedList = New-Object System.Collections.Generic.List[string]
$sharedMap = New-Object 'System.Collections.Generic.Dictionary[string,int]'
$siNodes = $ssDoc.SelectNodes("//x:sst/x:si", $ssNs)
for ($i = 0; $i -lt $siNodes.Count; $i++) {
    $txt = Get-SiText -SiNode $siNodes[$i]
    [void]$sharedList.Add($txt)
    if (-not $sharedMap.ContainsKey($txt)) {
        $sharedMap[$txt] = $i
    }
}

function Get-OrAddSharedStringIndex {
    param([string]$Text)
    if ($null -eq $Text) { $Text = "" }
    if ($sharedMap.ContainsKey($Text)) {
        return $sharedMap[$Text]
    }
    $idx = $sharedList.Count
    [void]$sharedList.Add($Text)
    $sharedMap[$Text] = $idx

    $si = $ssDoc.CreateElement("si", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    $t = $ssDoc.CreateElement("t", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    if ($Text.StartsWith(" ") -or $Text.EndsWith(" ")) {
        $attr = $ssDoc.CreateAttribute("xml", "space", "http://www.w3.org/XML/1998/namespace")
        $attr.Value = "preserve"
        [void]$t.Attributes.Append($attr)
    }
    $t.InnerText = $Text
    [void]$si.AppendChild($t)
    [void]$ssDoc.DocumentElement.AppendChild($si)
    return $idx
}

[xml]$s1Doc = $s1XmlText
$s1Ns = New-Object System.Xml.XmlNamespaceManager($s1Doc.NameTable)
$s1Ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

function Get-CellValue {
    param([System.Xml.XmlElement]$Cell)
    if ($null -eq $Cell) { return "" }
    $t = $Cell.GetAttribute("t")
    $vNode = $Cell.SelectSingleNode("x:v", $s1Ns)
    if ($null -eq $vNode) { return "" }
    $raw = $vNode.InnerText
    if ($t -eq "s") {
        $idx = [int]$raw
        if ($idx -ge 0 -and $idx -lt $sharedList.Count) { return $sharedList[$idx] }
    }
    return $raw
}

# Build lookup of existing rows
$oldRowMap = @{}
foreach ($rNode in $s1Doc.SelectNodes("//x:sheetData/x:row", $s1Ns)) {
    $rn = [int]$rNode.GetAttribute("r")
    $oldRowMap[$rn] = $rNode
}

function Get-OldCellText {
    param([int]$RowNum, [string]$ColLetters)
    if (-not $oldRowMap.ContainsKey($RowNum)) { return "" }
    $c = $oldRowMap[$RowNum].SelectSingleNode("x:c[@r='$ColLetters$RowNum']", $s1Ns)
    return (Get-CellValue -Cell $c)
}

# Detect columns B..AU (2..47)
$patientCols = @()
for ($ci = 2; $ci -le 47; $ci++) {
    $colL = Get-ColLetters -Index $ci
    $bnLabel = Get-OldCellText -RowNum 1 -ColLetters $colL
    $rawCode = Get-OldCellText -RowNum 2 -ColLetters $colL
    $rawName = Get-OldCellText -RowNum 3 -ColLetters $colL
    if (-not [string]::IsNullOrWhiteSpace($rawCode) -or -not [string]::IsNullOrWhiteSpace($rawName)) {
        $patientCols += [PSCustomObject]@{
            ColIndex   = $ci
            ColLetters = $colL
            BnLabel    = $bnLabel
            RawCode    = $rawCode.Trim()
            ExcelName  = $rawName.Trim()
            OldRow6    = (Get-OldCellText -RowNum 6 -ColLetters $colL)
            OldRow7    = (Get-OldCellText -RowNum 7 -ColLetters $colL)
            OldRow8    = (Get-OldCellText -RowNum 8 -ColLetters $colL)
            OldRow10   = (Get-OldCellText -RowNum 10 -ColLetters $colL)
            OldRow11   = (Get-OldCellText -RowNum 11 -ColLetters $colL)
        }
    }
}

Write-Host "Đã đọc $($patientCols.Count) cột bệnh nhân từ '$WorkbookPath'."

if (-not (Test-Path -LiteralPath $DataRoot)) {
    New-Item -ItemType Directory -Path $DataRoot -Force | Out-Null
}

$config = Get-HisToolConfig
$defaultKeywords = Get-DefaultPdfKeywords
$session = Connect-HisAcs -Username $Username -Password $Password -Config $config

$colResults = @{}
$reportRows = New-Object System.Collections.Generic.List[object]
$usedFolders = New-Object 'System.Collections.Generic.Dictionary[string,string]'

try {
    foreach ($pc in $patientCols) {
        $colL = $pc.ColLetters
        $rawCode = $pc.RawCode

        $oldDobGender = Split-SlashPair -Value $pc.OldRow6
        $oldInOut = Split-SlashPair -Value $pc.OldRow10

        $vals = [ordered]@{
            HoTen         = $pc.ExcelName
            PatientCode   = ""
            TreatmentCode = ""
            NgaySinh      = $oldDobGender[0]
            GioiTinh      = $oldDobGender[1]
            CCCD          = ""
            SDT           = $pc.OldRow7.Trim()
            DiaChi        = $pc.OldRow8.Trim()
            SoVaoVien     = ""
            SoLuuTru      = ""
            VaoVien       = $oldInOut[0]
            RaVien        = $oldInOut[1]
            ChanDoan      = $pc.OldRow11.Trim()
        }

        $status = ""
        $diffs = New-Object System.Collections.Generic.List[string]
        $matchedPdf = 0
        $downloadedPdf = 0
        $totalEmr = 0
        $failedList = @()
        $patientFolder = ""

        $summary = $null
        try {
            $summary = Get-HisPatientSummary -Session $session -TreatmentCode $rawCode
        } catch {
            $status = "NOT_IN_HIS"
        }

        if ($null -ne $summary) {
            if (-not (Test-NamesCompatible -ExcelName $pc.ExcelName -HisName $summary.HoTen)) {
                $status = "NAME_MISMATCH (Excel='$($pc.ExcelName)' vs HIS='$($summary.HoTen)')"
                Write-Warning "$($pc.BnLabel) ($rawCode): $status"
            } else {
                $status = "OK"

                # Track corrections / diffs before overwriting
                if ((ConvertTo-NormalizedText $pc.ExcelName) -ne (ConvertTo-NormalizedText $summary.HoTen)) {
                    [void]$diffs.Add("Tên: '$($pc.ExcelName)' -> '$($summary.HoTen)'")
                }
                if ($oldDobGender[0] -and ($oldDobGender[0] -ne $summary.NgaySinh)) {
                    [void]$diffs.Add("Ngày sinh: '$($oldDobGender[0])' -> '$($summary.NgaySinh)'")
                }
                if ($oldDobGender[1] -and ((ConvertTo-NormalizedText $oldDobGender[1]) -ne (ConvertTo-NormalizedText $summary.GioiTinh))) {
                    [void]$diffs.Add("Giới tính: '$($oldDobGender[1])' -> '$($summary.GioiTinh)'")
                }
                if ($pc.OldRow7.Trim() -and $summary.SDT -and (-not $summary.SDT.Contains($pc.OldRow7.Trim()))) {
                    [void]$diffs.Add("SĐT: '$($pc.OldRow7.Trim())' -> '$($summary.SDT)'")
                }
                if ($oldInOut[0] -and ($oldInOut[0] -ne $summary.VaoVien.Substring(0, [Math]::Min(10, $summary.VaoVien.Length)))) {
                    [void]$diffs.Add("Vào viện: '$($oldInOut[0])' -> '$($summary.VaoVien)'")
                }
                if ($oldInOut[1] -and ($oldInOut[1] -ne $summary.RaVien.Substring(0, [Math]::Min(10, $summary.RaVien.Length)))) {
                    [void]$diffs.Add("Ra viện: '$($oldInOut[1])' -> '$($summary.RaVien)'")
                }

                $vals.HoTen         = $summary.HoTen
                $vals.PatientCode   = $summary.PatientCode
                $vals.TreatmentCode = $summary.TreatmentCode
                $vals.NgaySinh      = $summary.NgaySinh
                $vals.GioiTinh      = $summary.GioiTinh
                $vals.CCCD          = $summary.CCCD
                $vals.SDT           = if (-not [string]::IsNullOrWhiteSpace($summary.SDT)) { $summary.SDT } else { $pc.OldRow7.Trim() }
                $vals.DiaChi        = if (-not [string]::IsNullOrWhiteSpace($summary.DiaChi)) { $summary.DiaChi } else { $pc.OldRow8.Trim() }
                $vals.SoVaoVien     = $summary.SoVaoVien
                $vals.SoLuuTru      = $summary.SoLuuTru
                $vals.VaoVien       = $summary.VaoVien
                $vals.RaVien        = $summary.RaVien
                $vals.ChanDoan      = if (-not [string]::IsNullOrWhiteSpace($summary.ChanDoan)) { $summary.ChanDoan } else { $pc.OldRow11.Trim() }

                # Save PDFs to C:\Users\backup\Documents\data\<ten_benh_nhan>
                $safeName = Get-SafeFileName -Name $summary.HoTen -MaxLength 80
                $folderKey = $safeName.ToLowerInvariant()
                if ($usedFolders.ContainsKey($folderKey) -and $usedFolders[$folderKey] -ne $summary.TreatmentCode) {
                    $safeName = "${safeName}_$($summary.TreatmentCode)"
                    $folderKey = $safeName.ToLowerInvariant()
                }
                $usedFolders[$folderKey] = $summary.TreatmentCode
                $patientFolder = Join-Path $DataRoot $safeName
                if (-not (Test-Path -LiteralPath $patientFolder)) {
                    New-Item -ItemType Directory -Path $patientFolder -Force | Out-Null
                }

                # Write ThongTinBenhNhan.txt
                $txtLines = @(
                    "Số thứ tự                 : $($pc.BnLabel)",
                    "Họ và tên                 : $($vals.HoTen)",
                    "Mã bệnh nhân (PATIENT_CODE)  : $($vals.PatientCode)",
                    "Mã điều trị (TREATMENT_CODE) : $($vals.TreatmentCode)",
                    "Ngày sinh                 : $($vals.NgaySinh)",
                    "Giới tính                 : $($vals.GioiTinh)",
                    "CCCD                      : $($vals.CCCD)",
                    "SĐT                       : $($vals.SDT)",
                    "Địa chỉ                   : $($vals.DiaChi)",
                    "Số vào viện               : $($vals.SoVaoVien)",
                    "Số lưu trữ                : $($vals.SoLuuTru)",
                    "Vào viện                  : $($vals.VaoVien)",
                    "Ra viện                   : $($vals.RaVien)",
                    "Chẩn đoán (ICD)           : $($vals.ChanDoan)"
                )
                $utf8Bom = New-Object System.Text.UTF8Encoding($true)
                [System.IO.File]::WriteAllLines((Join-Path $patientFolder "ThongTinBenhNhan.txt"), $txtLines, $utf8Bom)

                # Query EMR documents
                $emrUri = [string]$session.Config.EmrBaseUri
                $fssUri = [string]$session.Config.FssBaseUri
                $jDoc = (@{ CommonParam = @{ Start = 0; Limit = 200 }; ApiData = @{ TREATMENT_CODE__EXACT = $summary.TreatmentCode; IS_DELETE = $false } } | ConvertTo-Json -Depth 10 -Compress)
                $eDoc = [Uri]::EscapeDataString([Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($jDoc)))
                $docResp = Invoke-RestMethod -Uri "$($emrUri.TrimEnd('/'))/api/EmrDocument/GetView?param=$eDoc" -Method Get -Headers @{ TokenCode = $session.TokenCode; ApplicationCode = $session.Config.ApplicationCode } -TimeoutSec 30

                $allDocs = @(if ($docResp -and $docResp.Success -and $docResp.Data) {
                    $docResp.Data | Sort-Object CREATE_TIME
                })
                $totalEmr = $allDocs.Count
                $targetDocs = @($allDocs | Where-Object { Test-DocumentMatch -Document $_ -Keywords $defaultKeywords })
                $matchedPdf = $targetDocs.Count

                $failedTemp = New-Object System.Collections.Generic.List[string]
                foreach ($doc in $targetDocs) {
                    $docId = $doc.ID
                    $docCode = [string]$doc.DOCUMENT_CODE
                    $docName = [string]$doc.DOCUMENT_NAME
                    $lastUrl = [string]$doc.LAST_VERSION_URL
                    $fileName = "$(Get-SafeFileName $docCode 20)_$(Get-SafeFileName $docName 90).pdf"
                    $outPath = Join-Path $patientFolder $fileName

                    if (Test-PdfFile -Path $outPath) {
                        $downloadedPdf++
                        continue
                    }

                    $ok = $false
                    if (-not [string]::IsNullOrWhiteSpace($lastUrl)) {
                        $cleanUrl = $lastUrl.Replace('\', '/').TrimStart('/')
                        $fullUrl = if ($cleanUrl -match '^https?://') { $cleanUrl } else { "$($fssUri.TrimEnd('/'))/$cleanUrl" }
                        try {
                            Invoke-WebRequest -Uri $fullUrl -OutFile $outPath -UseBasicParsing -TimeoutSec 25
                            if (Test-PdfFile -Path $outPath) { $ok = $true }
                            else { Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue }
                        } catch {
                            Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
                        }
                    }

                    if (-not $ok) {
                        try {
                            $jPost = (@{ CommonParam = @{}; ApiData = @{ EmrDocumentViewFilter = @{ ID = $docId }; IsMerge = $false; IsView = $true } } | ConvertTo-Json -Depth 10 -Compress)
                            $dlResp = Invoke-RestMethod -Uri "$($emrUri.TrimEnd('/'))/api/EmrDocument/DownloadFile" -Method Post -Headers @{ TokenCode = $session.TokenCode; ApplicationCode = $session.Config.ApplicationCode } -ContentType "application/json; charset=utf-8" -Body ([System.Text.Encoding]::UTF8.GetBytes($jPost)) -TimeoutSec 30
                            if ($dlResp -and $dlResp.Success -and $dlResp.Data) {
                                $item = @($dlResp.Data)[0]
                                if ($item -and $item.Base64Data) {
                                    $bytes = [Convert]::FromBase64String([string]$item.Base64Data)
                                    [System.IO.File]::WriteAllBytes($outPath, $bytes)
                                    if (Test-PdfFile -Path $outPath) { $ok = $true }
                                    else { Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue }
                                }
                            }
                        } catch {
                            Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
                        }
                    }

                    if ($ok) { $downloadedPdf++ }
                    else { [void]$failedTemp.Add($docCode) }
                }
                $failedList = $failedTemp.ToArray()
            }
        }

        Write-Host ("[{0}] {1} ({2}) -> {3} | EMR={4}, Khớp={5}, Tải={6}" -f $pc.BnLabel, $vals.HoTen, $rawCode, $status, $totalEmr, $matchedPdf, $downloadedPdf)
        $colResults[$colL] = $vals
        [void]$reportRows.Add([PSCustomObject]@{
            BN            = $pc.BnLabel
            Col           = $colL
            RawCode       = $rawCode
            HoTen         = $vals.HoTen
            Status        = $status
            TotalEmr      = $totalEmr
            MatchedPdf    = $matchedPdf
            DownloadedPdf = $downloadedPdf
            FailedCodes   = ($failedList -join ",")
            Diffs         = ($diffs -join " | ")
            Folder        = $patientFolder
        })
    }
}
finally {
    Disconnect-HisAcs -Session $session
    Write-Host "Đã đăng xuất ACS."
}

# 2. Rebuild sheet1.xml with 15 header/patient rows + shifted rows 16..40
$mainNsUri = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$sheetData = $s1Doc.SelectSingleNode("//x:sheetData", $s1Ns)

# Update dimension A1:AU40
$dimNode = $s1Doc.SelectSingleNode("//x:dimension", $s1Ns)
if ($dimNode) { $dimNode.SetAttribute("ref", "A1:AU40") }

function New-TextCell {
    param(
        [string]$Ref,
        [string]$StyleId,
        [string]$TextValue
    )
    $c = $s1Doc.CreateElement("c", $mainNsUri)
    $c.SetAttribute("r", $Ref)
    $c.SetAttribute("s", $StyleId)
    if (-not [string]::IsNullOrEmpty($TextValue)) {
        $ssIdx = Get-OrAddSharedStringIndex -Text $TextValue
        $c.SetAttribute("t", "s")
        $v = $s1Doc.CreateElement("v", $mainNsUri)
        $v.InnerText = [string]$ssIdx
        [void]$c.AppendChild($v)
    }
    return $c
}

function New-DataRow {
    param(
        [int]$RowNum,
        [string]$Height,
        [string]$Label,
        [string]$FieldKey
    )
    $r = $s1Doc.CreateElement("row", $mainNsUri)
    $r.SetAttribute("r", [string]$RowNum)
    $r.SetAttribute("ht", $Height)
    $r.SetAttribute("customHeight", "1")

    [void]$r.AppendChild((New-TextCell -Ref "A$RowNum" -StyleId "2" -TextValue $Label))

    $dataStyle = if ($RowNum -eq 3) { "3" } elseif (($RowNum % 2) -eq 0) { "4" } else { "5" }
    foreach ($pc in $patientCols) {
        $colL = $pc.ColLetters
        $val = [string]$colResults[$colL][$FieldKey]
        [void]$r.AppendChild((New-TextCell -Ref "$colL$RowNum" -StyleId $dataStyle -TextValue $val))
    }
    return $r
}

$rowSpecs = @(
    @{ Row = 3;  Ht = "21.5"; Label = "Họ và tên"; Key = "HoTen" },
    @{ Row = 4;  Ht = "21.5"; Label = "Mã bệnh nhân (PATIENT_CODE)"; Key = "PatientCode" },
    @{ Row = 5;  Ht = "21.5"; Label = "Mã điều trị (TREATMENT_CODE)"; Key = "TreatmentCode" },
    @{ Row = 6;  Ht = "21.5"; Label = "Ngày sinh"; Key = "NgaySinh" },
    @{ Row = 7;  Ht = "21.5"; Label = "Giới tính"; Key = "GioiTinh" },
    @{ Row = 8;  Ht = "21.5"; Label = "CCCD"; Key = "CCCD" },
    @{ Row = 9;  Ht = "21.5"; Label = "SĐT"; Key = "SDT" },
    @{ Row = 10; Ht = "50.5"; Label = "Địa chỉ"; Key = "DiaChi" },
    @{ Row = 11; Ht = "21.5"; Label = "Số vào viện"; Key = "SoVaoVien" },
    @{ Row = 12; Ht = "21.5"; Label = "Số lưu trữ"; Key = "SoLuuTru" },
    @{ Row = 13; Ht = "21.5"; Label = "Vào viện"; Key = "VaoVien" },
    @{ Row = 14; Ht = "21.5"; Label = "Ra viện"; Key = "RaVien" },
    @{ Row = 15; Ht = "94.0"; Label = "Chẩn đoán (ICD_CODE - ICD_NAME, kèm bệnh phụ nếu có)"; Key = "ChanDoan" }
)

# Keep rows 1 and 2, prepare shifted old rows 12..36 -> 16..40
$row1Clone = $oldRowMap[1].CloneNode($true)
$row2Clone = $oldRowMap[2].CloneNode($true)
$shiftedRows = New-Object System.Collections.Generic.List[System.Xml.XmlElement]
for ($oldRn = 12; $oldRn -le 36; $oldRn++) {
    if (-not $oldRowMap.ContainsKey($oldRn)) { continue }
    $newRn = $oldRn + 4
    $cloned = $oldRowMap[$oldRn].CloneNode($true)
    $cloned.SetAttribute("r", [string]$newRn)
    foreach ($cNode in $cloned.SelectNodes("x:c", $s1Ns)) {
        $oldRef = $cNode.GetAttribute("r")
        if ($oldRef -match '^([A-Z]+)\d+$') {
            $cNode.SetAttribute("r", "$($Matches[1])$newRn")
        }
    }
    [void]$shiftedRows.Add($cloned)
}

$sheetData.RemoveAll()
[void]$sheetData.AppendChild($row1Clone)
[void]$sheetData.AppendChild($row2Clone)
foreach ($spec in $rowSpecs) {
    [void]$sheetData.AppendChild((New-DataRow -RowNum $spec.Row -Height $spec.Ht -Label $spec.Label -FieldKey $spec.Key))
}
foreach ($sr in $shiftedRows) {
    [void]$sheetData.AppendChild($sr)
}

# Update sharedStrings count/uniqueCount accurately
$s1StringCellCount = $s1Doc.SelectNodes("//x:c[@t='s']", $s1Ns).Count
$ssDoc.DocumentElement.SetAttribute("count", [string]$s1StringCellCount)
$ssDoc.DocumentElement.SetAttribute("uniqueCount", [string]$sharedList.Count)

# Write temp xlsx
$tmpPath = [System.IO.Path]::Combine(
    [System.IO.Path]::GetDirectoryName($WorkbookPath),
    ([System.IO.Path]::GetFileNameWithoutExtension($WorkbookPath) + ".tmp.xlsx")
)
if (Test-Path -LiteralPath $tmpPath) { Remove-Item -LiteralPath $tmpPath -Force }

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
$zipSrc = [System.IO.Compression.ZipFile]::OpenRead($WorkbookPath)
$zipDst = [System.IO.Compression.ZipFile]::Open($tmpPath, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    foreach ($entry in $zipSrc.Entries) {
        $newEntry = $zipDst.CreateEntry($entry.FullName, [System.IO.Compression.CompressionLevel]::Optimal)
        if ($entry.FullName -eq "xl/sharedStrings.xml") {
            $sw = New-Object System.IO.StreamWriter($newEntry.Open(), $utf8NoBom)
            $sw.Write($ssDoc.OuterXml)
            $sw.Close()
        } elseif ($entry.FullName -eq "xl/worksheets/sheet1.xml") {
            $sw = New-Object System.IO.StreamWriter($newEntry.Open(), $utf8NoBom)
            $sw.Write($s1Doc.OuterXml)
            $sw.Close()
        } else {
            $inStream = $entry.Open()
            $outStream = $newEntry.Open()
            $inStream.CopyTo($outStream)
            $outStream.Close()
            $inStream.Close()
        }
    }
} finally {
    $zipDst.Dispose()
    $zipSrc.Dispose()
}

# Validate temp xlsx before replacing original
$zipCheck = [System.IO.Compression.ZipFile]::OpenRead($tmpPath)
try {
    [xml]$chkS1 = (New-Object System.IO.StreamReader($zipCheck.GetEntry("xl/worksheets/sheet1.xml").Open(), [System.Text.Encoding]::UTF8)).ReadToEnd()
    [xml]$chkSs = (New-Object System.IO.StreamReader($zipCheck.GetEntry("xl/sharedStrings.xml").Open(), [System.Text.Encoding]::UTF8)).ReadToEnd()
    $chkNs = New-Object System.Xml.XmlNamespaceManager($chkS1.NameTable)
    $chkNs.AddNamespace("x", $mainNsUri)
    $rowCountCheck = $chkS1.SelectNodes("//x:sheetData/x:row", $chkNs).Count
    if ($rowCountCheck -ne 40) {
        throw "Kiểm tra file tạm thất bại: số hàng=$rowCountCheck (kỳ vọng 40)."
    }
} finally {
    $zipCheck.Dispose()
}

Move-Item -LiteralPath $tmpPath -Destination $WorkbookPath -Force
Write-Host "`n=== ĐÃ CẬP NHẬT THÀNH CÔNG '$WorkbookPath' (40 hàng, A1:AU40) ==="

$reportPath = Join-Path $DataRoot "Sync_Report.json"
$reportRows | ConvertTo-Json -Depth 4 | Out-File -LiteralPath $reportPath -Encoding UTF8
Write-Host "=== BÁO CÁO TỔNG HỢP ==="
$reportRows | Select-Object BN, RawCode, HoTen, Status, TotalEmr, MatchedPdf, DownloadedPdf, FailedCodes | Format-Table -AutoSize
Write-Host "`n=== CÁC BỆNH NHÂN CÓ SỬA ĐỔI SO VỚI FILE CŨ ==="
$reportRows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.Diffs) } | Select-Object BN, HoTen, Diffs | Format-Table -AutoSize -Wrap
