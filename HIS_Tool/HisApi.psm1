Set-StrictMode -Version Latest

function Get-HisToolConfig {
    [CmdletBinding()]
    param(
        [string]$ConfigPath = (Join-Path $PSScriptRoot "config.json")
    )
    if (-not (Test-Path -LiteralPath $ConfigPath)) {
        $defaultPath = Join-Path $PSScriptRoot "config.default.json"
        if (Test-Path -LiteralPath $defaultPath) {
            Copy-Item -LiteralPath $defaultPath -Destination $ConfigPath -Force
        } else {
            throw "Không tìm thấy file cấu hình: $ConfigPath"
        }
    }
    $raw = Get-Content -LiteralPath $ConfigPath -Raw -Encoding UTF8
    $cfg = $raw | ConvertFrom-Json
    $outDirVal = [string](Get-SafeProp $cfg "OutputDir")
    if ([string]::IsNullOrWhiteSpace($outDirVal)) {
        $fallbackOut = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "RaSoatHoSoEMR\Output"
        $cfg | Add-Member -NotePropertyName "OutputDir" -NotePropertyValue $fallbackOut -Force
    }
    return $cfg
}

function Save-HisToolConfig {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Config,
        [string]$ConfigPath = (Join-Path $PSScriptRoot "config.json")
    )
    $hisExeVal = Get-SafeProp $Config "HisExePath"
    $safe = [ordered]@{
        AcsBaseUri      = [string]$Config.AcsBaseUri
        MosBaseUri      = [string]$Config.MosBaseUri
        EmrBaseUri      = [string]$Config.EmrBaseUri
        FssBaseUri      = [string]$Config.FssBaseUri
        ApplicationCode = [string]$Config.ApplicationCode
        OutputDir       = [string]$Config.OutputDir
        LastUsername    = [string]$Config.LastUsername
        HisExePath      = if (-not [string]::IsNullOrWhiteSpace([string]$hisExeVal)) { [string]$hisExeVal } else { "c:\Users\backup\Downloads\2.51.0\2.51.0\HIS.exe" }
    }
    $json = $safe | ConvertTo-Json -Depth 5
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllText($ConfigPath, $json, $utf8Bom)
}

function ConvertTo-NormalizedText {
    [CmdletBinding()]
    param([AllowEmptyString()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return "" }
    $lower = $Text.ToLowerInvariant().Replace([char]0x0111, 'd')
    $formD = $lower.Normalize([System.Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $formD.ToCharArray()) {
        $cat = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch)
        if ($cat -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$sb.Append($ch)
        }
    }
    $plain = $sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
    $plain = $plain -replace 'x[\s\-]+quang', 'xquang'
    $plain = ($plain -replace '\s+', ' ').Trim()
    return $plain
}

function Format-HisTime {
    [CmdletBinding()]
    param(
        [AllowNull()]$TimeValue,
        [ValidateSet("Date", "DateTime")]
        [string]$Mode = "DateTime"
    )
    if ($null -eq $TimeValue) { return "" }
    $s = ([string]$TimeValue).Trim()
    if ([string]::IsNullOrWhiteSpace($s) -or $s -eq "0") { return "" }
    if ($s.Length -ge 8) {
        $yyyy = $s.Substring(0, 4)
        $mm = $s.Substring(4, 2)
        $dd = $s.Substring(6, 2)
        if ($Mode -eq "Date") {
            return "$dd/$mm/$yyyy"
        }
        if ($s.Length -ge 12) {
            $hh = $s.Substring(8, 2)
            $mi = $s.Substring(10, 2)
            return "$dd/$mm/$yyyy $hh`:$mi"
        }
        return "$dd/$mm/$yyyy"
    }
    return $s
}

function Format-TreatmentCode {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Code)
    $clean = $Code.Trim()
    if ([string]::IsNullOrWhiteSpace($clean)) { return "" }
    if ($clean -match '^\d+$' -and $clean.Length -lt 12) {
        return $clean.PadLeft(12, '0')
    }
    return $clean
}

function Get-SafeFileName {
    [CmdletBinding()]
    param(
        [AllowEmptyString()][string]$Name,
        [int]$MaxLength = 100
    )
    if ([string]::IsNullOrWhiteSpace($Name)) { return "Document" }
    $invalid = [System.IO.Path]::GetInvalidFileNameChars()
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $Name.ToCharArray()) {
        if ($invalid -contains $ch) { [void]$sb.Append('_') }
        else { [void]$sb.Append($ch) }
    }
    $res = ($sb.ToString() -replace '\s+', ' ').Trim()
    if ($res.Length -gt $MaxLength) {
        $res = $res.Substring(0, $MaxLength).Trim()
    }
    if ([string]::IsNullOrWhiteSpace($res)) { return "Document" }
    return $res
}

function Test-PdfFile {
    [CmdletBinding()]
    param([Parameter(Mandatory = $true)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return $false }
    $fi = Get-Item -LiteralPath $Path
    if ($fi.Length -lt 4) { return $false }
    $fs = [System.IO.File]::OpenRead($Path)
    try {
        $buf = New-Object byte[] 4
        $read = $fs.Read($buf, 0, 4)
        if ($read -lt 4) { return $false }
        $hdr = [System.Text.Encoding]::ASCII.GetString($buf)
        return ($hdr -eq "%PDF")
    } finally {
        $fs.Close()
    }
}

function Invoke-InventecGet {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$BaseUri,
        [Parameter(Mandatory = $true)][string]$UriPath,
        [hashtable]$Filter = @{},
        [int]$Start = 0,
        [int]$Limit = 200
    )
    $payload = @{
        CommonParam = @{ Start = $Start; Limit = $Limit }
        ApiData     = $Filter
    }
    $json = $payload | ConvertTo-Json -Depth 10 -Compress
    $b64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($json))
    $enc = [Uri]::EscapeDataString($b64)
    $url = "$($BaseUri.TrimEnd('/'))/$($UriPath.TrimStart('/'))?param=$enc"
    $headers = @{
        TokenCode       = $Session.TokenCode
        ApplicationCode = $Session.Config.ApplicationCode
    }
    return Invoke-RestMethod -Uri $url -Method Get -Headers $headers -TimeoutSec 30
}

function Invoke-InventecPost {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$BaseUri,
        [Parameter(Mandatory = $true)][string]$UriPath,
        [hashtable]$ApiData = @{}
    )
    $payload = @{
        CommonParam = @{}
        ApiData     = $ApiData
    }
    $json = $payload | ConvertTo-Json -Depth 10 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $url = "$($BaseUri.TrimEnd('/'))/$($UriPath.TrimStart('/'))"
    $headers = @{
        TokenCode       = $Session.TokenCode
        ApplicationCode = $Session.Config.ApplicationCode
    }
    return Invoke-RestMethod -Uri $url -Method Post -Headers $headers -ContentType "application/json; charset=utf-8" -Body $bytes -TimeoutSec 60
}

function Connect-HisAcs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$Username,
        [Parameter(Mandatory = $true)][string]$Password,
        $Config = $null
    )
    if ($null -eq $Config) {
        $Config = Get-HisToolConfig
    }
    $appCode = if ([string]::IsNullOrWhiteSpace($Config.ApplicationCode)) { "HIS" } else { [string]$Config.ApplicationCode }
    $raw = "$($appCode):$($Username.Trim()):$($Password)"
    $b64 = [Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes($raw))
    $loginUri = "$($Config.AcsBaseUri.TrimEnd('/'))/api/Token/Login"
    $resp = Invoke-RestMethod -Uri $loginUri -Method Get -Headers @{ Authorization = "Basic $b64" } -TimeoutSec 20
    if (-not $resp -or -not $resp.Success -or -not $resp.Data -or [string]::IsNullOrWhiteSpace($resp.Data.TokenCode)) {
        $msg = if ($resp -and $resp.Param -and $resp.Param.Messages) { ($resp.Param.Messages -join "; ") } else { "Sai tài khoản/mật khẩu hoặc không được cấp quyền." }
        throw "Đăng nhập ACS thất bại: $msg"
    }
    $userObj = Get-SafeProp $resp.Data "User"
    return @{
        TokenCode  = [string](Get-SafeProp $resp.Data "TokenCode")
        RenewCode  = [string](Get-SafeProp $resp.Data "RenewCode")
        LoginName  = [string](Get-SafeProp $userObj "LoginName")
        UserName   = [string](Get-SafeProp $userObj "UserName")
        ExpireTime = [string](Get-SafeProp $resp.Data "ExpireTime")
        Config     = $Config
    }
}

function Disconnect-HisAcs {
    [CmdletBinding()]
    param($Session)
    if ($null -eq $Session -or [string]::IsNullOrWhiteSpace($Session.TokenCode)) { return }
    $logoutUri = "$($Session.Config.AcsBaseUri.TrimEnd('/'))/api/Token/Logout"
    $headers = @{
        TokenCode       = $Session.TokenCode
        ApplicationCode = $Session.Config.ApplicationCode
    }
    try {
        Invoke-RestMethod -Uri $logoutUri -Method Post -Headers $headers -TimeoutSec 10 | Out-Null
    } catch {
        try {
            Invoke-RestMethod -Uri $logoutUri -Method Get -Headers $headers -TimeoutSec 10 | Out-Null
        } catch {}
    }
}

function Get-SafeProp {
    param(
        [AllowNull()]$Obj,
        [Parameter(Mandatory = $true)][string]$Name
    )
    if ($null -eq $Obj) { return $null }
    $prop = $Obj.PSObject.Properties[$Name]
    if ($null -eq $prop) { return $null }
    return $prop.Value
}

function Get-HisPatientSummary {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$TreatmentCode
    )
    $normCode = Format-TreatmentCode -Code $TreatmentCode
    if ([string]::IsNullOrWhiteSpace($normCode)) {
        throw "Mã hồ sơ không hợp lệ."
    }

    $mosUri = [string]$Session.Config.MosBaseUri
    $trResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisTreatment/GetView" -Filter @{
        TREATMENT_CODE__EXACT = $normCode
    } -Limit 5

    if (-not $trResp -or -not $trResp.Success -or -not $trResp.Data -or @($trResp.Data).Count -eq 0) {
        throw "Không tìm thấy hồ sơ điều trị '$normCode' trên MOS."
    }
    $t = @($trResp.Data)[0]

    $p = $null
    $patientIdVal = Get-SafeProp $t "PATIENT_ID"
    if ($patientIdVal) {
        $pResp = Invoke-InventecGet -Session $Session -BaseUri $mosUri -UriPath "api/HisPatient/GetView" -Filter @{
            ID = $patientIdVal
        } -Limit 2
        if ($pResp -and $pResp.Success -and $pResp.Data -and @($pResp.Data).Count -gt 0) {
            $p = @($pResp.Data)[0]
        }
    }

    $pName = Get-SafeProp $p "VIR_PATIENT_NAME"
    $tName = Get-SafeProp $t "TDL_PATIENT_NAME"
    $hoTen = if (-not [string]::IsNullOrWhiteSpace([string]$pName)) { [string]$pName } else { [string]$tName }
    $hoTen = $hoTen.Trim()

    $pCode = Get-SafeProp $p "PATIENT_CODE"
    $tCode = Get-SafeProp $t "TDL_PATIENT_CODE"
    $patientCode = if (-not [string]::IsNullOrWhiteSpace([string]$pCode)) { [string]$pCode } else { [string]$tCode }

    $pDob = Get-SafeProp $p "DOB"
    $tDob = Get-SafeProp $t "TDL_PATIENT_DOB"
    $dobRaw = if ($pDob) { $pDob } else { $tDob }
    $pNoDay = Get-SafeProp $p "IS_HAS_NOT_DAY_DOB"
    $hasNotDayDob = if ($null -ne $pNoDay) { [int]$pNoDay } else { 0 }
    $ngaySinh = if ($hasNotDayDob -eq 1 -and ([string]$dobRaw).Length -ge 4) {
        ([string]$dobRaw).Substring(0, 4)
    } else {
        Format-HisTime -TimeValue $dobRaw -Mode "Date"
    }

    $pGender = Get-SafeProp $p "GENDER_NAME"
    $tGender = Get-SafeProp $t "TDL_PATIENT_GENDER_NAME"
    $gioiTinh = if (-not [string]::IsNullOrWhiteSpace([string]$pGender)) { [string]$pGender } else { [string]$tGender }

    $cccd = ""
    foreach ($cand in @(
        (Get-SafeProp $p "CCCD_NUMBER"),
        (Get-SafeProp $t "TDL_PATIENT_CCCD_NUMBER"),
        (Get-SafeProp $p "CMND_NUMBER"),
        (Get-SafeProp $t "TDL_PATIENT_CMND_NUMBER")
    )) {
        if (-not [string]::IsNullOrWhiteSpace([string]$cand)) {
            $cccd = ([string]$cand).Trim()
            break
        }
    }

    $phones = New-Object System.Collections.Generic.List[string]
    foreach ($ph in @(
        (Get-SafeProp $p "MOBILE"),
        (Get-SafeProp $p "PHONE"),
        (Get-SafeProp $t "TDL_PATIENT_MOBILE"),
        (Get-SafeProp $t "TDL_PATIENT_PHONE")
    )) {
        if (-not [string]::IsNullOrWhiteSpace([string]$ph)) {
            $trimmed = ([string]$ph).Trim()
            if (-not $phones.Contains($trimmed)) {
                [void]$phones.Add($trimmed)
            }
        }
    }
    $sdt = ($phones -join ", ")

    $pAddr = Get-SafeProp $p "VIR_ADDRESS"
    $tAddr = Get-SafeProp $t "TDL_PATIENT_ADDRESS"
    $diaChi = if (-not [string]::IsNullOrWhiteSpace([string]$pAddr)) {
        ([string]$pAddr).Trim()
    } elseif (-not [string]::IsNullOrWhiteSpace([string]$tAddr)) {
        ([string]$tAddr).Trim()
    } else {
        ""
    }

    $inCodeVal = Get-SafeProp $t "IN_CODE"
    $storeCodeVal = Get-SafeProp $t "STORE_CODE"
    $soVaoVien = if ($inCodeVal) { ([string]$inCodeVal).Trim() } else { "" }
    $soLuuTru = if ($storeCodeVal) { ([string]$storeCodeVal).Trim() } else { "" }
    $vaoVien = Format-HisTime -TimeValue (Get-SafeProp $t "IN_TIME") -Mode "DateTime"
    $raVien = Format-HisTime -TimeValue (Get-SafeProp $t "OUT_TIME") -Mode "DateTime"

    $icdMain = @((Get-SafeProp $t "ICD_CODE"), (Get-SafeProp $t "ICD_NAME")) | Where-Object { -not [string]::IsNullOrWhiteSpace([string]$_) } | ForEach-Object { ([string]$_).Trim() }
    $chanDoan = ($icdMain -join " - ")
    $icdSub = Get-SafeProp $t "ICD_SUB_CODE"
    $icdTxt = Get-SafeProp $t "ICD_TEXT"
    $subCode = if ($icdSub) { (([string]$icdSub).Trim() -replace '^;+', '').Trim() } else { "" }
    $subText = if ($icdTxt) { (([string]$icdTxt).Trim() -replace '^;+', '').Trim() } else { "" }
    if (-not [string]::IsNullOrWhiteSpace($subCode) -or -not [string]::IsNullOrWhiteSpace($subText)) {
        $subParts = @($subCode, $subText) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
        if ($chanDoan) { $chanDoan = "$chanDoan | Kèm: $($subParts -join ' - ')" }
        else { $chanDoan = ($subParts -join " - ") }
    }

    return [PSCustomObject]@{
        TreatmentId      = [string](Get-SafeProp $t "ID")
        PatientId        = [string]$patientIdVal
        HoTen            = $hoTen
        PatientCode      = $patientCode
        TreatmentCode    = [string](Get-SafeProp $t "TREATMENT_CODE")
        NgaySinh         = $ngaySinh
        GioiTinh         = $gioiTinh
        NgaySinhGioiTinh = "$ngaySinh / $gioiTinh".Trim(' ', '/')
        CCCD             = $cccd
        SDT              = $sdt
        CccdSdt          = (@($cccd, $sdt) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " / "
        DiaChi           = $diaChi
        SoVaoVien        = $soVaoVien
        SoLuuTru         = $soLuuTru
        SoVaoVienLuuTru  = (@($soVaoVien, $soLuuTru) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " / "
        VaoVien          = $vaoVien
        RaVien           = $raVien
        VaoVienRaVien    = (@($vaoVien, $raVien) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join " - "
        ChanDoan         = $chanDoan
    }
}

function Get-DefaultPdfKeywords {
    [CmdletBinding()]
    param()
    return @(
        "Phiếu khám bệnh",
        "Giấy ra viện",
        "Biểu mẫu khác - PTTT",
        "Sổ biên bản hội chẩn",
        "Trích biên bản hội chẩn",
        "Chụp cắt lớp vi tính khớp",
        "Chụp Xquang khớp gối",
        "Bảng kê tổng hợp"
    )
}

function Test-DocumentMatch {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Document,
        [string[]]$Keywords
    )
    if (-not $Keywords -or $Keywords.Count -eq 0) { return $false }
    $normName = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $Document "DOCUMENT_NAME"))
    $normType = ConvertTo-NormalizedText -Text ([string](Get-SafeProp $Document "DOCUMENT_TYPE_NAME"))
    foreach ($kw in $Keywords) {
        $nkw = ConvertTo-NormalizedText -Text $kw
        if ([string]::IsNullOrWhiteSpace($nkw)) { continue }
        if ($normName.Contains($nkw) -or $normType.Contains($nkw)) {
            return $true
        }
    }
    return $false
}

function Update-PatientCsv {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)][string]$CsvPath,
        [Parameter(Mandatory = $true)]$Summary,
        [int]$MatchedCount,
        [int]$DownloadedCount,
        [string]$FolderPath
    )
    $row = [PSCustomObject]@{
        "Họ và tên"               = $Summary.HoTen
        "Mã bệnh nhân"            = $Summary.PatientCode
        "Mã điều trị"             = $Summary.TreatmentCode
        "Ngày sinh"               = $Summary.NgaySinh
        "Giới tính"               = $Summary.GioiTinh
        "CCCD"                    = $Summary.CCCD
        "SĐT"                     = $Summary.SDT
        "Địa chỉ"                 = $Summary.DiaChi
        "Số vào viện"             = $Summary.SoVaoVien
        "Số lưu trữ"              = $Summary.SoLuuTru
        "Vào viện"                = $Summary.VaoVien
        "Ra viện"                 = $Summary.RaVien
        "Chẩn đoán (ICD)"         = $Summary.ChanDoan
        "Số PDF khớp"             = $MatchedCount
        "Số PDF tải thành công"   = $DownloadedCount
        "Thư mục PDF"             = $FolderPath
    }

    $rows = New-Object System.Collections.Generic.List[object]
    if (Test-Path -LiteralPath $CsvPath) {
        $existing = @(Import-Csv -LiteralPath $CsvPath -Encoding UTF8)
        foreach ($e in $existing) {
            if ($e."Mã điều trị" -ne $Summary.TreatmentCode) {
                [void]$rows.Add($e)
            }
        }
    }
    [void]$rows.Add($row)
    $rows | Export-Csv -LiteralPath $CsvPath -NoTypeInformation -Encoding UTF8
}

function Save-HisTreatmentData {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]$Session,
        [Parameter(Mandatory = $true)][string]$TreatmentCode,
        [string[]]$SelectedKeywords = (Get-DefaultPdfKeywords),
        [switch]$DownloadAll,
        [string]$OutputDir = "",
        [scriptblock]$OnProgress = $null
    )

    if ([string]::IsNullOrWhiteSpace($OutputDir)) {
        $OutputDir = [string]$Session.Config.OutputDir
    }
    if (-not (Test-Path -LiteralPath $OutputDir)) {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    }

    $notify = {
        param([string]$msg)
        if ($null -ne $OnProgress) { & $OnProgress $msg }
    }

    $normCode = Format-TreatmentCode -Code $TreatmentCode
    & $notify "Đang lấy thông tin bệnh nhân $normCode..."
    $summary = Get-HisPatientSummary -Session $Session -TreatmentCode $normCode

    $safePatient = Get-SafeFileName -Name $summary.HoTen -MaxLength 60
    $folderName = "$($summary.TreatmentCode)_$safePatient"
    $patientDir = Join-Path $OutputDir $folderName
    if (-not (Test-Path -LiteralPath $patientDir)) {
        New-Item -ItemType Directory -Path $patientDir -Force | Out-Null
    }

    # Ghi ThongTinBenhNhan.txt (UTF-8 BOM)
    $infoLines = @(
        "Họ và tên                 : $($summary.HoTen)",
        "Mã bệnh nhân (PATIENT_CODE)  : $($summary.PatientCode)",
        "Mã điều trị (TREATMENT_CODE) : $($summary.TreatmentCode)",
        "Ngày sinh / Giới tính     : $($summary.NgaySinhGioiTinh)",
        "CCCD / SĐT                : $($summary.CccdSdt)",
        "Địa chỉ                   : $($summary.DiaChi)",
        "Số vào viện / Số lưu trữ  : $($summary.SoVaoVienLuuTru)",
        "Vào viện / Ra viện        : $($summary.VaoVienRaVien)",
        "Chẩn đoán (ICD)           : $($summary.ChanDoan)"
    )
    $txtPath = Join-Path $patientDir "ThongTinBenhNhan.txt"
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    [System.IO.File]::WriteAllLines($txtPath, $infoLines, $utf8Bom)

    & $notify "Đang lấy danh sách văn bản EMR của $($summary.TreatmentCode)..."
    $emrUri = [string]$Session.Config.EmrBaseUri
    $fssUri = [string]$Session.Config.FssBaseUri
    $docResp = Invoke-InventecGet -Session $Session -BaseUri $emrUri -UriPath "api/EmrDocument/GetView" -Filter @{
        TREATMENT_CODE__EXACT = $summary.TreatmentCode
        IS_DELETE             = $false
    } -Limit 200

    $allDocs = @(if ($docResp -and $docResp.Success -and $docResp.Data) {
        $docResp.Data | Sort-Object CREATE_TIME
    })

    $targetDocs = if ($DownloadAll) {
        $allDocs
    } else {
        @($allDocs | Where-Object { Test-DocumentMatch -Document $_ -Keywords $SelectedKeywords })
    }

    $downloadedFiles = New-Object System.Collections.Generic.List[string]
    $failedDocs = New-Object System.Collections.Generic.List[string]

    foreach ($doc in $targetDocs) {
        $docIdVal = Get-SafeProp $doc "ID"
        $docCodeVal = [string](Get-SafeProp $doc "DOCUMENT_CODE")
        $docNameVal = [string](Get-SafeProp $doc "DOCUMENT_NAME")
        $lastUrlVal = [string](Get-SafeProp $doc "LAST_VERSION_URL")
        $safeDocCode = Get-SafeFileName -Name $docCodeVal -MaxLength 20
        $safeDocName = Get-SafeFileName -Name $docNameVal -MaxLength 90
        $fileName = "${safeDocCode}_${safeDocName}.pdf"
        $outPath = Join-Path $patientDir $fileName
        $ok = $false

        & $notify "Đang tải PDF: $fileName"

        if (-not [string]::IsNullOrWhiteSpace($lastUrlVal)) {
            $cleanUrl = $lastUrlVal.Replace('\', '/').TrimStart('/')
            $fullUrl = if ($cleanUrl -match '^https?://') { $cleanUrl } else { "$($fssUri.TrimEnd('/'))/$cleanUrl" }
            try {
                Invoke-WebRequest -Uri $fullUrl -OutFile $outPath -UseBasicParsing -TimeoutSec 30
                if (Test-PdfFile -Path $outPath) {
                    $ok = $true
                } else {
                    Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
                }
            } catch {
                Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
            }
        }

        if (-not $ok) {
            try {
                $dlResp = Invoke-InventecPost -Session $Session -BaseUri $emrUri -UriPath "api/EmrDocument/DownloadFile" -ApiData @{
                    EmrDocumentViewFilter = @{ ID = $docIdVal }
                    IsMerge               = $false
                    IsView                = $true
                }
                if ($dlResp -and $dlResp.Success -and $dlResp.Data) {
                    $item = @($dlResp.Data)[0]
                    $b64Data = Get-SafeProp $item "Base64Data"
                    if ($b64Data) {
                        $bytes = [Convert]::FromBase64String([string]$b64Data)
                        [System.IO.File]::WriteAllBytes($outPath, $bytes)
                        if (Test-PdfFile -Path $outPath) {
                            $ok = $true
                        } else {
                            Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
                        }
                    }
                }
            } catch {
                Remove-Item -LiteralPath $outPath -Force -ErrorAction SilentlyContinue
            }
        }

        if ($ok) {
            [void]$downloadedFiles.Add($outPath)
        } else {
            [void]$failedDocs.Add("$docCodeVal - $docNameVal")
        }
    }

    $csvPath = Join-Path $OutputDir "DanhSach_BenhNhan.csv"
    Update-PatientCsv -CsvPath $csvPath -Summary $summary -MatchedCount $targetDocs.Count -DownloadedCount $downloadedFiles.Count -FolderPath $patientDir

    return [PSCustomObject]@{
        Summary         = $summary
        TotalEmrCount   = $allDocs.Count
        MatchedCount    = $targetDocs.Count
        DownloadedCount = $downloadedFiles.Count
        DownloadedFiles = $downloadedFiles.ToArray()
        FailedDocs      = $failedDocs.ToArray()
        FolderPath      = $patientDir
        TxtPath         = $txtPath
        CsvPath         = $csvPath
    }
}

Export-ModuleMember -Function @(
    'Get-HisToolConfig',
    'Save-HisToolConfig',
    'ConvertTo-NormalizedText',
    'Format-HisTime',
    'Format-TreatmentCode',
    'Get-SafeFileName',
    'Test-PdfFile',
    'Connect-HisAcs',
    'Disconnect-HisAcs',
    'Get-HisPatientSummary',
    'Get-DefaultPdfKeywords',
    'Test-DocumentMatch',
    'Save-HisTreatmentData',
    'Invoke-InventecGet',
    'Invoke-InventecPost',
    'Get-SafeProp'
)
