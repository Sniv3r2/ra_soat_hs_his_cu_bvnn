[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string[]]$Codes,
    [string]$Username = $env:HIS_USER,
    [string]$Password = $env:HIS_PASS,
    [string]$OutputDir = "",
    [switch]$DownloadAll,
    [string[]]$Keywords = @()
)

Set-StrictMode -Version Latest
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Import-Module (Join-Path $PSScriptRoot "HisApi.psm1") -Force

$config = Get-HisToolConfig
if ([string]::IsNullOrWhiteSpace($OutputDir)) {
    $OutputDir = [string]$config.OutputDir
}

if ([string]::IsNullOrWhiteSpace($Username)) {
    $Username = Read-Host "Tài khoản HIS"
}
if ([string]::IsNullOrWhiteSpace($Password)) {
    $sec = Read-Host "Mật khẩu HIS" -AsSecureString
    $bstr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try {
        $Password = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($bstr)
    } finally {
        [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
    }
}

$selectedKeywords = if ($Keywords -and $Keywords.Count -gt 0) {
    $Keywords
} else {
    Get-DefaultPdfKeywords
}

$expandedCodes = New-Object System.Collections.Generic.List[string]
foreach ($item in $Codes) {
    foreach ($part in ($item -split '[\r\n,;\t\s]+')) {
        $trim = $part.Trim()
        if (-not [string]::IsNullOrWhiteSpace($trim) -and -not $expandedCodes.Contains($trim)) {
            [void]$expandedCodes.Add($trim)
        }
    }
}

$session = $null
try {
    $session = Connect-HisAcs -Username $Username -Password $Password -Config $config
    Write-Host "Đăng nhập thành công: $($session.LoginName)" -ForegroundColor Green

    $summaries = New-Object System.Collections.Generic.List[object]
    foreach ($code in $expandedCodes) {
        try {
            $res = Save-HisTreatmentData -Session $session -TreatmentCode $code -SelectedKeywords $selectedKeywords -DownloadAll:$DownloadAll -OutputDir $OutputDir -OnProgress {
                param($m)
                Write-Host "  $m"
            }
            $s = $res.Summary
            [void]$summaries.Add([PSCustomObject]@{
                "Họ và tên"    = $s.HoTen
                "Mã BN"        = $s.PatientCode
                "Mã ĐT"        = $s.TreatmentCode
                "Sinh / GT"    = $s.NgaySinhGioiTinh
                "CCCD / SĐT"   = $s.CccdSdt
                "Vào / Ra"     = $s.VaoVienRaVien
                "Chẩn đoán"    = $s.ChanDoan
                "PDF"          = "$($res.DownloadedCount)/$($res.MatchedCount) (tổng $($res.TotalEmrCount))"
                "Thư mục"      = $res.FolderPath
            })
            if ($res.FailedDocs.Count -gt 0) {
                Write-Warning "Các file chưa tải được cho $($s.TreatmentCode): $($res.FailedDocs -join '; ')"
            }
        } catch {
            Write-Warning "Lỗi khi xử lý mã '$code': $($_.Exception.Message)"
        }
    }

    if ($summaries.Count -gt 0) {
        Write-Host "`n=== TỔNG HỢP KẾT QUẢ ===" -ForegroundColor Cyan
        $summaries | Format-Table -AutoSize -Wrap
        Write-Host "File tổng hợp CSV: $(Join-Path $OutputDir 'DanhSach_BenhNhan.csv')" -ForegroundColor Green
    }
}
finally {
    if ($null -ne $session) {
        Disconnect-HisAcs -Session $session
        Write-Host "Đã đăng xuất ACS."
    }
}
