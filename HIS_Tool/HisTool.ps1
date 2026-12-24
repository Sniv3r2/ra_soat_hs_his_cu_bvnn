param(
    [switch]$DryRunUI
)

Set-StrictMode -Version Latest
try {
    [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
    $OutputEncoding = [System.Text.Encoding]::UTF8
} catch {}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

Import-Module (Join-Path $PSScriptRoot "HisApi.psm1") -Force

$script:Config = Get-HisToolConfig
$script:Session = $null

$fontMain = New-Object System.Drawing.Font("Segoe UI", 9.5)
$fontBold = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)

$form = New-Object System.Windows.Forms.Form
$form.Text = "Công cụ lấy dữ liệu & PDF Bệnh án điện tử HIS"
$form.Size = New-Object System.Drawing.Size(1120, 740)
$form.MinimumSize = New-Object System.Drawing.Size(960, 640)
$form.StartPosition = "CenterScreen"
$form.Font = $fontMain

# --- Group 1: Đăng nhập HIS ---
$grpLogin = New-Object System.Windows.Forms.GroupBox
$grpLogin.Text = "1. Đăng nhập tài khoản HIS (ACS)"
$grpLogin.Font = $fontBold
$grpLogin.Location = New-Object System.Drawing.Point(12, 10)
$grpLogin.Size = New-Object System.Drawing.Size(1080, 62)
$grpLogin.Anchor = "Top,Left,Right"
$form.Controls.Add($grpLogin)

$lblUser = New-Object System.Windows.Forms.Label
$lblUser.Text = "Tài khoản:"
$lblUser.Font = $fontMain
$lblUser.Location = New-Object System.Drawing.Point(12, 26)
$lblUser.Size = New-Object System.Drawing.Size(72, 22)
$grpLogin.Controls.Add($lblUser)

$txtUser = New-Object System.Windows.Forms.TextBox
$txtUser.Font = $fontMain
$txtUser.Location = New-Object System.Drawing.Point(86, 23)
$txtUser.Size = New-Object System.Drawing.Size(170, 24)
$txtUser.Text = [string]$script:Config.LastUsername
$grpLogin.Controls.Add($txtUser)

$lblPass = New-Object System.Windows.Forms.Label
$lblPass.Text = "Mật khẩu:"
$lblPass.Font = $fontMain
$lblPass.Location = New-Object System.Drawing.Point(270, 26)
$lblPass.Size = New-Object System.Drawing.Size(70, 22)
$grpLogin.Controls.Add($lblPass)

$txtPass = New-Object System.Windows.Forms.TextBox
$txtPass.Font = $fontMain
$txtPass.Location = New-Object System.Drawing.Point(342, 23)
$txtPass.Size = New-Object System.Drawing.Size(170, 24)
$txtPass.UseSystemPasswordChar = $true
$grpLogin.Controls.Add($txtPass)

$btnLogin = New-Object System.Windows.Forms.Button
$btnLogin.Text = "Đăng nhập"
$btnLogin.Font = $fontBold
$btnLogin.Location = New-Object System.Drawing.Point(526, 21)
$btnLogin.Size = New-Object System.Drawing.Size(110, 28)
$grpLogin.Controls.Add($btnLogin)

$lblLoginStatus = New-Object System.Windows.Forms.Label
$lblLoginStatus.Text = "Chưa đăng nhập"
$lblLoginStatus.Font = $fontMain
$lblLoginStatus.ForeColor = [System.Drawing.Color]::DarkRed
$lblLoginStatus.Location = New-Object System.Drawing.Point(650, 26)
$lblLoginStatus.Size = New-Object System.Drawing.Size(410, 22)
$lblLoginStatus.Anchor = "Top,Left,Right"
$grpLogin.Controls.Add($lblLoginStatus)

# --- Group 2: Nhập mã hồ sơ & thư mục lưu (Left) ---
$grpInput = New-Object System.Windows.Forms.GroupBox
$grpInput.Text = "2. Mã hồ sơ cần tra (mỗi dòng 1 mã hoặc cách nhau dấu phẩy)"
$grpInput.Font = $fontBold
$grpInput.Location = New-Object System.Drawing.Point(12, 78)
$grpInput.Size = New-Object System.Drawing.Size(510, 200)
$grpInput.Anchor = "Top,Left"
$form.Controls.Add($grpInput)

$txtCodes = New-Object System.Windows.Forms.TextBox
$txtCodes.Font = $fontMain
$txtCodes.Multiline = $true
$txtCodes.ScrollBars = "Vertical"
$txtCodes.AcceptsReturn = $true
$txtCodes.Location = New-Object System.Drawing.Point(12, 24)
$txtCodes.Size = New-Object System.Drawing.Size(486, 108)
$grpInput.Controls.Add($txtCodes)

$lblOut = New-Object System.Windows.Forms.Label
$lblOut.Text = "Thư mục lưu:"
$lblOut.Font = $fontMain
$lblOut.Location = New-Object System.Drawing.Point(12, 144)
$lblOut.Size = New-Object System.Drawing.Size(84, 22)
$grpInput.Controls.Add($lblOut)

$txtOutDir = New-Object System.Windows.Forms.TextBox
$txtOutDir.Font = $fontMain
$txtOutDir.Location = New-Object System.Drawing.Point(98, 141)
$txtOutDir.Size = New-Object System.Drawing.Size(316, 24)
$txtOutDir.Text = [string]$script:Config.OutputDir
$grpInput.Controls.Add($txtOutDir)

$btnBrowse = New-Object System.Windows.Forms.Button
$btnBrowse.Text = "Chọn..."
$btnBrowse.Font = $fontMain
$btnBrowse.Location = New-Object System.Drawing.Point(420, 140)
$btnBrowse.Size = New-Object System.Drawing.Size(78, 26)
$grpInput.Controls.Add($btnBrowse)

$lblHint = New-Object System.Windows.Forms.Label
$lblHint.Text = "Mẹo: Có thể nhập mã rút gọn như 1773864 hoặc 000001773864."
$lblHint.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
$lblHint.ForeColor = [System.Drawing.Color]::DimGray
$lblHint.Location = New-Object System.Drawing.Point(12, 173)
$lblHint.Size = New-Object System.Drawing.Size(486, 18)
$grpInput.Controls.Add($lblHint)

# --- Group 3: Chọn file PDF cần tải (Right) ---
$grpPdf = New-Object System.Windows.Forms.GroupBox
$grpPdf.Text = "3. Các file PDF cần tải"
$grpPdf.Font = $fontBold
$grpPdf.Location = New-Object System.Drawing.Point(530, 78)
$grpPdf.Size = New-Object System.Drawing.Size(562, 200)
$grpPdf.Anchor = "Top,Left,Right"
$form.Controls.Add($grpPdf)

$chkListPdf = New-Object System.Windows.Forms.CheckedListBox
$chkListPdf.Font = $fontMain
$chkListPdf.CheckOnClick = $true
$chkListPdf.MultiColumn = $true
$chkListPdf.ColumnWidth = 250
$chkListPdf.Location = New-Object System.Drawing.Point(12, 24)
$chkListPdf.Size = New-Object System.Drawing.Size(538, 108)
$chkListPdf.Anchor = "Top,Left,Right"
foreach ($kw in (Get-DefaultPdfKeywords)) {
    [void]$chkListPdf.Items.Add($kw, $true)
}
$grpPdf.Controls.Add($chkListPdf)

$chkAllPdf = New-Object System.Windows.Forms.CheckBox
$chkAllPdf.Text = "Tải tất cả PDF"
$chkAllPdf.Font = $fontMain
$chkAllPdf.Location = New-Object System.Drawing.Point(12, 141)
$chkAllPdf.Size = New-Object System.Drawing.Size(120, 24)
$grpPdf.Controls.Add($chkAllPdf)

$lblExtraKw = New-Object System.Windows.Forms.Label
$lblExtraKw.Text = "Thêm từ khóa (cách dấu phẩy):"
$lblExtraKw.Font = $fontMain
$lblExtraKw.Location = New-Object System.Drawing.Point(138, 144)
$lblExtraKw.Size = New-Object System.Drawing.Size(192, 22)
$grpPdf.Controls.Add($lblExtraKw)

$txtExtraKw = New-Object System.Windows.Forms.TextBox
$txtExtraKw.Font = $fontMain
$txtExtraKw.Location = New-Object System.Drawing.Point(332, 141)
$txtExtraKw.Size = New-Object System.Drawing.Size(218, 24)
$txtExtraKw.Anchor = "Top,Left,Right"
$grpPdf.Controls.Add($txtExtraKw)

$btnSelectAllKw = New-Object System.Windows.Forms.Button
$btnSelectAllKw.Text = "Chọn hết 8 mục"
$btnSelectAllKw.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
$btnSelectAllKw.Location = New-Object System.Drawing.Point(12, 170)
$btnSelectAllKw.Size = New-Object System.Drawing.Size(110, 23)
$grpPdf.Controls.Add($btnSelectAllKw)

$btnUnselectAllKw = New-Object System.Windows.Forms.Button
$btnUnselectAllKw.Text = "Bỏ chọn hết"
$btnUnselectAllKw.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
$btnUnselectAllKw.Location = New-Object System.Drawing.Point(128, 170)
$btnUnselectAllKw.Size = New-Object System.Drawing.Size(96, 23)
$grpPdf.Controls.Add($btnUnselectAllKw)

# --- Action Buttons Bar ---
$btnFetch = New-Object System.Windows.Forms.Button
$btnFetch.Text = "Lấy dữ liệu & Tải PDF"
$btnFetch.Font = $fontBold
$btnFetch.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 215)
$btnFetch.ForeColor = [System.Drawing.Color]::White
$btnFetch.FlatStyle = "Flat"
$btnFetch.Location = New-Object System.Drawing.Point(12, 286)
$btnFetch.Size = New-Object System.Drawing.Size(190, 34)
$form.Controls.Add($btnFetch)

$btnCopyExcel = New-Object System.Windows.Forms.Button
$btnCopyExcel.Text = "Copy bảng sang Excel"
$btnCopyExcel.Font = $fontMain
$btnCopyExcel.Location = New-Object System.Drawing.Point(214, 286)
$btnCopyExcel.Size = New-Object System.Drawing.Size(165, 34)
$form.Controls.Add($btnCopyExcel)

$btnOpenCsv = New-Object System.Windows.Forms.Button
$btnOpenCsv.Text = "Mở file CSV"
$btnOpenCsv.Font = $fontMain
$btnOpenCsv.Location = New-Object System.Drawing.Point(389, 286)
$btnOpenCsv.Size = New-Object System.Drawing.Size(120, 34)
$form.Controls.Add($btnOpenCsv)

$btnOpenFolder = New-Object System.Windows.Forms.Button
$btnOpenFolder.Text = "Mở thư mục lưu"
$btnOpenFolder.Font = $fontMain
$btnOpenFolder.Location = New-Object System.Drawing.Point(519, 286)
$btnOpenFolder.Size = New-Object System.Drawing.Size(135, 34)
$form.Controls.Add($btnOpenFolder)

$btnClearTable = New-Object System.Windows.Forms.Button
$btnClearTable.Text = "Xóa bảng"
$btnClearTable.Font = $fontMain
$btnClearTable.Location = New-Object System.Drawing.Point(664, 286)
$btnClearTable.Size = New-Object System.Drawing.Size(96, 34)
$form.Controls.Add($btnClearTable)

# --- DataGridView Results ---
$dgv = New-Object System.Windows.Forms.DataGridView
$dgv.Location = New-Object System.Drawing.Point(12, 328)
$dgv.Size = New-Object System.Drawing.Size(1080, 250)
$dgv.Anchor = "Top,Bottom,Left,Right"
$dgv.AllowUserToAddRows = $false
$dgv.AllowUserToDeleteRows = $false
$dgv.ReadOnly = $true
$dgv.SelectionMode = "FullRowSelect"
$dgv.AutoSizeColumnsMode = "DisplayedCells"
$dgv.RowHeadersVisible = $false
$dgv.BackgroundColor = [System.Drawing.Color]::White
$form.Controls.Add($dgv)

$columns = @(
    @{ Name = "HoTen"; Header = "Họ và tên" },
    @{ Name = "PatientCode"; Header = "Mã BN" },
    @{ Name = "TreatmentCode"; Header = "Mã ĐT" },
    @{ Name = "NgaySinhGioiTinh"; Header = "Ngày sinh / Giới tính" },
    @{ Name = "CccdSdt"; Header = "CCCD / SĐT" },
    @{ Name = "DiaChi"; Header = "Địa chỉ" },
    @{ Name = "SoVaoVienLuuTru"; Header = "Số vào viện / Lưu trữ" },
    @{ Name = "VaoVienRaVien"; Header = "Vào viện / Ra viện" },
    @{ Name = "ChanDoan"; Header = "Chẩn đoán (ICD)" },
    @{ Name = "SoPdf"; Header = "PDF tải được" },
    @{ Name = "TrangThai"; Header = "Trạng thái" },
    @{ Name = "FolderPath"; Header = "Thư mục" }
)
foreach ($col in $columns) {
    $idx = $dgv.Columns.Add($col.Name, $col.Header)
    if ($col.Name -eq "FolderPath") { $dgv.Columns[$idx].Visible = $false }
}

# --- Log Box + Status ---
$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Font = New-Object System.Drawing.Font("Consolas", 9)
$txtLog.Multiline = $true
$txtLog.ReadOnly = $true
$txtLog.ScrollBars = "Vertical"
$txtLog.Location = New-Object System.Drawing.Point(12, 586)
$txtLog.Size = New-Object System.Drawing.Size(1080, 90)
$txtLog.Anchor = "Bottom,Left,Right"
$form.Controls.Add($txtLog)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Sẵn sàng. Double-click vào một dòng trong bảng để mở thư mục chứa file PDF."
$lblStatus.Font = New-Object System.Drawing.Font("Segoe UI", 8.5)
$lblStatus.Location = New-Object System.Drawing.Point(12, 680)
$lblStatus.Size = New-Object System.Drawing.Size(1080, 20)
$lblStatus.Anchor = "Bottom,Left,Right"
$form.Controls.Add($lblStatus)

function Write-UiLog {
    param([string]$Message)
    $ts = (Get-Date).ToString("HH:mm:ss")
    $txtLog.AppendText("[$ts] $Message`r`n")
    $lblStatus.Text = $Message
    [System.Windows.Forms.Application]::DoEvents()
}

function Invoke-UiLogin {
    $u = $txtUser.Text.Trim()
    $p = $txtPass.Text
    if ([string]::IsNullOrWhiteSpace($u) -or [string]::IsNullOrWhiteSpace($p)) {
        [System.Windows.Forms.MessageBox]::Show("Vui lòng nhập đầy đủ Tài khoản và Mật khẩu HIS.", "Thiếu thông tin", "OK", "Warning") | Out-Null
        return $false
    }
    try {
        if ($null -ne $script:Session) {
            Disconnect-HisAcs -Session $script:Session
            $script:Session = $null
        }
        Write-UiLog "Đang đăng nhập ACS với tài khoản '$u'..."
        $script:Session = Connect-HisAcs -Username $u -Password $p -Config $script:Config
        $script:Config.LastUsername = $u
        $script:Config.OutputDir = $txtOutDir.Text.Trim()
        Save-HisToolConfig -Config $script:Config
        $lblLoginStatus.Text = "Đã đăng nhập: $($script:Session.LoginName)"
        $lblLoginStatus.ForeColor = [System.Drawing.Color]::DarkGreen
        Write-UiLog "Đăng nhập thành công: $($script:Session.LoginName)"
        return $true
    } catch {
        $lblLoginStatus.Text = "Đăng nhập thất bại"
        $lblLoginStatus.ForeColor = [System.Drawing.Color]::DarkRed
        Write-UiLog "LỖI đăng nhập: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Lỗi đăng nhập", "OK", "Error") | Out-Null
        return $false
    }
}

$btnLogin.Add_Click({
    [void](Invoke-UiLogin)
})

$btnBrowse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Chọn thư mục lưu file PDF và danh sách bệnh nhân"
    if (Test-Path -LiteralPath $txtOutDir.Text.Trim()) {
        $dlg.SelectedPath = $txtOutDir.Text.Trim()
    }
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $txtOutDir.Text = $dlg.SelectedPath
        $script:Config.OutputDir = $dlg.SelectedPath
        Save-HisToolConfig -Config $script:Config
    }
    $dlg.Dispose()
})

$btnSelectAllKw.Add_Click({
    for ($i = 0; $i -lt $chkListPdf.Items.Count; $i++) { $chkListPdf.SetItemChecked($i, $true) }
})
$btnUnselectAllKw.Add_Click({
    for ($i = 0; $i -lt $chkListPdf.Items.Count; $i++) { $chkListPdf.SetItemChecked($i, $false) }
})
$chkAllPdf.Add_CheckedChanged({
    $chkListPdf.Enabled = -not $chkAllPdf.Checked
    $txtExtraKw.Enabled = -not $chkAllPdf.Checked
})

$btnFetch.Add_Click({
    $rawCodes = $txtCodes.Text
    $codeList = New-Object System.Collections.Generic.List[string]
    foreach ($part in ($rawCodes -split '[\r\n,;\t\s]+')) {
        $c = $part.Trim()
        if (-not [string]::IsNullOrWhiteSpace($c) -and -not $codeList.Contains($c)) {
            [void]$codeList.Add($c)
        }
    }
    if ($codeList.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Vui lòng nhập ít nhất 1 mã hồ sơ (ví dụ: 1773864).", "Chưa nhập mã", "OK", "Warning") | Out-Null
        return
    }

    if ($null -eq $script:Session -or ($script:Session.LoginName -ne $txtUser.Text.Trim())) {
        if (-not (Invoke-UiLogin)) { return }
    }

    $outDir = $txtOutDir.Text.Trim()
    if ([string]::IsNullOrWhiteSpace($outDir)) { $outDir = [string]$script:Config.OutputDir }
    $script:Config.OutputDir = $outDir
    Save-HisToolConfig -Config $script:Config

    $kwList = New-Object System.Collections.Generic.List[string]
    foreach ($item in $chkListPdf.CheckedItems) {
        [void]$kwList.Add([string]$item)
    }
    foreach ($extra in ($txtExtraKw.Text -split '[,;]+')) {
        $et = $extra.Trim()
        if (-not [string]::IsNullOrWhiteSpace($et)) { [void]$kwList.Add($et) }
    }

    $btnFetch.Enabled = $false
    try {
        foreach ($code in $codeList) {
            try {
                $res = Save-HisTreatmentData -Session $script:Session -TreatmentCode $code -SelectedKeywords $kwList.ToArray() -DownloadAll:$chkAllPdf.Checked -OutputDir $outDir -OnProgress {
                    param($m)
                    Write-UiLog $m
                }
                $s = $res.Summary
                $st = if ($res.FailedDocs.Count -gt 0) {
                    "Thiếu $($res.FailedDocs.Count) file (404/lỗi)"
                } elseif ($res.MatchedCount -eq 0) {
                    "Không có PDF khớp"
                } else {
                    "Xong"
                }
                $rowIdx = $dgv.Rows.Add(
                    $s.HoTen,
                    $s.PatientCode,
                    $s.TreatmentCode,
                    $s.NgaySinhGioiTinh,
                    $s.CccdSdt,
                    $s.DiaChi,
                    $s.SoVaoVienLuuTru,
                    $s.VaoVienRaVien,
                    $s.ChanDoan,
                    "$($res.DownloadedCount)/$($res.MatchedCount) (tổng $($res.TotalEmrCount))",
                    $st,
                    $res.FolderPath
                )
                $dgv.FirstDisplayedScrollingRowIndex = $rowIdx
                Write-UiLog "Hoàn tất $($s.TreatmentCode) - $($s.HoTen): tải $($res.DownloadedCount)/$($res.MatchedCount) PDF."
                if ($res.FailedDocs.Count -gt 0) {
                    Write-UiLog "  Chưa tải được: $($res.FailedDocs -join '; ')"
                }
            } catch {
                $norm = Format-TreatmentCode -Code $code
                [void]$dgv.Rows.Add("", "", $norm, "", "", "", "", "", "", "0/0", "Lỗi: $($_.Exception.Message)", "")
                Write-UiLog "LỖI mã '$code': $($_.Exception.Message)"
            }
            [System.Windows.Forms.Application]::DoEvents()
        }
        Write-UiLog "Đã xử lý xong $($codeList.Count) mã hồ sơ. File CSV: $(Join-Path $outDir 'DanhSach_BenhNhan.csv')"
    } finally {
        $btnFetch.Enabled = $true
    }
})

$btnCopyExcel.Add_Click({
    if ($dgv.Rows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Bảng hiện đang trống.", "Thông báo", "OK", "Information") | Out-Null
        return
    }
    $sb = New-Object System.Text.StringBuilder
    $headers = @()
    foreach ($col in $dgv.Columns) {
        if ($col.Visible) { $headers += $col.HeaderText }
    }
    [void]$sb.AppendLine(($headers -join "`t"))
    foreach ($row in $dgv.Rows) {
        $vals = @()
        foreach ($col in $dgv.Columns) {
            if ($col.Visible) {
                $v = [string]$row.Cells[$col.Index].Value
                $vals += ($v -replace "[\r\n\t]+", " ")
            }
        }
        [void]$sb.AppendLine(($vals -join "`t"))
    }
    [System.Windows.Forms.Clipboard]::SetText($sb.ToString())
    Write-UiLog "Đã copy $($dgv.Rows.Count) dòng sang Clipboard (dán Ctrl+V vào Excel)."
})

$btnOpenCsv.Add_Click({
    $csvPath = Join-Path $txtOutDir.Text.Trim() "DanhSach_BenhNhan.csv"
    if (Test-Path -LiteralPath $csvPath) {
        Start-Process -FilePath $csvPath
    } else {
        [System.Windows.Forms.MessageBox]::Show("Chưa có file CSV tại:`n$csvPath", "Thông báo", "OK", "Information") | Out-Null
    }
})

$btnOpenFolder.Add_Click({
    $dir = $txtOutDir.Text.Trim()
    if (-not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    Start-Process -FilePath "explorer.exe" -ArgumentList "`"$dir`""
})

$btnClearTable.Add_Click({
    $dgv.Rows.Clear()
    $txtLog.Clear()
    Write-UiLog "Đã xóa bảng kết quả."
})

$dgv.Add_CellDoubleClick({
    param($sender, $e)
    if ($e.RowIndex -ge 0) {
        $folder = [string]$dgv.Rows[$e.RowIndex].Cells["FolderPath"].Value
        if (-not [string]::IsNullOrWhiteSpace($folder) -and (Test-Path -LiteralPath $folder)) {
            Start-Process -FilePath "explorer.exe" -ArgumentList "`"$folder`""
        }
    }
})

$form.Add_FormClosing({
    if ($null -ne $script:Session) {
        Disconnect-HisAcs -Session $script:Session
        $script:Session = $null
    }
})

if ($DryRunUI) {
    Write-Host "DRY_RUN_UI_OK: Controls=$($form.Controls.Count), Columns=$($dgv.Columns.Count), DefaultKeywords=$($chkListPdf.Items.Count)"
    $form.Dispose()
    exit 0
}

[void]$form.ShowDialog()
