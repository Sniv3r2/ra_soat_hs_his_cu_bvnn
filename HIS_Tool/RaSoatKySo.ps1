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

if (-not ([System.Management.Automation.PSTypeName]'HisWin32Helper').Type) {
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class HisWin32Helper {
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
}
"@
}

Import-Module (Join-Path $PSScriptRoot "HisApi.psm1") -Force
Import-Module (Join-Path $PSScriptRoot "HisAudit.psm1") -Force

$script:Config = Get-HisToolConfig
$script:Session = $null
$script:AllRules = @(Get-AuditRules)
$script:AllDocumentRows = New-Object System.Collections.Generic.List[object]
$script:AllSummaryRows = New-Object System.Collections.Generic.List[object]
$script:AllCrossCheckRows = New-Object System.Collections.Generic.List[object]
$script:TreatmentMap = @{}
$script:FilteredDocRows = New-Object System.Collections.Generic.List[object]
$script:FilteredCrossCheckRows = New-Object System.Collections.Generic.List[object]
$script:ActiveFilter = "ERRORS"
$script:StopRequested = $false
$script:IsRunning = $false

# --- Design Tokens (UI/UX Pro Max: Healthcare Clinical Audit Dashboard) ---
$clrBg          = [System.Drawing.Color]::FromArgb(248, 250, 252) # #F8FAFC
$clrCard        = [System.Drawing.Color]::FromArgb(255, 255, 255) # #FFFFFF
$clrBorder      = [System.Drawing.Color]::FromArgb(203, 213, 225) # #CBD5E1
$clrDivider     = [System.Drawing.Color]::FromArgb(226, 232, 240) # #E2E8F0
$clrText        = [System.Drawing.Color]::FromArgb(15, 23, 42)    # #0F172A
$clrMuted       = [System.Drawing.Color]::FromArgb(71, 85, 105)   # #475569
$clrPrimary     = [System.Drawing.Color]::FromArgb(14, 116, 144)  # #0E7490
$clrPrimaryDark = [System.Drawing.Color]::FromArgb(21, 94, 117)   # #155E75
$clrDanger      = [System.Drawing.Color]::FromArgb(220, 38, 38)   # #DC2626
$clrDangerSoft  = [System.Drawing.Color]::FromArgb(254, 242, 242) # #FEF2F2
$clrDangerText  = [System.Drawing.Color]::FromArgb(185, 28, 28)   # #B91C1C
$clrWarn        = [System.Drawing.Color]::FromArgb(217, 119, 6)   # #D97706
$clrWarnSoft    = [System.Drawing.Color]::FromArgb(255, 251, 235) # #FFFBEB
$clrWarnText    = [System.Drawing.Color]::FromArgb(180, 83, 9)    # #B45309
$clrSuccess     = [System.Drawing.Color]::FromArgb(5, 150, 105)   # #059669
$clrSuccessSoft = [System.Drawing.Color]::FromArgb(236, 253, 245) # #ECFDF5
$clrSuccessText = [System.Drawing.Color]::FromArgb(4, 120, 87)    # #047857

$fontTitle    = New-Object System.Drawing.Font("Segoe UI", 12.5, [System.Drawing.FontStyle]::Bold)
$fontSubTitle = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Regular)
$fontSection  = New-Object System.Drawing.Font("Segoe UI", 9.5, [System.Drawing.FontStyle]::Bold)
$fontBody     = New-Object System.Drawing.Font("Segoe UI", 9.25, [System.Drawing.FontStyle]::Regular)
$fontBodyBold = New-Object System.Drawing.Font("Segoe UI", 9.25, [System.Drawing.FontStyle]::Bold)
$fontSmall    = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Regular)
$fontKpiVal   = New-Object System.Drawing.Font("Segoe UI", 18, [System.Drawing.FontStyle]::Bold)
$fontKpiLbl   = New-Object System.Drawing.Font("Segoe UI", 8.5, [System.Drawing.FontStyle]::Regular)
$fontMono     = New-Object System.Drawing.Font("Consolas", 8.5, [System.Drawing.FontStyle]::Regular)

function Enable-DoubleBuffer {
    param([System.Windows.Forms.Control]$Control)
    $prop = $Control.GetType().GetProperty("DoubleBuffered", [System.Reflection.BindingFlags]"Instance,NonPublic")
    if ($null -ne $prop) {
        $prop.SetValue($Control, $true, $null)
    }
}

function Set-FlatButtonStyle {
    param(
        [System.Windows.Forms.Button]$Btn,
        [System.Drawing.Color]$Back,
        [System.Drawing.Color]$Fore,
        [System.Drawing.Color]$BorderColor = [System.Drawing.Color]::Empty,
        [System.Drawing.Color]$HoverBack = [System.Drawing.Color]::Empty
    )
    $Btn.FlatStyle = "Flat"
    $Btn.BackColor = $Back
    $Btn.ForeColor = $Fore
    $Btn.Cursor = [System.Windows.Forms.Cursors]::Hand
    if ($BorderColor -ne [System.Drawing.Color]::Empty) {
        $Btn.FlatAppearance.BorderSize = 1
        $Btn.FlatAppearance.BorderColor = $BorderColor
    } else {
        $Btn.FlatAppearance.BorderSize = 0
    }
    if ($HoverBack -ne [System.Drawing.Color]::Empty) {
        $Btn.FlatAppearance.MouseOverBackColor = $HoverBack
    }
}

function New-BorderedPanel {
    param(
        [System.Drawing.Color]$BackColor,
        [System.Drawing.Color]$BorderColor
    )
    $p = New-Object System.Windows.Forms.Panel
    $p.BackColor = $BackColor
    $p.Tag = $BorderColor
    $p.Add_Paint({
        param($s, $e)
        $c = [System.Drawing.Color]$s.Tag
        $pen = New-Object System.Drawing.Pen($c, 1)
        try {
            $e.Graphics.DrawRectangle($pen, 0, 0, $s.Width - 1, $s.Height - 1)
        } finally {
            $pen.Dispose()
        }
    })
    return $p
}

# --- App Icon & Logo ---
$script:LogoPngPath = Join-Path $PSScriptRoot "logo.png"
$script:LogoIcoPath = Join-Path $PSScriptRoot "logo.ico"
$script:AppIcon = $null
if (Test-Path -LiteralPath $script:LogoIcoPath) {
    try { $script:AppIcon = New-Object System.Drawing.Icon($script:LogoIcoPath) } catch {}
}
if ($null -eq $script:AppIcon -and (Test-Path -LiteralPath $script:LogoPngPath)) {
    try {
        $tmpBmp = [System.Drawing.Bitmap]::FromFile($script:LogoPngPath)
        $hIcon = $tmpBmp.GetHicon()
        $script:AppIcon = [System.Drawing.Icon]::FromHandle($hIcon)
        $tmpBmp.Dispose()
    } catch {}
}

# --- Main Form ---
$form = New-Object System.Windows.Forms.Form
$form.Text = "Rà soát hồ sơ EMR - HIS"
$form.Size = New-Object System.Drawing.Size(1340, 820)
$form.MinimumSize = New-Object System.Drawing.Size(1120, 680)
$form.StartPosition = "CenterScreen"
$form.KeyPreview = $true
$form.BackColor = $clrBg
$form.ForeColor = $clrText
$form.Font = $fontBody
if ($null -ne $script:AppIcon) { $form.Icon = $script:AppIcon }

$toolTip = New-Object System.Windows.Forms.ToolTip

# --- Top MenuStrip (5 groups) ---
$menuStrip = New-Object System.Windows.Forms.MenuStrip
$menuStrip.Dock = "Top"
$menuStrip.BackColor = $clrCard
$menuStrip.ForeColor = $clrText
$menuStrip.Font = $fontBody
$menuStrip.Padding = New-Object System.Windows.Forms.Padding(8, 2, 0, 2)
$menuStrip.Renderer = New-Object System.Windows.Forms.ToolStripSystemRenderer
$form.MainMenuStrip = $menuStrip
$form.Controls.Add($menuStrip)

# 1. Tệp
$mnuFile = New-Object System.Windows.Forms.ToolStripMenuItem("Tệp")
$mnuFileImport = New-Object System.Windows.Forms.ToolStripMenuItem("Nạp danh sách mã (Excel / TXT / CSV)...")
$mnuFileImport.ShortcutKeys = [System.Windows.Forms.Keys]::Control -bor [System.Windows.Forms.Keys]::O
$mnuFileExport = New-Object System.Windows.Forms.ToolStripMenuItem("Xuất báo cáo Excel (.xlsx)...")
$mnuFileExport.ShortcutKeys = [System.Windows.Forms.Keys]::Control -bor [System.Windows.Forms.Keys]::E
$mnuFileOpenOut = New-Object System.Windows.Forms.ToolStripMenuItem("Mở thư mục lưu kết quả")
$mnuFileSwitch = New-Object System.Windows.Forms.ToolStripMenuItem("Đổi tài khoản HIS...")
$mnuFileExit = New-Object System.Windows.Forms.ToolStripMenuItem("Thoát")
$mnuFileExit.ShortcutKeys = [System.Windows.Forms.Keys]::Alt -bor [System.Windows.Forms.Keys]::F4
[void]$mnuFile.DropDownItems.Add($mnuFileImport)
[void]$mnuFile.DropDownItems.Add($mnuFileExport)
[void]$mnuFile.DropDownItems.Add($mnuFileOpenOut)
[void]$mnuFile.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mnuFile.DropDownItems.Add($mnuFileSwitch)
[void]$mnuFile.DropDownItems.Add($mnuFileExit)
[void]$menuStrip.Items.Add($mnuFile)

# 2. Rà soát
$mnuAudit = New-Object System.Windows.Forms.ToolStripMenuItem("Rà soát")
$mnuAuditStart = New-Object System.Windows.Forms.ToolStripMenuItem("Bắt đầu rà soát")
$mnuAuditStart.ShortcutKeys = [System.Windows.Forms.Keys]::F5
$mnuAuditStop = New-Object System.Windows.Forms.ToolStripMenuItem("Dừng")
$mnuAuditClear = New-Object System.Windows.Forms.ToolStripMenuItem("Xóa bảng kết quả")
$mnuAuditEditRules = New-Object System.Windows.Forms.ToolStripMenuItem("Sửa danh mục rà soát (audit_rules.json)")
$mnuAuditReloadRules = New-Object System.Windows.Forms.ToolStripMenuItem("Tải lại danh mục rà soát")
[void]$mnuAudit.DropDownItems.Add($mnuAuditStart)
[void]$mnuAudit.DropDownItems.Add($mnuAuditStop)
[void]$mnuAudit.DropDownItems.Add($mnuAuditClear)
[void]$mnuAudit.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mnuAudit.DropDownItems.Add($mnuAuditEditRules)
[void]$mnuAudit.DropDownItems.Add($mnuAuditReloadRules)
[void]$menuStrip.Items.Add($mnuAudit)

# 3. Đối chiếu theo ngày (moved from Sidebar for cleaner layout)
$mnuCross = New-Object System.Windows.Forms.ToolStripMenuItem("Đối chiếu theo ngày")
$mnuCrossClvt = New-Object System.Windows.Forms.ToolStripMenuItem("CLVT / MRI — biên bản hội chẩn (cùng ngày)")
$mnuCrossClvt.CheckOnClick = $true; $mnuCrossClvt.Checked = $true
$mnuCrossDrug = New-Object System.Windows.Forms.ToolStripMenuItem("Y lệnh thuốc — phiếu công khai (theo đợt)")
$mnuCrossDrug.CheckOnClick = $true; $mnuCrossDrug.Checked = $true
$mnuCrossCare = New-Object System.Windows.Forms.ToolStripMenuItem("Tờ điều trị — phiếu chăm sóc (cùng ngày)")
$mnuCrossCare.CheckOnClick = $true; $mnuCrossCare.Checked = $true
$mnuCrossVital = New-Object System.Windows.Forms.ToolStripMenuItem("Tờ điều trị — phiếu chức năng sống (cùng ngày)")
$mnuCrossVital.CheckOnClick = $true; $mnuCrossVital.Checked = $true
$mnuCrossBlood = New-Object System.Windows.Forms.ToolStripMenuItem("Truyền máu — biên bản hội chẩn (±1 ngày)")
$mnuCrossBlood.CheckOnClick = $true; $mnuCrossBlood.Checked = $true
$mnuCrossSurgery = New-Object System.Windows.Forms.ToolStripMenuItem("Phẫu thuật — biên bản hội chẩn (±1 ngày)")
$mnuCrossSurgery.CheckOnClick = $true; $mnuCrossSurgery.Checked = $true
$mnuCrossAllOn = New-Object System.Windows.Forms.ToolStripMenuItem("Bật tất cả")
$mnuCrossAllOff = New-Object System.Windows.Forms.ToolStripMenuItem("Tắt tất cả")
[void]$mnuCross.DropDownItems.Add($mnuCrossClvt)
[void]$mnuCross.DropDownItems.Add($mnuCrossDrug)
[void]$mnuCross.DropDownItems.Add($mnuCrossCare)
[void]$mnuCross.DropDownItems.Add($mnuCrossVital)
[void]$mnuCross.DropDownItems.Add($mnuCrossBlood)
[void]$mnuCross.DropDownItems.Add($mnuCrossSurgery)
[void]$mnuCross.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mnuCross.DropDownItems.Add($mnuCrossAllOn)
[void]$mnuCross.DropDownItems.Add($mnuCrossAllOff)
[void]$menuStrip.Items.Add($mnuCross)

# 4. Công cụ
$mnuTools = New-Object System.Windows.Forms.ToolStripMenuItem("Công cụ")
$mnuToolsOpenHis = New-Object System.Windows.Forms.ToolStripMenuItem("Mở trên HIS Desktop")
$mnuToolsHisTool = New-Object System.Windows.Forms.ToolStripMenuItem("Mở công cụ tải PDF (HIS Tool)")
$mnuToolsConfig = New-Object System.Windows.Forms.ToolStripMenuItem("Cấu hình...")
[void]$mnuTools.DropDownItems.Add($mnuToolsOpenHis)
[void]$mnuTools.DropDownItems.Add($mnuToolsHisTool)
[void]$mnuTools.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mnuTools.DropDownItems.Add($mnuToolsConfig)
[void]$menuStrip.Items.Add($mnuTools)

# 5. Trợ giúp
$mnuHelp = New-Object System.Windows.Forms.ToolStripMenuItem("Trợ giúp")
$mnuHelpGuide = New-Object System.Windows.Forms.ToolStripMenuItem("Hướng dẫn sử dụng")
$mnuHelpGuide.ShortcutKeys = [System.Windows.Forms.Keys]::F1
$mnuHelpUpdate = New-Object System.Windows.Forms.ToolStripMenuItem("Cập nhật ứng dụng...")
$mnuHelpAbout = New-Object System.Windows.Forms.ToolStripMenuItem("Thông tin kết nối & phiên bản")
[void]$mnuHelp.DropDownItems.Add($mnuHelpGuide)
[void]$mnuHelp.DropDownItems.Add($mnuHelpUpdate)
[void]$mnuHelp.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$mnuHelp.DropDownItems.Add($mnuHelpAbout)
[void]$menuStrip.Items.Add($mnuHelp)

# --- Header Bar (1 compact tier; login handled via startup popup) ---
$pnlHeader = New-Object System.Windows.Forms.Panel
$pnlHeader.Dock = "Top"
$pnlHeader.Height = 58
$pnlHeader.BackColor = $clrCard
$pnlHeader.Add_Paint({
    param($s, $e)
    $brush = New-Object System.Drawing.SolidBrush($clrPrimary)
    $pen = New-Object System.Drawing.Pen($clrDivider, 1)
    try {
        $e.Graphics.FillRectangle($brush, 0, 0, 5, $s.Height)
        $e.Graphics.DrawLine($pen, 0, $s.Height - 1, $s.Width, $s.Height - 1)
    } finally {
        $brush.Dispose()
        $pen.Dispose()
    }
})
$form.Controls.Add($pnlHeader)

$picLogo = New-Object System.Windows.Forms.PictureBox
$picLogo.Location = New-Object System.Drawing.Point(16, 9)
$picLogo.Size = New-Object System.Drawing.Size(40, 40)
$picLogo.SizeMode = "Zoom"
$picLogo.BackColor = [System.Drawing.Color]::Transparent
if (Test-Path -LiteralPath $script:LogoPngPath) {
    try {
        $picLogo.Image = [System.Drawing.Image]::FromFile($script:LogoPngPath)
    } catch {}
}
$pnlHeader.Controls.Add($picLogo)

$lblAppTitle = New-Object System.Windows.Forms.Label
$lblAppTitle.Text = "Rà soát hồ sơ EMR"
$lblAppTitle.Font = $fontTitle
$lblAppTitle.ForeColor = $clrText
$lblAppTitle.Location = New-Object System.Drawing.Point(66, 8)
$lblAppTitle.Size = New-Object System.Drawing.Size(460, 24)
$pnlHeader.Controls.Add($lblAppTitle)

$lblAppSub = New-Object System.Windows.Forms.Label
$lblAppSub.Text = "Kiểm tra chữ ký, đối chiếu chứng từ theo ngày và ký HSM"
$lblAppSub.Font = $fontSubTitle
$lblAppSub.ForeColor = $clrMuted
$lblAppSub.Location = New-Object System.Drawing.Point(67, 34)
$lblAppSub.Size = New-Object System.Drawing.Size(480, 16)
$pnlHeader.Controls.Add($lblAppSub)

$pnlHeaderRight = New-Object System.Windows.Forms.Panel
$pnlHeaderRight.Dock = "Right"
$pnlHeaderRight.Width = 410
$pnlHeaderRight.BackColor = [System.Drawing.Color]::Transparent
$pnlHeader.Controls.Add($pnlHeaderRight)

$lblLoginBadge = New-Object System.Windows.Forms.Label
$lblLoginBadge.Text = "Chưa đăng nhập"
$lblLoginBadge.Font = $fontSmall
$lblLoginBadge.TextAlign = "MiddleCenter"
$lblLoginBadge.BackColor = $clrDangerSoft
$lblLoginBadge.ForeColor = $clrDangerText
$lblLoginBadge.Location = New-Object System.Drawing.Point(8, 15)
$lblLoginBadge.Size = New-Object System.Drawing.Size(230, 28)
$pnlHeaderRight.Controls.Add($lblLoginBadge)

$btnSwitchAccount = New-Object System.Windows.Forms.Button
$btnSwitchAccount.Text = "Đổi tài khoản"
$btnSwitchAccount.Font = $fontSmall
$btnSwitchAccount.Location = New-Object System.Drawing.Point(246, 14)
$btnSwitchAccount.Size = New-Object System.Drawing.Size(106, 30)
Set-FlatButtonStyle -Btn $btnSwitchAccount -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
$pnlHeaderRight.Controls.Add($btnSwitchAccount)

$btnHelp = New-Object System.Windows.Forms.Button
$btnHelp.Text = ""
$btnHelp.AccessibleName = "Hướng dẫn sử dụng"
$btnHelp.Location = New-Object System.Drawing.Point(360, 12)
$btnHelp.Size = New-Object System.Drawing.Size(34, 34)
Set-FlatButtonStyle -Btn $btnHelp -Back ([System.Drawing.Color]::FromArgb(241, 245, 249)) -Fore $clrPrimary -BorderColor $clrBorder -HoverBack $clrDivider
$btnHelp.Add_Paint({
    param($s, $e)
    $g = $e.Graphics
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $pen = New-Object System.Drawing.Pen($clrPrimary, 1.8)
    $brush = New-Object System.Drawing.SolidBrush($clrPrimary)
    $qFont = New-Object System.Drawing.Font("Segoe UI", 12, [System.Drawing.FontStyle]::Bold)
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = [System.Drawing.StringAlignment]::Center
    $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    try {
        $g.DrawEllipse($pen, 6, 6, $s.Width - 13, $s.Height - 13)
        $rect = New-Object System.Drawing.RectangleF(0, 1, $s.Width, $s.Height)
        $g.DrawString("?", $qFont, $brush, $rect, $sf)
    } finally {
        $pen.Dispose()
        $brush.Dispose()
        $qFont.Dispose()
        $sf.Dispose()
    }
})
$pnlHeaderRight.Controls.Add($btnHelp)
$toolTip.SetToolTip($btnHelp, "Hướng dẫn sử dụng (F1)")

# --- Left Sidebar ---
$pnlSidebar = New-Object System.Windows.Forms.Panel
$pnlSidebar.Dock = "Left"
$pnlSidebar.Width = 340
$pnlSidebar.BackColor = $clrCard
$pnlSidebar.Padding = New-Object System.Windows.Forms.Padding(14, 12, 14, 12)
$pnlSidebar.Add_Paint({
    param($s, $e)
    $pen = New-Object System.Drawing.Pen($clrDivider, 1)
    try {
        $e.Graphics.DrawLine($pen, $s.Width - 1, 0, $s.Width - 1, $s.Height)
    } finally {
        $pen.Dispose()
    }
})

# Sidebar Bottom Action Panel
$pnlSideActions = New-Object System.Windows.Forms.Panel
$pnlSideActions.Dock = "Bottom"
$pnlSideActions.Height = 84
$pnlSideActions.BackColor = $clrCard
$pnlSidebar.Controls.Add($pnlSideActions)

$btnStart = New-Object System.Windows.Forms.Button
$btnStart.Text = "Bắt đầu rà soát"
$btnStart.Font = $fontSection
$btnStart.Location = New-Object System.Drawing.Point(0, 6)
$btnStart.Size = New-Object System.Drawing.Size(311, 38)
$btnStart.Anchor = "Top,Left,Right"
Set-FlatButtonStyle -Btn $btnStart -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
$pnlSideActions.Controls.Add($btnStart)

$btnStop = New-Object System.Windows.Forms.Button
$btnStop.Text = "Dừng"
$btnStop.Font = $fontBodyBold
$btnStop.Location = New-Object System.Drawing.Point(0, 49)
$btnStop.Size = New-Object System.Drawing.Size(311, 30)
$btnStop.Anchor = "Top,Left,Right"
$btnStop.Enabled = $false
Set-FlatButtonStyle -Btn $btnStop -Back $clrDangerSoft -Fore $clrDangerText -BorderColor ([System.Drawing.Color]::FromArgb(254, 202, 202))
$pnlSideActions.Controls.Add($btnStop)

# Sidebar Top: Input Codes
$pnlInputSection = New-Object System.Windows.Forms.Panel
$pnlInputSection.Dock = "Top"
$pnlInputSection.Height = 222
$pnlInputSection.BackColor = $clrCard
$pnlSidebar.Controls.Add($pnlInputSection)

$lblInputTitle = New-Object System.Windows.Forms.Label
$lblInputTitle.Text = "Mã hồ sơ / Mã bệnh nhân"
$lblInputTitle.Font = $fontSection
$lblInputTitle.ForeColor = $clrText
$lblInputTitle.Location = New-Object System.Drawing.Point(0, 0)
$lblInputTitle.Size = New-Object System.Drawing.Size(310, 20)
$pnlInputSection.Controls.Add($lblInputTitle)

$radAuto = New-Object System.Windows.Forms.RadioButton
$radAuto.Text = "Tự động"
$radAuto.Font = $fontSmall
$radAuto.Checked = $true
$radAuto.Location = New-Object System.Drawing.Point(2, 24)
$radAuto.Size = New-Object System.Drawing.Size(80, 20)
$pnlInputSection.Controls.Add($radAuto)

$radTreatment = New-Object System.Windows.Forms.RadioButton
$radTreatment.Text = "Mã hồ sơ (12 số)"
$radTreatment.Font = $fontSmall
$radTreatment.Location = New-Object System.Drawing.Point(86, 24)
$radTreatment.Size = New-Object System.Drawing.Size(120, 20)
$pnlInputSection.Controls.Add($radTreatment)

$radPatient = New-Object System.Windows.Forms.RadioButton
$radPatient.Text = "Mã BN (10 số)"
$radPatient.Font = $fontSmall
$radPatient.Location = New-Object System.Drawing.Point(208, 24)
$radPatient.Size = New-Object System.Drawing.Size(104, 20)
$pnlInputSection.Controls.Add($radPatient)

$txtCodes = New-Object System.Windows.Forms.TextBox
$txtCodes.Multiline = $true
$txtCodes.ScrollBars = "Vertical"
$txtCodes.AcceptsReturn = $true
$txtCodes.Font = $fontMono
$txtCodes.BorderStyle = "FixedSingle"
$txtCodes.Location = New-Object System.Drawing.Point(0, 48)
$txtCodes.Size = New-Object System.Drawing.Size(311, 114)
$txtCodes.Anchor = "Top,Left,Right"
$pnlInputSection.Controls.Add($txtCodes)

$lblCodeCount = New-Object System.Windows.Forms.Label
$lblCodeCount.Text = "Đã nhập: 0 mã (dán từ Excel hoặc mỗi dòng 1 mã)"
$lblCodeCount.Font = $fontSmall
$lblCodeCount.ForeColor = $clrMuted
$lblCodeCount.Location = New-Object System.Drawing.Point(0, 166)
$lblCodeCount.Size = New-Object System.Drawing.Size(311, 18)
$pnlInputSection.Controls.Add($lblCodeCount)

$btnLoadFile = New-Object System.Windows.Forms.Button
$btnLoadFile.Text = "Nạp Excel / TXT"
$btnLoadFile.Font = $fontSmall
$btnLoadFile.Location = New-Object System.Drawing.Point(0, 187)
$btnLoadFile.Size = New-Object System.Drawing.Size(150, 28)
Set-FlatButtonStyle -Btn $btnLoadFile -Back $clrBg -Fore $clrPrimaryDark -BorderColor $clrPrimary -HoverBack $clrDivider
$pnlInputSection.Controls.Add($btnLoadFile)

$btnClearCodes = New-Object System.Windows.Forms.Button
$btnClearCodes.Text = "Xóa danh sách"
$btnClearCodes.Font = $fontSmall
$btnClearCodes.Location = New-Object System.Drawing.Point(160, 187)
$btnClearCodes.Size = New-Object System.Drawing.Size(151, 28)
Set-FlatButtonStyle -Btn $btnClearCodes -Back $clrBg -Fore $clrMuted -BorderColor $clrBorder -HoverBack $clrDivider
$pnlInputSection.Controls.Add($btnClearCodes)

# Sidebar Fill: Rules Checklist (BringToFront so WinForms docks it BETWEEN Top and Bottom!)
$pnlRulesSection = New-Object System.Windows.Forms.Panel
$pnlRulesSection.Dock = "Fill"
$pnlRulesSection.BackColor = $clrCard
$pnlRulesSection.Padding = New-Object System.Windows.Forms.Padding(0, 8, 0, 8)
$pnlSidebar.Controls.Add($pnlRulesSection)
$pnlRulesSection.BringToFront()

$pnlRuleBtns = New-Object System.Windows.Forms.Panel
$pnlRuleBtns.Dock = "Bottom"
$pnlRuleBtns.Height = 36
$pnlRuleBtns.BackColor = $clrCard
$pnlRulesSection.Controls.Add($pnlRuleBtns)

$btnRuleAll = New-Object System.Windows.Forms.Button
$btnRuleAll.Text = "Chọn hết"
$btnRuleAll.Font = $fontSmall
$btnRuleAll.Location = New-Object System.Drawing.Point(0, 6)
$btnRuleAll.Size = New-Object System.Drawing.Size(92, 26)
Set-FlatButtonStyle -Btn $btnRuleAll -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
$pnlRuleBtns.Controls.Add($btnRuleAll)

$btnRuleNone = New-Object System.Windows.Forms.Button
$btnRuleNone.Text = "Bỏ chọn"
$btnRuleNone.Font = $fontSmall
$btnRuleNone.Location = New-Object System.Drawing.Point(98, 6)
$btnRuleNone.Size = New-Object System.Drawing.Size(92, 26)
Set-FlatButtonStyle -Btn $btnRuleNone -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
$pnlRuleBtns.Controls.Add($btnRuleNone)

$btnEditRules = New-Object System.Windows.Forms.Button
$btnEditRules.Text = "Sửa file mục"
$btnEditRules.Font = $fontSmall
$btnEditRules.Location = New-Object System.Drawing.Point(196, 6)
$btnEditRules.Size = New-Object System.Drawing.Size(115, 26)
Set-FlatButtonStyle -Btn $btnEditRules -Back $clrBg -Fore $clrPrimaryDark -BorderColor $clrBorder -HoverBack $clrDivider
$pnlRuleBtns.Controls.Add($btnEditRules)

$chkAllEmrDocs = New-Object System.Windows.Forms.CheckBox
$chkAllEmrDocs.Text = "Rà toàn bộ văn bản EMR"
$chkAllEmrDocs.Font = $fontSmall
$chkAllEmrDocs.ForeColor = $clrPrimaryDark
$chkAllEmrDocs.Dock = "Top"
$chkAllEmrDocs.Height = 24
$pnlRulesSection.Controls.Add($chkAllEmrDocs)

$lblRulesTitle = New-Object System.Windows.Forms.Label
$lblRulesTitle.Text = "Danh mục rà soát ($($script:AllRules.Count) mục)"
$lblRulesTitle.Font = $fontSection
$lblRulesTitle.ForeColor = $clrText
$lblRulesTitle.Dock = "Top"
$lblRulesTitle.Height = 22
$pnlRulesSection.Controls.Add($lblRulesTitle)

$chkRules = New-Object System.Windows.Forms.CheckedListBox
$chkRules.Dock = "Fill"
$chkRules.IntegralHeight = $false
$chkRules.Font = $fontSmall
$chkRules.CheckOnClick = $true
$chkRules.BorderStyle = "FixedSingle"
$chkRules.BackColor = $clrCard
$chkRules.ForeColor = $clrText
foreach ($rule in $script:AllRules) {
    [void]$chkRules.Items.Add($rule.Name, $true)
}
$pnlRulesSection.Controls.Add($chkRules)
# Z-order inside pnlRulesSection: lblRulesTitle (back/top) -> chkAllEmrDocs -> pnlRuleBtns -> chkRules (front/fill)
$lblRulesTitle.SendToBack()
$chkRules.BringToFront()

# --- Right Main Workspace ---
$pnlMain = New-Object System.Windows.Forms.Panel
$pnlMain.Dock = "Fill"
$pnlMain.BackColor = $clrBg
$pnlMain.Padding = New-Object System.Windows.Forms.Padding(16, 12, 16, 10)

# Form Dock Z-order: menuStrip (very top/back) -> pnlHeader (Top) -> pnlSidebar (Left) -> pnlMain (front/Fill)
$form.Controls.Add($pnlSidebar)
$form.Controls.Add($pnlMain)
$pnlHeader.SendToBack()
$menuStrip.SendToBack()
$pnlMain.BringToFront()

# Bottom Progress + Log Panel
$pnlFooter = New-Object System.Windows.Forms.Panel
$pnlFooter.Dock = "Bottom"
$pnlFooter.Height = 96
$pnlFooter.BackColor = $clrBg
$pnlMain.Controls.Add($pnlFooter)

$pbProgress = New-Object System.Windows.Forms.ProgressBar
$pbProgress.Dock = "Top"
$pbProgress.Height = 8
$pbProgress.Style = "Continuous"
$pnlFooter.Controls.Add($pbProgress)

$lblStatus = New-Object System.Windows.Forms.Label
$lblStatus.Text = "Sẵn sàng. Đăng nhập tài khoản HIS để bắt đầu rà soát."
$lblStatus.Font = $fontSmall
$lblStatus.ForeColor = $clrMuted
$lblStatus.Dock = "Bottom"
$lblStatus.Height = 20
$pnlFooter.Controls.Add($lblStatus)

$txtLog = New-Object System.Windows.Forms.TextBox
$txtLog.Multiline = $true
$txtLog.ReadOnly = $true
$txtLog.ScrollBars = "Vertical"
$txtLog.Font = $fontMono
$txtLog.BackColor = $clrCard
$txtLog.ForeColor = $clrMuted
$txtLog.BorderStyle = "FixedSingle"
$txtLog.Dock = "Fill"
$pnlFooter.Controls.Add($txtLog)
$txtLog.BringToFront()

# Top KPI Row
$tblKpi = New-Object System.Windows.Forms.TableLayoutPanel
$tblKpi.Dock = "Top"
$tblKpi.Height = 82
$tblKpi.ColumnCount = 4
$tblKpi.RowCount = 1
$tblKpi.BackColor = $clrBg
$tblKpi.Padding = New-Object System.Windows.Forms.Padding(0, 0, 0, 8)
for ($i = 0; $i -lt 4; $i++) {
    [void]$tblKpi.ColumnStyles.Add((New-Object System.Windows.Forms.ColumnStyle([System.Windows.Forms.SizeType]::Percent, 25)))
}
[void]$tblKpi.RowStyles.Add((New-Object System.Windows.Forms.RowStyle([System.Windows.Forms.SizeType]::Percent, 100)))
$pnlMain.Controls.Add($tblKpi)

function New-KpiCard {
    param([string]$Title, [System.Drawing.Color]$AccentColor, [int]$ColIndex)
    $card = New-BorderedPanel -BackColor $clrCard -BorderColor $clrDivider
    $card.Dock = "Fill"
    $marginRight = if ($ColIndex -lt 3) { 10 } else { 0 }
    $card.Margin = New-Object System.Windows.Forms.Padding(0, 0, $marginRight, 0)
    $card.Add_Paint({
        param($s, $e)
        $bar = New-Object System.Drawing.SolidBrush($s.AccessibleDescription | ForEach-Object { [System.Drawing.ColorTranslator]::FromHtml($_) })
        try {
            $e.Graphics.FillRectangle($bar, 0, 0, 4, $s.Height)
        } finally {
            $bar.Dispose()
        }
    })
    $card.AccessibleDescription = [System.Drawing.ColorTranslator]::ToHtml($AccentColor)

    $lblVal = New-Object System.Windows.Forms.Label
    $lblVal.Text = "0"
    $lblVal.Font = $fontKpiVal
    $lblVal.ForeColor = $AccentColor
    $lblVal.Location = New-Object System.Drawing.Point(16, 8)
    $lblVal.Size = New-Object System.Drawing.Size(180, 34)
    $card.Controls.Add($lblVal)

    $lblT = New-Object System.Windows.Forms.Label
    $lblT.Text = $Title
    $lblT.Font = $fontKpiLbl
    $lblT.ForeColor = $clrMuted
    $lblT.Location = New-Object System.Drawing.Point(18, 44)
    $lblT.Size = New-Object System.Drawing.Size(200, 18)
    $card.Controls.Add($lblT)

    $tblKpi.Controls.Add($card, $ColIndex, 0)
    return $lblVal
}

$lblKpiTotal   = New-KpiCard -Title "Tổng hồ sơ đã rà" -AccentColor $clrPrimary -ColIndex 0
$lblKpiErrorHs = New-KpiCard -Title "Hồ sơ có lỗi / thiếu ký" -AccentColor $clrWarn -ColIndex 1
$lblKpiMissing = New-KpiCard -Title "Văn bản thiếu chữ ký" -AccentColor $clrWarnText -ColIndex 2
$lblKpiReject  = New-KpiCard -Title "Bị từ chối / Lỗi ký số" -AccentColor $clrDanger -ColIndex 3

# Toolbar: Filter Chips + Search + Action Buttons
$pnlToolbar = New-Object System.Windows.Forms.Panel
$pnlToolbar.Dock = "Top"
$pnlToolbar.Height = 46
$pnlToolbar.BackColor = $clrBg
$pnlMain.Controls.Add($pnlToolbar)

$filterDefs = @(
    @{ Key = "ERRORS";   Text = "Tất cả lỗi";   Width = 76 },
    @{ Key = "MISSING";  Text = "Thiếu ký";     Width = 78 },
    @{ Key = "REJECTED"; Text = "Từ chối/Lỗi";  Width = 84 },
    @{ Key = "MYTURN";   Text = "Lượt tôi ký";  Width = 88 },
    @{ Key = "ALL";      Text = "Tất cả VB";    Width = 72 }
)
$script:FilterButtons = @{}
$fx = 0
foreach ($fd in $filterDefs) {
    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = $fd.Text
    $btn.Tag = $fd.Key
    $btn.Font = $fontSmall
    $btn.Location = New-Object System.Drawing.Point($fx, 6)
    $btn.Size = New-Object System.Drawing.Size($fd.Width, 30)
    Set-FlatButtonStyle -Btn $btn -Back $clrCard -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
    $pnlToolbar.Controls.Add($btn)
    $script:FilterButtons[$fd.Key] = $btn
    $fx += ($fd.Width + 5)
}

# Search Box inside Toolbar
$txtSearch = New-Object System.Windows.Forms.TextBox
$txtSearch.Font = $fontBody
$txtSearch.BorderStyle = "FixedSingle"
$txtSearch.Location = New-Object System.Drawing.Point(($fx + 4), 9)
$txtSearch.Size = New-Object System.Drawing.Size(120, 24)
$pnlToolbar.Controls.Add($txtSearch)

# Action Buttons docked Right inside Toolbar
$pnlActionsRight = New-Object System.Windows.Forms.Panel
$pnlActionsRight.Dock = "Right"
$pnlActionsRight.Width = 406
$pnlActionsRight.BackColor = $clrBg
$pnlToolbar.Controls.Add($pnlActionsRight)

$btnViewPdf = New-Object System.Windows.Forms.Button
$btnViewPdf.Text = "Xem PDF"
$btnViewPdf.Font = $fontSmall
$btnViewPdf.Location = New-Object System.Drawing.Point(0, 6)
$btnViewPdf.Size = New-Object System.Drawing.Size(72, 30)
$btnViewPdf.Enabled = $false
Set-FlatButtonStyle -Btn $btnViewPdf -Back $clrCard -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
$pnlActionsRight.Controls.Add($btnViewPdf)

$btnSignHsm = New-Object System.Windows.Forms.Button
$btnSignHsm.Text = "Ký HSM"
$btnSignHsm.Font = $fontBodyBold
$btnSignHsm.Location = New-Object System.Drawing.Point(77, 6)
$btnSignHsm.Size = New-Object System.Drawing.Size(78, 30)
$btnSignHsm.Enabled = $false
Set-FlatButtonStyle -Btn $btnSignHsm -Back $clrSuccess -Fore ([System.Drawing.Color]::White) -HoverBack $clrSuccessText
$pnlActionsRight.Controls.Add($btnSignHsm)

$btnOpenHis = New-Object System.Windows.Forms.Button
$btnOpenHis.Text = "Mở HIS"
$btnOpenHis.Font = $fontSmall
$btnOpenHis.Location = New-Object System.Drawing.Point(160, 6)
$btnOpenHis.Size = New-Object System.Drawing.Size(76, 30)
$btnOpenHis.Enabled = $false
Set-FlatButtonStyle -Btn $btnOpenHis -Back $clrCard -Fore $clrPrimaryDark -BorderColor $clrPrimary -HoverBack $clrDivider
$pnlActionsRight.Controls.Add($btnOpenHis)
$toolTip.SetToolTip($btnOpenHis, "Copy mã hồ sơ và mở HIS Desktop")

$btnExport = New-Object System.Windows.Forms.Button
$btnExport.Text = "Xuất Excel"
$btnExport.Font = $fontBodyBold
$btnExport.Location = New-Object System.Drawing.Point(241, 6)
$btnExport.Size = New-Object System.Drawing.Size(88, 30)
Set-FlatButtonStyle -Btn $btnExport -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
$pnlActionsRight.Controls.Add($btnExport)

$btnCopy = New-Object System.Windows.Forms.Button
$btnCopy.Text = "Copy"
$btnCopy.Font = $fontSmall
$btnCopy.Location = New-Object System.Drawing.Point(334, 6)
$btnCopy.Size = New-Object System.Drawing.Size(70, 30)
Set-FlatButtonStyle -Btn $btnCopy -Back $clrCard -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
$pnlActionsRight.Controls.Add($btnCopy)

# TabControl with 2 DataGridViews
$tabs = New-Object System.Windows.Forms.TabControl
$tabs.Dock = "Fill"
$tabs.Font = $fontBodyBold
$pnlMain.Controls.Add($tabs)
$tblKpi.SendToBack()
$tabs.BringToFront()

$tabDetail = New-Object System.Windows.Forms.TabPage
$tabDetail.Text = "  Chi tiết giấy tờ  "
$tabDetail.BackColor = $clrCard
$tabDetail.Padding = New-Object System.Windows.Forms.Padding(4)
[void]$tabs.TabPages.Add($tabDetail)

$tabSummary = New-Object System.Windows.Forms.TabPage
$tabSummary.Text = "  Tổng hợp theo hồ sơ  "
$tabSummary.BackColor = $clrCard
$tabSummary.Padding = New-Object System.Windows.Forms.Padding(4)
[void]$tabs.TabPages.Add($tabSummary)

$tabCrossCheck = New-Object System.Windows.Forms.TabPage
$tabCrossCheck.Text = "  Thiếu chứng từ theo ngày (0)  "
$tabCrossCheck.BackColor = $clrCard
$tabCrossCheck.Padding = New-Object System.Windows.Forms.Padding(4)
[void]$tabs.TabPages.Add($tabCrossCheck)

function New-StyledGrid {
    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock = "Fill"
    $g.AllowUserToAddRows = $false
    $g.AllowUserToDeleteRows = $false
    $g.AllowUserToResizeRows = $false
    $g.ReadOnly = $true
    $g.MultiSelect = $false
    $g.SelectionMode = "FullRowSelect"
    $g.RowHeadersVisible = $false
    $g.BackgroundColor = $clrCard
    $g.GridColor = $clrDivider
    $g.BorderStyle = "None"
    $g.EnableHeadersVisualStyles = $false
    $g.RowTemplate.Height = 30
    $g.ColumnHeadersHeight = 34
    $g.ColumnHeadersHeightSizeMode = "DisableResizing"
    $g.AutoSizeColumnsMode = "None"
    $g.ColumnHeadersDefaultCellStyle.BackColor = $clrPrimary
    $g.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::White
    $g.ColumnHeadersDefaultCellStyle.Font = $fontBodyBold
    $g.ColumnHeadersDefaultCellStyle.SelectionBackColor = $clrPrimary
    $g.DefaultCellStyle.Font = $fontBody
    $g.DefaultCellStyle.ForeColor = $clrText
    $g.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(207, 250, 254) # #CFFAFE
    $g.DefaultCellStyle.SelectionForeColor = $clrText
    $g.AlternatingRowsDefaultCellStyle.BackColor = $clrBg
    Enable-DoubleBuffer -Control $g
    return $g
}

$dgvDetail = New-StyledGrid
$detailCols = @(
    @{ Name = "TrangThai";        Header = "Trạng thái";       Width = 108 },
    @{ Name = "TreatmentCode";    Header = "Mã hồ sơ";         Width = 112 },
    @{ Name = "PatientCode";      Header = "Mã BN";            Width = 96 },
    @{ Name = "HoTen";            Header = "Họ và tên";        Width = 160 },
    @{ Name = "DotDieuTri";       Header = "Đợt điều trị";     Width = 185 },
    @{ Name = "MatchedRule";      Header = "Mục rà soát";      Width = 165 },
    @{ Name = "DocumentName";     Header = "Tên văn bản EMR";  Width = 220 },
    @{ Name = "UnSignersDisplay"; Header = "Người chưa ký";    Width = 150 },
    @{ Name = "NextSigner";       Header = "Đang chờ ký";      Width = 110 },
    @{ Name = "NextRoom";         Header = "Phòng chờ";        Width = 135 },
    @{ Name = "RejectInfo";       Header = "Từ chối / Lý do";  Width = 180 },
    @{ Name = "CreateTime";       Header = "Ngày tạo";         Width = 120 }
)
foreach ($c in $detailCols) {
    $idx = $dgvDetail.Columns.Add($c.Name, $c.Header)
    $dgvDetail.Columns[$idx].Width = $c.Width
}
$tabDetail.Controls.Add($dgvDetail)

$dgvSummary = New-StyledGrid
$summaryCols = @(
    @{ Name = "TreatmentCode";    Header = "Mã hồ sơ";         Width = 118 },
    @{ Name = "PatientCode";      Header = "Mã BN";            Width = 102 },
    @{ Name = "HoTen";            Header = "Họ và tên";        Width = 180 },
    @{ Name = "VaoVien";          Header = "Vào viện";         Width = 128 },
    @{ Name = "RaVien";           Header = "Ra viện";          Width = 128 },
    @{ Name = "TotalEmrDocs";     Header = "Tổng VB EMR";      Width = 96 },
    @{ Name = "MatchedDocs";      Header = "Khớp danh mục";    Width = 106 },
    @{ Name = "MissingSignCount"; Header = "Thiếu chữ ký";     Width = 100 },
    @{ Name = "RejectedCount";    Header = "Từ chối / Lỗi";    Width = 104 },
    @{ Name = "TrangThaiHoSo";    Header = "Trạng thái hồ sơ"; Width = 148 }
)
foreach ($c in $summaryCols) {
    $idx = $dgvSummary.Columns.Add($c.Name, $c.Header)
    $dgvSummary.Columns[$idx].Width = $c.Width
}
$tabSummary.Controls.Add($dgvSummary)

$dgvCrossCheck = New-StyledGrid
$crossCols = @(
    @{ Name = "TreatmentCode"; Header = "Mã hồ sơ";          Width = 116 },
    @{ Name = "PatientCode";   Header = "Mã BN";             Width = 98 },
    @{ Name = "HoTen";         Header = "Họ và tên";         Width = 165 },
    @{ Name = "NgayPhatSinh";  Header = "Ngày phát sinh";    Width = 110 },
    @{ Name = "LoaiKiemTra";   Header = "Loại kiểm tra";     Width = 128 },
    @{ Name = "QuyTac";        Header = "Quy tắc";           Width = 104 },
    @{ Name = "CanCu";         Header = "Căn cứ phát hiện";  Width = 260 },
    @{ Name = "KetQua";        Header = "Kết quả";           Width = 230 }
)
foreach ($c in $crossCols) {
    $idx = $dgvCrossCheck.Columns.Add($c.Name, $c.Header)
    $dgvCrossCheck.Columns[$idx].Width = $c.Width
}
$tabCrossCheck.Controls.Add($dgvCrossCheck)

# --- Helpers ---
function Write-UiLog {
    param([string]$Message)
    $ts = (Get-Date).ToString("HH:mm:ss")
    $txtLog.AppendText("[$ts] $Message`r`n")
    $lblStatus.Text = $Message
    [System.Windows.Forms.Application]::DoEvents()
}

function Update-CodeCount {
    $codes = @(Split-BulkCodes -RawText $txtCodes.Text)
    $lblCodeCount.Text = "$($codes.Count) mã — dán từ Excel hoặc gõ mỗi dòng 1 mã"
}

function Update-FilterButtonsUi {
    foreach ($kv in $script:FilterButtons.GetEnumerator()) {
        $btn = $kv.Value
        if ($kv.Key -eq $script:ActiveFilter) {
            Set-FlatButtonStyle -Btn $btn -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -BorderColor $clrPrimary -HoverBack $clrPrimaryDark
            $btn.Font = $fontBodyBold
        } else {
            Set-FlatButtonStyle -Btn $btn -Back $clrCard -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
            $btn.Font = $fontSmall
        }
    }
}

function Update-KpiCards {
    $totalHs = $script:AllSummaryRows.Count
    $errorHs = @($script:AllSummaryRows | Where-Object { $_.HasIssue }).Count
    $missing = @($script:AllDocumentRows | Where-Object { $_.TrangThai -eq "Thiếu chữ ký" }).Count
    $rejected = @($script:AllDocumentRows | Where-Object { $_.TrangThai -eq "Bị từ chối" -or $_.TrangThai -eq "Lỗi ký số" }).Count

    $lblKpiTotal.Text = [string]$totalHs
    $lblKpiErrorHs.Text = [string]$errorHs
    $lblKpiMissing.Text = [string]$missing
    $lblKpiReject.Text = [string]$rejected
}

function Get-SelectedDetailDoc {
    if ($dgvDetail.SelectedRows.Count -eq 0) { return $null }
    $row = $dgvDetail.SelectedRows[0]
    return $row.Tag
}

function Get-SelectedTreatmentCode {
    $activeGrid = switch ($tabs.SelectedIndex) {
        1 { $dgvSummary }
        2 { $dgvCrossCheck }
        default { $dgvDetail }
    }
    if ($activeGrid.SelectedRows.Count -eq 0) { return "" }
    $tag = $activeGrid.SelectedRows[0].Tag
    if ($null -eq $tag) { return "" }
    return ([string](Get-SafeProp $tag "TreatmentCode")).Trim()
}

function Get-HisExePath {
    $configured = [string](Get-SafeProp $script:Config "HisExePath")
    if (-not [string]::IsNullOrWhiteSpace($configured)) { return $configured.Trim() }
    return "c:\Users\backup\Downloads\2.51.0\2.51.0\HIS.exe"
}

function Invoke-OpenSelectedOnHis {
    $tc = Get-SelectedTreatmentCode
    if ([string]::IsNullOrWhiteSpace($tc)) {
        [System.Windows.Forms.MessageBox]::Show("Chọn một dòng hồ sơ trong bảng trước.", "Chưa chọn hồ sơ", "OK", "Information") | Out-Null
        return
    }
    [System.Windows.Forms.Clipboard]::SetText($tc)

    $proc = Get-Process -Name "HIS" -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero } | Select-Object -First 1
    if ($null -ne $proc) {
        [void][HisWin32Helper]::ShowWindow($proc.MainWindowHandle, 9)
        [void][HisWin32Helper]::SetForegroundWindow($proc.MainWindowHandle)
        Write-UiLog "Đã copy mã $tc và chuyển sang HIS Desktop (bấm Ctrl+V để tìm)."
        return
    }

    $exePath = Get-HisExePath
    if (Test-Path -LiteralPath $exePath) {
        Start-Process -FilePath $exePath | Out-Null
        Write-UiLog "Đã copy mã $tc và mở HIS Desktop ($exePath)."
    } else {
        Write-UiLog "Đã copy mã $tc nhưng không tìm thấy HIS.exe tại '$exePath'."
        [System.Windows.Forms.MessageBox]::Show("Đã copy mã $tc vào clipboard.`r`nKhông tìm thấy HIS.exe tại:`r`n$exePath`r`n`r`nVào Công cụ → Cấu hình... để chọn lại đường dẫn.", "Không tìm thấy HIS.exe", "OK", "Warning") | Out-Null
    }
}

function Show-ConfigDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Cấu hình"
    $dlg.Size = New-Object System.Drawing.Size(560, 390)
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = "CenterParent"
    $dlg.BackColor = $clrCard
    $dlg.Font = $fontBody
    if ($null -ne $script:AppIcon) { $dlg.Icon = $script:AppIcon }

    $fields = @(
        @{ Key = "HisExePath"; Label = "Đường dẫn HIS.exe"; Value = (Get-HisExePath); Browse = "File" },
        @{ Key = "OutputDir";  Label = "Thư mục lưu Excel"; Value = [string]$script:Config.OutputDir; Browse = "Folder" },
        @{ Key = "AcsBaseUri"; Label = "Máy chủ ACS";       Value = [string]$script:Config.AcsBaseUri; Browse = "" },
        @{ Key = "MosBaseUri"; Label = "Máy chủ MOS";       Value = [string]$script:Config.MosBaseUri; Browse = "" },
        @{ Key = "EmrBaseUri"; Label = "Máy chủ EMR";       Value = [string]$script:Config.EmrBaseUri; Browse = "" },
        @{ Key = "FssBaseUri"; Label = "Máy chủ FSS";       Value = [string]$script:Config.FssBaseUri; Browse = "" }
    )
    $boxes = @{}
    $y = 20
    foreach ($f in $fields) {
        $lbl = New-Object System.Windows.Forms.Label
        $lbl.Text = $f.Label
        $lbl.Font = $fontBodyBold
        $lbl.Location = New-Object System.Drawing.Point(20, ($y + 3))
        $lbl.Size = New-Object System.Drawing.Size(140, 22)
        $dlg.Controls.Add($lbl)

        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Text = $f.Value
        $tb.Font = $fontBody
        $tb.BorderStyle = "FixedSingle"
        $tb.Location = New-Object System.Drawing.Point(165, $y)
        $tb.Size = New-Object System.Drawing.Size($(if ($f.Browse) { 290 } else { 360 }), 24)
        $dlg.Controls.Add($tb)
        $boxes[$f.Key] = $tb

        if ($f.Browse -eq "File") {
            $b = New-Object System.Windows.Forms.Button
            $b.Text = "Chọn..."
            $b.Font = $fontSmall
            $b.Location = New-Object System.Drawing.Point(460, ($y - 1))
            $b.Size = New-Object System.Drawing.Size(65, 26)
            Set-FlatButtonStyle -Btn $b -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
            $b.Add_Click({
                $ofd = New-Object System.Windows.Forms.OpenFileDialog
                $ofd.Filter = "HIS Desktop (HIS.exe)|HIS.exe|Ứng dụng (*.exe)|*.exe"
                if ($ofd.ShowDialog($dlg) -eq [System.Windows.Forms.DialogResult]::OK) {
                    $boxes["HisExePath"].Text = $ofd.FileName
                }
            }.GetNewClosure())
            $dlg.Controls.Add($b)
        } elseif ($f.Browse -eq "Folder") {
            $b = New-Object System.Windows.Forms.Button
            $b.Text = "Chọn..."
            $b.Font = $fontSmall
            $b.Location = New-Object System.Drawing.Point(460, ($y - 1))
            $b.Size = New-Object System.Drawing.Size(65, 26)
            Set-FlatButtonStyle -Btn $b -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
            $b.Add_Click({
                $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
                if (-not [string]::IsNullOrWhiteSpace($boxes["OutputDir"].Text)) {
                    $fbd.SelectedPath = $boxes["OutputDir"].Text
                }
                if ($fbd.ShowDialog($dlg) -eq [System.Windows.Forms.DialogResult]::OK) {
                    $boxes["OutputDir"].Text = $fbd.SelectedPath
                }
            }.GetNewClosure())
            $dlg.Controls.Add($b)
        }
        $y += 42
    }

    $btnSave = New-Object System.Windows.Forms.Button
    $btnSave.Text = "Lưu cấu hình"
    $btnSave.Font = $fontBodyBold
    $btnSave.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnSave.Location = New-Object System.Drawing.Point(312, 294)
    $btnSave.Size = New-Object System.Drawing.Size(116, 34)
    Set-FlatButtonStyle -Btn $btnSave -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
    $dlg.Controls.Add($btnSave)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Hủy"
    $btnCancel.Font = $fontBody
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Location = New-Object System.Drawing.Point(435, 294)
    $btnCancel.Size = New-Object System.Drawing.Size(90, 34)
    Set-FlatButtonStyle -Btn $btnCancel -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
    $dlg.Controls.Add($btnCancel)

    $dlg.AcceptButton = $btnSave
    $dlg.CancelButton = $btnCancel
    if ($dlg.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        $newCfg = [PSCustomObject]@{
            AcsBaseUri      = $boxes["AcsBaseUri"].Text.Trim()
            MosBaseUri      = $boxes["MosBaseUri"].Text.Trim()
            EmrBaseUri      = $boxes["EmrBaseUri"].Text.Trim()
            FssBaseUri      = $boxes["FssBaseUri"].Text.Trim()
            ApplicationCode = [string]$script:Config.ApplicationCode
            OutputDir       = $boxes["OutputDir"].Text.Trim()
            LastUsername    = [string]$script:Config.LastUsername
            HisExePath      = $boxes["HisExePath"].Text.Trim()
        }
        Save-HisToolConfig -Config $newCfg
        $script:Config = $newCfg
        Write-UiLog "Đã lưu cấu hình."
    }
    $dlg.Dispose()
}

function Reload-AuditRulesList {
    $checkedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    for ($i = 0; $i -lt $chkRules.Items.Count; $i++) {
        if ($chkRules.GetItemChecked($i)) {
            [void]$checkedNames.Add([string]$chkRules.Items[$i])
        }
    }
    $script:AllRules = @(Get-AuditRules)
    $chkRules.Items.Clear()
    foreach ($rule in $script:AllRules) {
        $isChecked = ($checkedNames.Count -eq 0 -or $checkedNames.Contains($rule.Name))
        [void]$chkRules.Items.Add($rule.Name, $isChecked)
    }
    $lblRulesTitle.Text = "Danh mục rà soát ($($script:AllRules.Count) mục)"
    Write-UiLog "Đã tải lại $($script:AllRules.Count) mục từ audit_rules.json."
}

function Update-ActionButtonsState {
    $doc = Get-SelectedDetailDoc
    $hasDoc = ($null -ne $doc)
    $hasAnyTreatment = (-not [string]::IsNullOrWhiteSpace((Get-SelectedTreatmentCode)))
    $btnViewPdf.Enabled = $hasDoc
    $btnOpenHis.Enabled = $hasAnyTreatment
    $canSign = ($hasDoc -and [bool](Get-SafeProp $doc "IsMyTurn") -and $null -ne $script:Session)
    $btnSignHsm.Enabled = $canSign
    if ($canSign) {
        Set-FlatButtonStyle -Btn $btnSignHsm -Back $clrSuccess -Fore ([System.Drawing.Color]::White) -HoverBack $clrSuccessText
    } else {
        Set-FlatButtonStyle -Btn $btnSignHsm -Back $clrDivider -Fore $clrMuted -BorderColor $clrBorder -HoverBack $clrDivider
    }
}

function Refresh-DetailGrid {
    $search = ConvertTo-NormalizedText -Text $txtSearch.Text
    $script:FilteredDocRows.Clear()
    $dgvDetail.SuspendLayout()
    $dgvDetail.Rows.Clear()

    foreach ($d in $script:AllDocumentRows) {
        $matchFilter = switch ($script:ActiveFilter) {
            "ERRORS"   { $d.Severity -gt 0 }
            "MISSING"  { $d.TrangThai -eq "Thiếu chữ ký" }
            "REJECTED" { ($d.TrangThai -eq "Bị từ chối" -or $d.TrangThai -eq "Lỗi ký số") }
            "MYTURN"   { [bool]$d.IsMyTurn }
            default    { $true }
        }
        if (-not $matchFilter) { continue }

        if (-not [string]::IsNullOrWhiteSpace($search)) {
            $hay = ConvertTo-NormalizedText -Text "$($d.TreatmentCode) $($d.PatientCode) $($d.HoTen) $($d.MatchedRule) $($d.DocumentName) $($d.UnSignersDisplay) $($d.NextSigner) $($d.RejectInfo)"
            if (-not $hay.Contains($search)) { continue }
        }

        [void]$script:FilteredDocRows.Add($d)
        $rIdx = $dgvDetail.Rows.Add(
            $d.TrangThai,
            $d.TreatmentCode,
            $d.PatientCode,
            $d.HoTen,
            $d.DotDieuTri,
            $d.MatchedRule,
            $d.DocumentName,
            $d.UnSignersDisplay,
            $d.NextSigner,
            $d.NextRoom,
            $d.RejectInfo,
            $d.CreateTime
        )
        $dgvDetail.Rows[$rIdx].Tag = $d
    }

    $dgvDetail.ResumeLayout()
    Update-ActionButtonsState
}

function Refresh-SummaryGrid {
    $dgvSummary.SuspendLayout()
    $dgvSummary.Rows.Clear()
    foreach ($s in $script:AllSummaryRows) {
        $rIdx = $dgvSummary.Rows.Add(
            $s.TreatmentCode,
            $s.PatientCode,
            $s.HoTen,
            $s.VaoVien,
            $s.RaVien,
            $s.TotalEmrDocs,
            $s.MatchedDocs,
            $s.MissingSignCount,
            $s.RejectedCount,
            $s.TrangThaiHoSo
        )
        $dgvSummary.Rows[$rIdx].Tag = $s
    }
    $dgvSummary.ResumeLayout()
}

function Refresh-CrossCheckGrid {
    $search = ConvertTo-NormalizedText -Text $txtSearch.Text
    $script:FilteredCrossCheckRows.Clear()
    $dgvCrossCheck.SuspendLayout()
    $dgvCrossCheck.Rows.Clear()
    foreach ($cc in $script:AllCrossCheckRows) {
        if (-not [string]::IsNullOrWhiteSpace($search)) {
            $hay = ConvertTo-NormalizedText -Text "$($cc.TreatmentCode) $($cc.PatientCode) $($cc.HoTen) $($cc.NgayPhatSinh) $($cc.LoaiKiemTra) $($cc.CanCu) $($cc.KetQua)"
            if (-not $hay.Contains($search)) { continue }
        }
        [void]$script:FilteredCrossCheckRows.Add($cc)
        $rIdx = $dgvCrossCheck.Rows.Add(
            $cc.TreatmentCode,
            $cc.PatientCode,
            $cc.HoTen,
            $cc.NgayPhatSinh,
            $cc.LoaiKiemTra,
            $cc.QuyTac,
            $cc.CanCu,
            $cc.KetQua
        )
        $dgvCrossCheck.Rows[$rIdx].Tag = $cc
    }
    $dgvCrossCheck.ResumeLayout()
    $tabCrossCheck.Text = "  Thiếu chứng từ theo ngày ($($script:AllCrossCheckRows.Count))  "
}

function Get-SelectedRules {
    $selected = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $chkRules.Items.Count; $i++) {
        if ($chkRules.GetItemChecked($i) -and $i -lt $script:AllRules.Count) {
            [void]$selected.Add($script:AllRules[$i])
        }
    }
    return $selected.ToArray()
}

function Update-LoginBadge {
    if ($null -ne $script:Session) {
        $displayName = if (-not [string]::IsNullOrWhiteSpace($script:Session.UserName)) { $script:Session.UserName } else { $script:Session.LoginName }
        $lblLoginBadge.Text = "Tài khoản: $displayName"
        $lblLoginBadge.BackColor = $clrSuccessSoft
        $lblLoginBadge.ForeColor = $clrSuccessText
    } else {
        $lblLoginBadge.Text = "Chưa đăng nhập"
        $lblLoginBadge.BackColor = $clrDangerSoft
        $lblLoginBadge.ForeColor = $clrDangerText
    }
}

function Show-LoginDialog {
    param(
        [switch]$AllowCancel,
        $OwnerForm = $null
    )
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Đăng nhập HIS"
    $dlg.Size = New-Object System.Drawing.Size(430, 315)
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = if ($null -ne $OwnerForm) { "CenterParent" } else { "CenterScreen" }
    $dlg.BackColor = $clrCard
    $dlg.Font = $fontBody
    if ($null -ne $script:AppIcon) { $dlg.Icon = $script:AppIcon }
    $dlg.Add_Paint({
        param($s, $e)
        $bar = New-Object System.Drawing.SolidBrush($clrPrimary)
        try {
            $e.Graphics.FillRectangle($bar, 0, 0, $s.ClientSize.Width, 5)
        } finally {
            $bar.Dispose()
        }
    })

    $picDlgLogo = New-Object System.Windows.Forms.PictureBox
    $picDlgLogo.Location = New-Object System.Drawing.Point(24, 18)
    $picDlgLogo.Size = New-Object System.Drawing.Size(38, 38)
    $picDlgLogo.SizeMode = "Zoom"
    $picDlgLogo.BackColor = [System.Drawing.Color]::Transparent
    if (Test-Path -LiteralPath $script:LogoPngPath) {
        try { $picDlgLogo.Image = [System.Drawing.Image]::FromFile($script:LogoPngPath) } catch {}
    }
    $dlg.Controls.Add($picDlgLogo)

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = "Đăng nhập HIS"
    $lblH.Font = $fontTitle
    $lblH.ForeColor = $clrText
    $lblH.Location = New-Object System.Drawing.Point(70, 16)
    $lblH.Size = New-Object System.Drawing.Size(320, 26)
    $dlg.Controls.Add($lblH)

    $lblDesc = New-Object System.Windows.Forms.Label
    $lblDesc.Text = "Dùng tài khoản HIS để tra cứu hồ sơ EMR và ký số HSM."
    $lblDesc.Font = $fontSmall
    $lblDesc.ForeColor = $clrMuted
    $lblDesc.Location = New-Object System.Drawing.Point(71, 42)
    $lblDesc.Size = New-Object System.Drawing.Size(325, 18)
    $dlg.Controls.Add($lblDesc)

    $lblU = New-Object System.Windows.Forms.Label
    $lblU.Text = "Tài khoản"
    $lblU.Font = $fontBodyBold
    $lblU.Location = New-Object System.Drawing.Point(24, 74)
    $lblU.Size = New-Object System.Drawing.Size(120, 20)
    $dlg.Controls.Add($lblU)

    $tbUser = New-Object System.Windows.Forms.TextBox
    $tbUser.Font = $fontBody
    $tbUser.BorderStyle = "FixedSingle"
    $tbUser.Location = New-Object System.Drawing.Point(24, 96)
    $tbUser.Size = New-Object System.Drawing.Size(366, 26)
    $tbUser.Text = [string]$script:Config.LastUsername
    $dlg.Controls.Add($tbUser)

    $lblP = New-Object System.Windows.Forms.Label
    $lblP.Text = "Mật khẩu"
    $lblP.Font = $fontBodyBold
    $lblP.Location = New-Object System.Drawing.Point(24, 130)
    $lblP.Size = New-Object System.Drawing.Size(120, 20)
    $dlg.Controls.Add($lblP)

    $tbPass = New-Object System.Windows.Forms.TextBox
    $tbPass.Font = $fontBody
    $tbPass.BorderStyle = "FixedSingle"
    $tbPass.UseSystemPasswordChar = $true
    $tbPass.Location = New-Object System.Drawing.Point(24, 152)
    $tbPass.Size = New-Object System.Drawing.Size(366, 26)
    $dlg.Controls.Add($tbPass)

    $lblErr = New-Object System.Windows.Forms.Label
    $lblErr.Text = ""
    $lblErr.Font = $fontSmall
    $lblErr.ForeColor = $clrDangerText
    $lblErr.Location = New-Object System.Drawing.Point(24, 184)
    $lblErr.Size = New-Object System.Drawing.Size(366, 34)
    $dlg.Controls.Add($lblErr)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Đăng nhập"
    $btnOk.Font = $fontBodyBold
    $btnOk.Location = New-Object System.Drawing.Point(180, 226)
    $btnOk.Size = New-Object System.Drawing.Size(112, 34)
    Set-FlatButtonStyle -Btn $btnOk -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
    $dlg.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = if ($AllowCancel) { "Hủy" } else { "Thoát" }
    $btnCancel.Font = $fontBody
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Location = New-Object System.Drawing.Point(300, 226)
    $btnCancel.Size = New-Object System.Drawing.Size(90, 34)
    Set-FlatButtonStyle -Btn $btnCancel -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
    $dlg.Controls.Add($btnCancel)

    $btnOk.Add_Click({
        $u = $tbUser.Text.Trim()
        $p = $tbPass.Text
        if ([string]::IsNullOrWhiteSpace($u) -or [string]::IsNullOrWhiteSpace($p)) {
            $lblErr.Text = "Nhập đầy đủ tài khoản và mật khẩu."
            return
        }
        $btnOk.Enabled = $false
        $btnCancel.Enabled = $false
        $lblErr.ForeColor = $clrMuted
        $lblErr.Text = "Đang đăng nhập..."
        [System.Windows.Forms.Application]::DoEvents()
        try {
            $newSession = Connect-HisAcs -Username $u -Password $p -Config $script:Config
            if ($null -ne $script:Session) {
                Disconnect-HisAcs -Session $script:Session
            }
            $script:Session = $newSession
            $script:Config.LastUsername = $u
            Save-HisToolConfig -Config $script:Config
            $dlg.DialogResult = [System.Windows.Forms.DialogResult]::OK
            $dlg.Close()
        } catch {
            $lblErr.ForeColor = $clrDangerText
            $lblErr.Text = $_.Exception.Message
            $btnOk.Enabled = $true
            $btnCancel.Enabled = $true
            $tbPass.SelectAll()
            $tbPass.Focus()
        }
    })

    $dlg.Add_Shown({
        if ([string]::IsNullOrWhiteSpace($tbUser.Text)) {
            $tbUser.Focus()
        } else {
            $tbPass.Focus()
        }
    })

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel
    $res = if ($null -ne $OwnerForm) { $dlg.ShowDialog($OwnerForm) } else { $dlg.ShowDialog() }
    $dlg.Dispose()
    return ($res -eq [System.Windows.Forms.DialogResult]::OK)
}

function Show-HelpDialog {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Hướng dẫn sử dụng"
    $dlg.Size = New-Object System.Drawing.Size(620, 500)
    $dlg.MinimumSize = New-Object System.Drawing.Size(520, 400)
    $dlg.StartPosition = "CenterParent"
    $dlg.BackColor = $clrCard
    $dlg.Font = $fontBody
    if ($null -ne $script:AppIcon) { $dlg.Icon = $script:AppIcon }
    $dlg.Add_Paint({
        param($s, $e)
        $bar = New-Object System.Drawing.SolidBrush($clrPrimary)
        try {
            $e.Graphics.FillRectangle($bar, 0, 0, $s.ClientSize.Width, 4)
        } finally {
            $bar.Dispose()
        }
    })

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = "Hướng dẫn sử dụng"
    $lblH.Font = $fontTitle
    $lblH.ForeColor = $clrPrimary
    $lblH.Location = New-Object System.Drawing.Point(20, 14)
    $lblH.Size = New-Object System.Drawing.Size(400, 26)
    $dlg.Controls.Add($lblH)

    $rtb = New-Object System.Windows.Forms.RichTextBox
    $rtb.ReadOnly = $true
    $rtb.BorderStyle = "FixedSingle"
    $rtb.BackColor = $clrBg
    $rtb.ForeColor = $clrText
    $rtb.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)
    $rtb.Location = New-Object System.Drawing.Point(20, 48)
    $rtb.Size = New-Object System.Drawing.Size(564, 356)
    $rtb.Anchor = "Top,Bottom,Left,Right"
    $rtb.Text = @(
        "1. Nhập danh sách mã",
        "   Dán mã từ Excel, gõ mỗi dòng một mã hoặc bấm ""Nạp Excel / TXT"" để chọn file .xlsx, .csv, .txt. Khi nạp file Excel, bạn chọn đúng sheet và cột chứa mã trước khi thêm vào danh sách.",
        "   Ở chế độ ""Mã BN (10 số)"", app tự lấy toàn bộ các đợt điều trị của bệnh nhân đó.",
        "",
        "2. Rà soát chữ ký EMR",
        "   Mặc định app lọc theo 24 mục giấy tờ trong file audit_rules.json (bấm ""Sửa file mục"" nếu cần thêm từ khóa). Nếu muốn kiểm tra không sót bất kỳ tờ nào, tick ""Rà toàn bộ văn bản EMR"".",
        "   Bấm ""Bắt đầu rà soát"" để chạy. App bỏ qua văn bản đã hủy, tự phân trang với hồ sơ có trên 200 văn bản và hiển thị ký hiệu bệnh nhân là [Bệnh nhân].",
        "",
        "3. Xem PDF và ký số HSM",
        "   Nhấp đúp một dòng (hoặc bấm ""Xem PDF"") để mở file PDF kiểm tra. Nút ""Ký số (HSM)"" chỉ bật khi văn bản đang ở lượt ký của tài khoản bạn đang đăng nhập; hãy kiểm tra nội dung PDF trước khi bấm xác nhận ký.",
        "",
        "4. Đối chiếu chứng từ theo ngày",
        "   Mở menu ""Đối chiếu theo ngày"" ở thanh trên cùng để bật/tắt 6 quy tắc: CLVT/MRI — biên bản hội chẩn (cùng ngày), y lệnh thuốc — phiếu công khai (theo đợt điều trị, ký 1 lần lúc ra viện), tờ điều trị — phiếu chăm sóc (cùng ngày), tờ điều trị — phiếu theo dõi chức năng sống (cùng ngày), truyền máu và phẫu thuật — biên bản hội chẩn (±1 ngày). Kết quả nằm ở tab ""Thiếu chứng từ theo ngày"".",
        "",
        "5. Mở trên HIS Desktop & xuất kết quả",
        "   Chọn một dòng rồi bấm ""Mở HIS"" để copy mã hồ sơ và chuyển sang HIS Desktop (bấm Ctrl+V để tìm). Bấm ""Xuất Excel"" để lưu file .xlsx gồm 3 sheet (giữ nguyên số 0 đầu), hoặc ""Copy"" để dán nhanh sang Excel.",
        "",
        "6. Phím tắt & tài khoản",
        "   Nhấn F1 để mở lại hướng dẫn này. Bấm ""Đổi tài khoản"" ở góc trên bên phải khi cần đăng nhập người dùng khác."
    ) -join "`r`n"
    $dlg.Controls.Add($rtb)

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = "Đóng"
    $btnClose.Font = $fontBodyBold
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnClose.Location = New-Object System.Drawing.Point(488, 414)
    $btnClose.Size = New-Object System.Drawing.Size(96, 34)
    $btnClose.Anchor = "Bottom,Right"
    Set-FlatButtonStyle -Btn $btnClose -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
    $dlg.Controls.Add($btnClose)

    $dlg.AcceptButton = $btnClose
    $dlg.CancelButton = $btnClose
    [void]$dlg.ShowDialog($form)
    $dlg.Dispose()
}

function Show-ConfirmSignDialog {
    param($Doc)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Xác nhận ký số HSM / Ký điện tử"
    $dlg.Size = New-Object System.Drawing.Size(500, 320)
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = "CenterParent"
    $dlg.BackColor = $clrCard
    $dlg.Font = $fontBody

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = "Xác nhận ký văn bản EMR"
    $lblH.Font = $fontTitle
    $lblH.ForeColor = $clrPrimary
    $lblH.Location = New-Object System.Drawing.Point(20, 14)
    $lblH.Size = New-Object System.Drawing.Size(440, 26)
    $dlg.Controls.Add($lblH)

    $infoText = @(
        "Văn bản: $($Doc.DocumentName)",
        "Mã văn bản: $($Doc.DocumentCode)",
        "Mã hồ sơ: $($Doc.TreatmentCode)  |  Mã BN: $($Doc.PatientCode)",
        "Bệnh nhân: $($Doc.HoTen)",
        "Tài khoản ký: $($script:Session.LoginName)"
    ) -join "`r`n"

    $txtInfo = New-Object System.Windows.Forms.TextBox
    $txtInfo.Multiline = $true
    $txtInfo.ReadOnly = $true
    $txtInfo.Text = $infoText
    $txtInfo.BackColor = $clrBg
    $txtInfo.BorderStyle = "FixedSingle"
    $txtInfo.Location = New-Object System.Drawing.Point(20, 50)
    $txtInfo.Size = New-Object System.Drawing.Size(444, 114)
    $dlg.Controls.Add($txtInfo)

    $chkElectronic = New-Object System.Windows.Forms.CheckBox
    $chkElectronic.Text = "Ký điện tử nội bộ (bỏ chọn nếu dùng chứng thư số HSM)"
    $chkElectronic.Font = $fontSmall
    $chkElectronic.ForeColor = $clrText
    $chkElectronic.Location = New-Object System.Drawing.Point(20, 174)
    $chkElectronic.Size = New-Object System.Drawing.Size(444, 24)
    $dlg.Controls.Add($chkElectronic)

    $lblWarn = New-Object System.Windows.Forms.Label
    $lblWarn.Text = "Hãy mở Xem PDF để kiểm tra nội dung trước khi ký."
    $lblWarn.Font = $fontSmall
    $lblWarn.ForeColor = $clrWarnText
    $lblWarn.Location = New-Object System.Drawing.Point(20, 200)
    $lblWarn.Size = New-Object System.Drawing.Size(444, 18)
    $dlg.Controls.Add($lblWarn)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Xác nhận ký"
    $btnOk.Font = $fontBodyBold
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnOk.Location = New-Object System.Drawing.Point(244, 232)
    $btnOk.Size = New-Object System.Drawing.Size(116, 34)
    Set-FlatButtonStyle -Btn $btnOk -Back $clrSuccess -Fore ([System.Drawing.Color]::White) -HoverBack $clrSuccessText
    $dlg.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Hủy"
    $btnCancel.Font = $fontBody
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Location = New-Object System.Drawing.Point(368, 232)
    $btnCancel.Size = New-Object System.Drawing.Size(96, 34)
    Set-FlatButtonStyle -Btn $btnCancel -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
    $dlg.Controls.Add($btnCancel)

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel

    $res = $dlg.ShowDialog($form)
    $useElec = [bool]$chkElectronic.Checked
    $dlg.Dispose()
    return [PSCustomObject]@{ Confirmed = ($res -eq [System.Windows.Forms.DialogResult]::OK); UseElectronic = $useElec }
}

function Invoke-PreviewSelectedPdf {
    $doc = Get-SelectedDetailDoc
    if ($null -eq $doc) { return }
    if ($null -eq $script:Session) {
        if (-not (Show-LoginDialog -AllowCancel -OwnerForm $form)) { return }
        Update-LoginBadge
        Update-ActionButtonsState
    }
    try {
        Write-UiLog "Đang tải PDF '$($doc.DocumentName)'..."
        $pdfPath = Get-EmrDocumentPreviewPdf -Session $script:Session `
            -DocumentId $doc.DocumentId `
            -DocumentCode $doc.DocumentCode `
            -DocumentName $doc.DocumentName `
            -LastVersionUrl $doc.LastVersionUrl
        Start-Process -FilePath $pdfPath | Out-Null
        Write-UiLog "Đã mở PDF: $pdfPath"
    } catch {
        Write-UiLog "Lỗi mở PDF: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Lỗi xem PDF", "OK", "Error") | Out-Null
    }
}

function Invoke-ReAuditSingleTreatment {
    param([string]$TreatmentCode)
    if (-not $script:TreatmentMap.ContainsKey($TreatmentCode)) { return }
    $tr = $script:TreatmentMap[$TreatmentCode]
    $rules = @(Get-SelectedRules)
    $audit = Invoke-TreatmentSignatureAudit -Session $script:Session -Treatment $tr -SelectedRules $rules -IncludeAllDocs:$chkAllEmrDocs.Checked

    for ($i = $script:AllSummaryRows.Count - 1; $i -ge 0; $i--) {
        if ($script:AllSummaryRows[$i].TreatmentCode -eq $TreatmentCode) {
            $script:AllSummaryRows.RemoveAt($i)
        }
    }
    [void]$script:AllSummaryRows.Add($audit.TreatmentSummary)

    for ($i = $script:AllDocumentRows.Count - 1; $i -ge 0; $i--) {
        if ($script:AllDocumentRows[$i].TreatmentCode -eq $TreatmentCode) {
            $script:AllDocumentRows.RemoveAt($i)
        }
    }
    foreach ($d in @($audit.Documents)) {
        [void]$script:AllDocumentRows.Add($d)
    }

    Update-KpiCards
    Refresh-DetailGrid
    Refresh-SummaryGrid
}

# --- Events ---
$txtCodes.Add_TextChanged({ Update-CodeCount })
$txtSearch.Add_TextChanged({
    Refresh-DetailGrid
    Refresh-CrossCheckGrid
})
$btnSwitchAccount.Add_Click({
    if (Show-LoginDialog -AllowCancel -OwnerForm $form) {
        Update-LoginBadge
        Update-ActionButtonsState
        Write-UiLog "Đã đổi tài khoản sang $($script:Session.LoginName)."
    }
})
$btnHelp.Add_Click({ Show-HelpDialog })
$form.Add_KeyDown({
    param($s, $e)
    if ($e.KeyCode -eq [System.Windows.Forms.Keys]::F1) {
        $e.SuppressKeyPress = $true
        Show-HelpDialog
    }
})

function Show-ExcelImportDialog {
    param([Parameter(Mandatory = $true)]$WorkbookInfo)
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = "Nạp danh sách mã từ Excel (.xlsx)"
    $dlg.Size = New-Object System.Drawing.Size(520, 390)
    $dlg.FormBorderStyle = "FixedDialog"
    $dlg.MaximizeBox = $false
    $dlg.MinimizeBox = $false
    $dlg.StartPosition = "CenterParent"
    $dlg.BackColor = $clrCard
    $dlg.Font = $fontBody

    $lblH = New-Object System.Windows.Forms.Label
    $lblH.Text = "Chọn sheet và cột chứa mã"
    $lblH.Font = $fontTitle
    $lblH.ForeColor = $clrPrimary
    $lblH.Location = New-Object System.Drawing.Point(20, 14)
    $lblH.Size = New-Object System.Drawing.Size(460, 26)
    $dlg.Controls.Add($lblH)

    $lblFile = New-Object System.Windows.Forms.Label
    $lblFile.Text = "File: $([System.IO.Path]::GetFileName($WorkbookInfo.FilePath))"
    $lblFile.Font = $fontSmall
    $lblFile.ForeColor = $clrMuted
    $lblFile.Location = New-Object System.Drawing.Point(20, 42)
    $lblFile.Size = New-Object System.Drawing.Size(460, 18)
    $dlg.Controls.Add($lblFile)

    $lblSheet = New-Object System.Windows.Forms.Label
    $lblSheet.Text = "Chọn Sheet:"
    $lblSheet.Font = $fontBodyBold
    $lblSheet.Location = New-Object System.Drawing.Point(20, 72)
    $lblSheet.Size = New-Object System.Drawing.Size(110, 22)
    $dlg.Controls.Add($lblSheet)

    $cboSheet = New-Object System.Windows.Forms.ComboBox
    $cboSheet.DropDownStyle = "DropDownList"
    $cboSheet.Font = $fontBody
    $cboSheet.Location = New-Object System.Drawing.Point(136, 69)
    $cboSheet.Size = New-Object System.Drawing.Size(344, 24)
    foreach ($sh in @($WorkbookInfo.Sheets)) {
        [void]$cboSheet.Items.Add($sh.Name)
    }
    $dlg.Controls.Add($cboSheet)

    $lblCol = New-Object System.Windows.Forms.Label
    $lblCol.Text = "Cột chứa mã:"
    $lblCol.Font = $fontBodyBold
    $lblCol.Location = New-Object System.Drawing.Point(20, 108)
    $lblCol.Size = New-Object System.Drawing.Size(110, 22)
    $dlg.Controls.Add($lblCol)

    $cboCol = New-Object System.Windows.Forms.ComboBox
    $cboCol.DropDownStyle = "DropDownList"
    $cboCol.Font = $fontBody
    $cboCol.Location = New-Object System.Drawing.Point(136, 105)
    $cboCol.Size = New-Object System.Drawing.Size(344, 24)
    $dlg.Controls.Add($cboCol)

    $chkSkipHeader = New-Object System.Windows.Forms.CheckBox
    $chkSkipHeader.Text = "Bỏ qua dòng tiêu đề (dòng 1)"
    $chkSkipHeader.Font = $fontSmall
    $chkSkipHeader.Checked = $true
    $chkSkipHeader.Location = New-Object System.Drawing.Point(136, 138)
    $chkSkipHeader.Size = New-Object System.Drawing.Size(300, 22)
    $dlg.Controls.Add($chkSkipHeader)

    $lblPrev = New-Object System.Windows.Forms.Label
    $lblPrev.Text = "Xem trước dữ liệu cột đã chọn:"
    $lblPrev.Font = $fontSmall
    $lblPrev.ForeColor = $clrMuted
    $lblPrev.Location = New-Object System.Drawing.Point(20, 168)
    $lblPrev.Size = New-Object System.Drawing.Size(300, 18)
    $dlg.Controls.Add($lblPrev)

    $txtPreview = New-Object System.Windows.Forms.TextBox
    $txtPreview.Multiline = $true
    $txtPreview.ReadOnly = $true
    $txtPreview.ScrollBars = "Vertical"
    $txtPreview.Font = $fontMono
    $txtPreview.BackColor = $clrBg
    $txtPreview.BorderStyle = "FixedSingle"
    $txtPreview.Location = New-Object System.Drawing.Point(20, 188)
    $txtPreview.Size = New-Object System.Drawing.Size(460, 102)
    $dlg.Controls.Add($txtPreview)

    $btnOk = New-Object System.Windows.Forms.Button
    $btnOk.Text = "Nạp mã"
    $btnOk.Font = $fontBodyBold
    $btnOk.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $btnOk.Location = New-Object System.Drawing.Point(268, 304)
    $btnOk.Size = New-Object System.Drawing.Size(110, 34)
    Set-FlatButtonStyle -Btn $btnOk -Back $clrPrimary -Fore ([System.Drawing.Color]::White) -HoverBack $clrPrimaryDark
    $dlg.Controls.Add($btnOk)

    $btnCancel = New-Object System.Windows.Forms.Button
    $btnCancel.Text = "Hủy"
    $btnCancel.Font = $fontBody
    $btnCancel.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $btnCancel.Location = New-Object System.Drawing.Point(386, 304)
    $btnCancel.Size = New-Object System.Drawing.Size(94, 34)
    Set-FlatButtonStyle -Btn $btnCancel -Back $clrBg -Fore $clrText -BorderColor $clrBorder -HoverBack $clrDivider
    $dlg.Controls.Add($btnCancel)

    $script:DlgCurrentCols = @()
    $updatePreview = {
        $ci = $cboCol.SelectedIndex
        if ($ci -lt 0 -or $ci -ge $script:DlgCurrentCols.Count) {
            $txtPreview.Text = ""
            return
        }
        $colObj = $script:DlgCurrentCols[$ci]
        $samples = @($colObj.Samples)
        $startR = if ($chkSkipHeader.Checked) { 1 } else { 0 }
        $lines = New-Object System.Collections.Generic.List[string]
        for ($i = $startR; $i -lt $samples.Count -and $lines.Count -lt 5; $i++) {
            [void]$lines.Add("Dòng $($i + 1): $($samples[$i])")
        }
        $txtPreview.Text = if ($lines.Count -gt 0) { $lines -join "`r`n" } else { "(Không có dữ liệu xem trước)" }
    }

    $populateCols = {
        $si = $cboSheet.SelectedIndex
        if ($si -lt 0 -or $si -ge @($WorkbookInfo.Sheets).Count) { return }
        $sh = @($WorkbookInfo.Sheets)[$si]
        $script:DlgCurrentCols = @($sh.Columns)
        $cboCol.Items.Clear()
        $bestIdx = 0
        $bestScore = 0
        for ($i = 0; $i -lt $script:DlgCurrentCols.Count; $i++) {
            $colObj = $script:DlgCurrentCols[$i]
            [void]$cboCol.Items.Add($colObj.Label)
            $normH = ConvertTo-NormalizedText -Text ([string]$colObj.Header)
            $score = 0
            if ($normH -match 'ma ho so|ma dieu tri|treatment') { $score = 4 }
            elseif ($normH -match 'ma bn|ma benh nhan|patient') { $score = 3 }
            elseif ($normH -match '\bma\b') { $score = 2 }
            if ($score -gt $bestScore) {
                $bestScore = $score
                $bestIdx = $i
            }
        }
        if ($cboCol.Items.Count -gt 0) {
            $cboCol.SelectedIndex = $bestIdx
        }
        & $updatePreview
    }

    $cboSheet.Add_SelectedIndexChanged($populateCols)
    $cboCol.Add_SelectedIndexChanged($updatePreview)
    $chkSkipHeader.Add_CheckedChanged($updatePreview)

    if ($cboSheet.Items.Count -gt 0) {
        $cboSheet.SelectedIndex = 0
    }

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel
    $res = $dlg.ShowDialog($form)
    $result = $null
    if ($res -eq [System.Windows.Forms.DialogResult]::OK -and $cboSheet.SelectedIndex -ge 0 -and $cboCol.SelectedIndex -ge 0) {
        $selectedCol = $script:DlgCurrentCols[$cboCol.SelectedIndex]
        $result = [PSCustomObject]@{
            Confirmed   = $true
            SheetName   = [string]$cboSheet.SelectedItem
            ColumnIndex = [int]$selectedCol.Index
            ColumnLabel = [string]$selectedCol.Label
            SkipHeader  = [bool]$chkSkipHeader.Checked
        }
    }
    $dlg.Dispose()
    return $result
}

$btnLoadFile.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Filter = "Excel & Tệp văn bản (*.xlsx;*.csv;*.txt)|*.xlsx;*.csv;*.txt|Excel (*.xlsx)|*.xlsx|Văn bản (*.csv;*.txt)|*.csv;*.txt|Tất cả (*.*)|*.*"
    $ofd.Title = "Chọn file Excel (.xlsx), CSV hoặc TXT chứa danh sách mã"
    if ($ofd.ShowDialog($form) -ne [System.Windows.Forms.DialogResult]::OK) { return }

    $ext = [System.IO.Path]::GetExtension($ofd.FileName).ToLowerInvariant()
    try {
        if ($ext -eq ".xlsx") {
            $wbInfo = Get-ExcelWorkbookInfo -ExcelPath $ofd.FileName
            $pick = Show-ExcelImportDialog -WorkbookInfo $wbInfo
            if ($null -eq $pick -or -not $pick.Confirmed) { return }

            $codes = @(Import-CodesFromExcel -ExcelPath $ofd.FileName -SheetName $pick.SheetName -ColumnIndex $pick.ColumnIndex -SkipHeader $pick.SkipHeader)
            if ($codes.Count -eq 0) {
                [System.Windows.Forms.MessageBox]::Show("Không tìm thấy mã hợp lệ nào trong cột '$($pick.ColumnLabel)'.", "Trống dữ liệu", "OK", "Information") | Out-Null
                return
            }
            $joined = $codes -join "`r`n"
            if ([string]::IsNullOrWhiteSpace($txtCodes.Text)) {
                $txtCodes.Text = $joined
            } else {
                $txtCodes.Text = $txtCodes.Text.TrimEnd() + "`r`n" + $joined
            }
            Write-UiLog "Đã nạp $($codes.Count) mã từ Excel '$($pick.SheetName)' / '$($pick.ColumnLabel)'."
        } else {
            $content = Get-Content -LiteralPath $ofd.FileName -Raw -Encoding UTF8
            if ([string]::IsNullOrWhiteSpace($txtCodes.Text)) {
                $txtCodes.Text = $content
            } else {
                $txtCodes.Text = $txtCodes.Text.TrimEnd() + "`r`n" + $content
            }
            Write-UiLog "Đã nạp file: $($ofd.FileName)"
        }
    } catch {
        Write-UiLog "Lỗi nạp file: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Lỗi nạp file", "OK", "Error") | Out-Null
    }
})

$btnClearCodes.Add_Click({
    $txtCodes.Text = ""
    Update-CodeCount
})

$chkAllEmrDocs.Add_CheckedChanged({
    $chkRules.Enabled = -not $chkAllEmrDocs.Checked
})

$btnRuleAll.Add_Click({
    for ($i = 0; $i -lt $chkRules.Items.Count; $i++) {
        $chkRules.SetItemChecked($i, $true)
    }
})

$btnRuleNone.Add_Click({
    for ($i = 0; $i -lt $chkRules.Items.Count; $i++) {
        $chkRules.SetItemChecked($i, $false)
    }
})

$btnEditRules.Add_Click({
    $rulesPath = Join-Path $PSScriptRoot "audit_rules.json"
    if (Test-Path -LiteralPath $rulesPath) {
        Start-Process -FilePath "notepad.exe" -ArgumentList "`"$rulesPath`"" | Out-Null
        Write-UiLog "Đã mở audit_rules.json. Khởi động lại app sau khi chỉnh sửa để áp dụng."
    }
})

foreach ($kv in $script:FilterButtons.GetEnumerator()) {
    $kv.Value.Add_Click({
        param($s, $e)
        $script:ActiveFilter = [string]$s.Tag
        Update-FilterButtonsUi
        Refresh-DetailGrid
    })
}

$dgvDetail.Add_SelectionChanged({ Update-ActionButtonsState })
$dgvSummary.Add_SelectionChanged({ Update-ActionButtonsState })
$dgvCrossCheck.Add_SelectionChanged({ Update-ActionButtonsState })
$tabs.Add_SelectedIndexChanged({ Update-ActionButtonsState })
$btnOpenHis.Add_Click({ Invoke-OpenSelectedOnHis })

# MenuStrip Event Bindings
$mnuFileImport.Add_Click({ $btnLoadFile.PerformClick() })
$mnuFileExport.Add_Click({ $btnExport.PerformClick() })
$mnuFileOpenOut.Add_Click({
    $dir = [string]$script:Config.OutputDir
    if (-not [string]::IsNullOrWhiteSpace($dir)) {
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Start-Process -FilePath "explorer.exe" -ArgumentList "`"$dir`"" | Out-Null
    }
})
$mnuFileSwitch.Add_Click({ $btnSwitchAccount.PerformClick() })
$mnuFileExit.Add_Click({ $form.Close() })

$mnuAuditStart.Add_Click({ $btnStart.PerformClick() })
$mnuAuditStop.Add_Click({ $btnStop.PerformClick() })
$mnuAuditClear.Add_Click({
    $script:AllDocumentRows.Clear()
    $script:AllSummaryRows.Clear()
    $script:AllCrossCheckRows.Clear()
    $script:TreatmentMap = @{}
    Update-KpiCards
    Refresh-DetailGrid
    Refresh-SummaryGrid
    Refresh-CrossCheckGrid
    Write-UiLog "Đã xóa bảng kết quả."
})
$mnuAuditEditRules.Add_Click({ $btnEditRules.PerformClick() })
$mnuAuditReloadRules.Add_Click({ Reload-AuditRulesList })

$mnuCrossAllOn.Add_Click({
    $mnuCrossClvt.Checked = $true
    $mnuCrossDrug.Checked = $true
    $mnuCrossCare.Checked = $true
    $mnuCrossVital.Checked = $true
    $mnuCrossBlood.Checked = $true
    $mnuCrossSurgery.Checked = $true
})
$mnuCrossAllOff.Add_Click({
    $mnuCrossClvt.Checked = $false
    $mnuCrossDrug.Checked = $false
    $mnuCrossCare.Checked = $false
    $mnuCrossVital.Checked = $false
    $mnuCrossBlood.Checked = $false
    $mnuCrossSurgery.Checked = $false
})

$mnuToolsOpenHis.Add_Click({ Invoke-OpenSelectedOnHis })
$mnuToolsHisTool.Add_Click({
    $hisToolPath = Join-Path $PSScriptRoot "HisTool.ps1"
    if (Test-Path -LiteralPath $hisToolPath) {
        Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$hisToolPath`"" | Out-Null
    } else {
        [System.Windows.Forms.MessageBox]::Show("Không tìm thấy HisTool.ps1.", "Thiếu tệp", "OK", "Warning") | Out-Null
    }
})
$mnuToolsConfig.Add_Click({ Show-ConfigDialog })

function Get-LocalAppVersion {
    $verPath = Join-Path $PSScriptRoot "version.json"
    if (Test-Path -LiteralPath $verPath) {
        try {
            $obj = Get-Content -LiteralPath $verPath -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($obj -and -not [string]::IsNullOrWhiteSpace([string]$obj.Version)) {
                return $obj
            }
        } catch {}
    }
    return [PSCustomObject]@{
        Version   = "1.2.0"
        RepoOwner = "Sniv3r2"
        RepoName  = "ra_soat_hs_his_cu_bvnn"
        Branch    = "main"
        Notes     = ""
    }
}

function Invoke-CheckAppUpdate {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch {}

    $local = Get-LocalAppVersion
    $owner = [string](Get-SafeProp $local "RepoOwner")
    $repo = [string](Get-SafeProp $local "RepoName")
    $branch = [string](Get-SafeProp $local "Branch")
    if ([string]::IsNullOrWhiteSpace($owner)) { $owner = "Sniv3r2" }
    if ([string]::IsNullOrWhiteSpace($repo)) { $repo = "ra_soat_hs_his_cu_bvnn" }
    if ([string]::IsNullOrWhiteSpace($branch)) { $branch = "main" }

    $rawBase = "https://raw.githubusercontent.com/$owner/$repo/$branch/HIS_Tool"
    $ts = [DateTime]::UtcNow.Ticks
    Write-UiLog "Đang kiểm tra bản cập nhật từ GitHub..."

    try {
        $remoteText = (Invoke-WebRequest -Uri "$rawBase/version.json?t=$ts" -UseBasicParsing -TimeoutSec 15).Content
        $remoteText = ([string]$remoteText).TrimStart([char]0xFEFF)
        $remote = $remoteText | ConvertFrom-Json
        $localVer = [version]$local.Version
        $remoteVer = [version]$remote.Version
    } catch {
        Write-UiLog "Không kiểm tra được cập nhật: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Không kết nối được GitHub để kiểm tra cập nhật.`r`n$($_.Exception.Message)", "Kiểm tra cập nhật", "OK", "Warning") | Out-Null
        return
    }

    if ($remoteVer -le $localVer) {
        Write-UiLog "Đang dùng phiên bản mới nhất (v$localVer)."
        [System.Windows.Forms.MessageBox]::Show("Bạn đang dùng phiên bản mới nhất (v$localVer).", "Cập nhật ứng dụng", "OK", "Information") | Out-Null
        return
    }

    $notes = [string](Get-SafeProp $remote "Notes")
    $askMsg = "Đã có phiên bản mới: v$remoteVer (hiện tại: v$localVer)."
    if (-not [string]::IsNullOrWhiteSpace($notes)) {
        $askMsg += "`r`n`r`nNội dung cập nhật:`r`n$notes"
    }
    $askMsg += "`r`n`r`nTải và cập nhật ngay bây giờ? (Cấu hình config.json của bạn được giữ nguyên.)"

    $ans = [System.Windows.Forms.MessageBox]::Show($askMsg, "Có bản cập nhật mới", "YesNo", "Question")
    if ($ans -ne [System.Windows.Forms.DialogResult]::Yes) { return }

    $filesToUpdate = @(
        "RaSoatKySo.ps1",
        "HisAudit.psm1",
        "HisApi.psm1",
        "audit_rules.json",
        "logo.png",
        "logo.ico",
        "version.json"
    )
    $tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("his_audit_update_" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null
    try {
        foreach ($fn in $filesToUpdate) {
            Write-UiLog "Đang tải $fn..."
            $dst = Join-Path $tmpDir $fn
            Invoke-WebRequest -Uri "$rawBase/$fn`?t=$ts" -OutFile $dst -UseBasicParsing -TimeoutSec 30
            if (-not (Test-Path -LiteralPath $dst) -or (Get-Item -LiteralPath $dst).Length -eq 0) {
                throw "Tải file $fn bị rỗng."
            }
        }
        foreach ($fn in $filesToUpdate) {
            Copy-Item -LiteralPath (Join-Path $tmpDir $fn) -Destination (Join-Path $PSScriptRoot $fn) -Force
        }
        Write-UiLog "Đã cập nhật lên v$remoteVer."
        $restart = [System.Windows.Forms.MessageBox]::Show("Cập nhật xong lên v$remoteVer.`r`nKhởi động lại ứng dụng ngay để dùng bản mới?", "Cập nhật thành công", "YesNo", "Information")
        if ($restart -eq [System.Windows.Forms.DialogResult]::Yes) {
            $selfPath = Join-Path $PSScriptRoot "RaSoatKySo.ps1"
            Start-Process -FilePath "powershell.exe" -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$selfPath`"" | Out-Null
            $form.Close()
        }
    } catch {
        Write-UiLog "Lỗi cập nhật: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show("Cập nhật thất bại (ứng dụng hiện tại chưa bị thay đổi):`r`n$($_.Exception.Message)", "Lỗi cập nhật", "OK", "Error") | Out-Null
    } finally {
        if (Test-Path -LiteralPath $tmpDir) {
            Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

$mnuHelpGuide.Add_Click({ Show-HelpDialog })
$mnuHelpUpdate.Add_Click({ Invoke-CheckAppUpdate })
$mnuHelpAbout.Add_Click({
    $verInfo = Get-LocalAppVersion
    $userText = if ($null -ne $script:Session) { "$($script:Session.LoginName) ($($script:Session.UserName))`r`nHạn token: $($script:Session.ExpireTime)" } else { "Chưa đăng nhập" }
    $msg = @(
        "Rà soát hồ sơ EMR — v$($verInfo.Version)",
        "",
        "Tài khoản: $userText",
        "ACS: $($script:Config.AcsBaseUri)",
        "MOS: $($script:Config.MosBaseUri)",
        "EMR: $($script:Config.EmrBaseUri)",
        "FSS: $($script:Config.FssBaseUri)",
        "HIS.exe: $(Get-HisExePath)",
        "GitHub: https://github.com/$($verInfo.RepoOwner)/$($verInfo.RepoName)"
    ) -join "`r`n"
    [System.Windows.Forms.MessageBox]::Show($msg, "Thông tin kết nối", "OK", "Information") | Out-Null
})
$dgvDetail.Add_CellDoubleClick({
    param($s, $e)
    if ($e.RowIndex -ge 0) {
        Invoke-PreviewSelectedPdf
    }
})

$dgvDetail.Add_CellFormatting({
    param($s, $e)
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
    $colName = $dgvDetail.Columns[$e.ColumnIndex].Name
    if ($colName -eq "TrangThai" -and $null -ne $e.Value) {
        $val = [string]$e.Value
        switch ($val) {
            "Bị từ chối" {
                $e.CellStyle.BackColor = $clrDangerSoft
                $e.CellStyle.ForeColor = $clrDangerText
                $e.CellStyle.Font = $fontBodyBold
            }
            "Lỗi ký số" {
                $e.CellStyle.BackColor = $clrDangerSoft
                $e.CellStyle.ForeColor = $clrDangerText
                $e.CellStyle.Font = $fontBodyBold
            }
            "Thiếu chữ ký" {
                $e.CellStyle.BackColor = $clrWarnSoft
                $e.CellStyle.ForeColor = $clrWarnText
                $e.CellStyle.Font = $fontBodyBold
            }
            "Đủ chữ ký" {
                $e.CellStyle.BackColor = $clrSuccessSoft
                $e.CellStyle.ForeColor = $clrSuccessText
                $e.CellStyle.Font = $fontBodyBold
            }
        }
    }
})

$dgvSummary.Add_CellFormatting({
    param($s, $e)
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
    $colName = $dgvSummary.Columns[$e.ColumnIndex].Name
    if ($colName -eq "TrangThaiHoSo" -and $null -ne $e.Value) {
        $val = [string]$e.Value
        if ($val -eq "Có từ chối / lỗi") {
            $e.CellStyle.BackColor = $clrDangerSoft
            $e.CellStyle.ForeColor = $clrDangerText
            $e.CellStyle.Font = $fontBodyBold
        } elseif ($val -eq "Thiếu chữ ký") {
            $e.CellStyle.BackColor = $clrWarnSoft
            $e.CellStyle.ForeColor = $clrWarnText
            $e.CellStyle.Font = $fontBodyBold
        } elseif ($val -eq "Đủ chữ ký") {
            $e.CellStyle.BackColor = $clrSuccessSoft
            $e.CellStyle.ForeColor = $clrSuccessText
            $e.CellStyle.Font = $fontBodyBold
        }
    }
})

$dgvCrossCheck.Add_CellFormatting({
    param($s, $e)
    if ($e.RowIndex -lt 0 -or $e.ColumnIndex -lt 0) { return }
    $colName = $dgvCrossCheck.Columns[$e.ColumnIndex].Name
    if ($colName -eq "KetQua" -and $null -ne $e.Value) {
        $e.CellStyle.BackColor = $clrDangerSoft
        $e.CellStyle.ForeColor = $clrDangerText
        $e.CellStyle.Font = $fontBodyBold
    } elseif ($colName -eq "LoaiKiemTra" -and $null -ne $e.Value) {
        $e.CellStyle.BackColor = $clrWarnSoft
        $e.CellStyle.ForeColor = $clrWarnText
    }
})

$btnViewPdf.Add_Click({ Invoke-PreviewSelectedPdf })

$btnSignHsm.Add_Click({
    $doc = Get-SelectedDetailDoc
    if ($null -eq $doc) { return }
    if ($null -eq $script:Session) {
        if (-not (Show-LoginDialog -AllowCancel -OwnerForm $form)) { return }
        Update-LoginBadge
        Update-ActionButtonsState
    }
    $confirm = Show-ConfirmSignDialog -Doc $doc
    if (-not $confirm.Confirmed) { return }
    try {
        Write-UiLog "Đang ký số văn bản '$($doc.DocumentName)' ($($doc.DocumentCode))..."
        [void](Invoke-EmrSignDocumentHsm -Session $script:Session -DocumentId $doc.DocumentId -UseElectronicSign $confirm.UseElectronic)
        Write-UiLog "Ký thành công văn bản $($doc.DocumentCode). Đang cập nhật lại hồ sơ $($doc.TreatmentCode)..."
        Invoke-ReAuditSingleTreatment -TreatmentCode $doc.TreatmentCode
        [System.Windows.Forms.MessageBox]::Show("Đã ký thành công văn bản '$($doc.DocumentName)'!", "Ký số thành công", "OK", "Information") | Out-Null
    } catch {
        Write-UiLog "Lỗi ký số: $($_.Exception.Message)"
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Không thể ký số", "OK", "Error") | Out-Null
    }
})

$btnStart.Add_Click({
    if ($script:IsRunning) { return }
    if ($null -eq $script:Session) {
        if (-not (Show-LoginDialog -AllowCancel -OwnerForm $form)) { return }
        Update-LoginBadge
        Update-ActionButtonsState
    }

    $codes = @(Split-BulkCodes -RawText $txtCodes.Text)
    if ($codes.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Nhập ít nhất 1 mã hồ sơ hoặc mã bệnh nhân.", "Chưa có mã", "OK", "Warning") | Out-Null
        return
    }

    $selectedRules = @(Get-SelectedRules)
    if (-not $chkAllEmrDocs.Checked -and $selectedRules.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Chọn ít nhất 1 mục cần rà soát hoặc tick 'Rà toàn bộ văn bản EMR'.", "Chưa chọn mục", "OK", "Warning") | Out-Null
        return
    }

    $mode = if ($radTreatment.Checked) { "Treatment" } elseif ($radPatient.Checked) { "Patient" } else { "Auto" }

    $script:IsRunning = $true
    $script:StopRequested = $false
    $btnStart.Enabled = $false
    $btnStop.Enabled = $true
    $script:AllDocumentRows.Clear()
    $script:AllSummaryRows.Clear()
    $script:AllCrossCheckRows.Clear()
    $script:TreatmentMap = @{}
    Update-KpiCards
    Refresh-DetailGrid
    Refresh-SummaryGrid
    Refresh-CrossCheckGrid

    $pbProgress.Minimum = 0
    $pbProgress.Maximum = [Math]::Max(1, $codes.Count)
    $pbProgress.Value = 0

    try {
        $seenTreatments = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $resolvedAll = New-Object System.Collections.Generic.List[object]

        for ($i = 0; $i -lt $codes.Count; $i++) {
            if ($script:StopRequested) { break }
            $code = $codes[$i]
            Write-UiLog "[$($i + 1)/$($codes.Count)] Đang tra cứu mã '$code'..."
            try {
                $found = @(Resolve-AuditTreatments -Session $script:Session -Code $code -Mode $mode)
                if ($found.Count -eq 0) {
                    Write-UiLog "  -> Không tìm thấy đợt điều trị nào cho '$code'."
                } else {
                    $added = 0
                    foreach ($tr in $found) {
                        if ($seenTreatments.Add($tr.TreatmentCode)) {
                            [void]$resolvedAll.Add($tr)
                            $script:TreatmentMap[$tr.TreatmentCode] = $tr
                            $added++
                        }
                    }
                    Write-UiLog "  -> Tìm thấy $($found.Count) đợt điều trị (thêm mới $added đợt)."
                }
            } catch {
                Write-UiLog "  -> Lỗi tra cứu '$code': $($_.Exception.Message)"
            }
            $pbProgress.Value = [Math]::Min($pbProgress.Maximum, $i + 1)
            [System.Windows.Forms.Application]::DoEvents()
        }

        if (-not $script:StopRequested -and $resolvedAll.Count -gt 0) {
            $pbProgress.Value = 0
            $pbProgress.Maximum = $resolvedAll.Count

            for ($j = 0; $j -lt $resolvedAll.Count; $j++) {
                if ($script:StopRequested) {
                    Write-UiLog "Đã dừng rà soát theo yêu cầu người dùng."
                    break
                }
                $tr = $resolvedAll[$j]
                Write-UiLog "[$($j + 1)/$($resolvedAll.Count)] Rà soát EMR hồ sơ $($tr.TreatmentCode) - $($tr.HoTen)..."
                try {
                    $audit = Invoke-TreatmentSignatureAudit -Session $script:Session -Treatment $tr -SelectedRules $selectedRules -IncludeAllDocs:$chkAllEmrDocs.Checked
                    [void]$script:AllSummaryRows.Add($audit.TreatmentSummary)
                    foreach ($d in @($audit.Documents)) {
                        [void]$script:AllDocumentRows.Add($d)
                    }
                    if ($mnuCrossClvt.Checked -or $mnuCrossDrug.Checked -or $mnuCrossCare.Checked -or $mnuCrossVital.Checked -or $mnuCrossBlood.Checked -or $mnuCrossSurgery.Checked) {
                        $crossFindings = @(Invoke-TreatmentCrossCheckAudit -Session $script:Session `
                            -Treatment $tr `
                            -ActiveEmrDocs $audit.AllActiveDocs `
                            -CheckClvtMri:$mnuCrossClvt.Checked `
                            -CheckDrugDisclosure:$mnuCrossDrug.Checked `
                            -CheckCareSheet:$mnuCrossCare.Checked `
                            -CheckVitalSigns:$mnuCrossVital.Checked `
                            -CheckBloodConsult:$mnuCrossBlood.Checked `
                            -CheckSurgeryConsult:$mnuCrossSurgery.Checked)
                        foreach ($cf in $crossFindings) {
                            [void]$script:AllCrossCheckRows.Add($cf)
                        }
                    }
                } catch {
                    Write-UiLog "  -> Lỗi rà soát EMR $($tr.TreatmentCode): $($_.Exception.Message)"
                }
                $pbProgress.Value = [Math]::Min($pbProgress.Maximum, $j + 1)
                Update-KpiCards
                Refresh-DetailGrid
                Refresh-SummaryGrid
                Refresh-CrossCheckGrid
                [System.Windows.Forms.Application]::DoEvents()
            }
        }

        if (-not $script:StopRequested) {
            Write-UiLog "Hoàn tất rà soát: $($script:AllSummaryRows.Count) hồ sơ, $($script:AllDocumentRows.Count) văn bản, $($script:AllCrossCheckRows.Count) mục thiếu chứng từ theo ngày."
        }
    } finally {
        $script:IsRunning = $false
        $script:StopRequested = $false
        $btnStart.Enabled = $true
        $btnStop.Enabled = $false
        Update-ActionButtonsState
    }
})

$btnStop.Add_Click({
    $script:StopRequested = $true
    Write-UiLog "Đang gửi yêu cầu dừng..."
})

$btnExport.Add_Click({
    if ($script:AllSummaryRows.Count -eq 0 -and $script:AllDocumentRows.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show("Chưa có dữ liệu rà soát để xuất Excel.", "Trống dữ liệu", "OK", "Information") | Out-Null
        return
    }
    $sfd = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Filter = "Excel Workbook (*.xlsx)|*.xlsx"
    $sfd.FileName = "RaSoat_ChuKy_EMR_$(Get-Date -Format 'yyyyMMdd_HHmm').xlsx"
    $defaultDir = [string]$script:Config.OutputDir
    if (-not [string]::IsNullOrWhiteSpace($defaultDir)) {
        if (-not (Test-Path -LiteralPath $defaultDir)) {
            New-Item -ItemType Directory -Path $defaultDir -Force | Out-Null
        }
        $sfd.InitialDirectory = $defaultDir
    }
    if ($sfd.ShowDialog($form) -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            $exportDocs = if ($script:FilteredDocRows.Count -gt 0) { $script:FilteredDocRows.ToArray() } else { $script:AllDocumentRows.ToArray() }
            Export-AuditResultsXlsx -OutputPath $sfd.FileName -DocumentRows $exportDocs -SummaryRows $script:AllSummaryRows.ToArray() -CrossCheckRows $script:AllCrossCheckRows.ToArray()
            Write-UiLog "Đã xuất file Excel: $($sfd.FileName)"
            $outFolder = Split-Path -Parent $sfd.FileName
            if (Test-Path -LiteralPath $outFolder) {
                Start-Process -FilePath "explorer.exe" -ArgumentList "`"$outFolder`"" | Out-Null
            }
        } catch {
            Write-UiLog "Lỗi xuất Excel: $($_.Exception.Message)"
            [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Lỗi xuất Excel", "OK", "Error") | Out-Null
        }
    }
})

$btnCopy.Add_Click({
    $activeGrid = switch ($tabs.SelectedIndex) {
        1 { $dgvSummary }
        2 { $dgvCrossCheck }
        default { $dgvDetail }
    }
    if ($activeGrid.Rows.Count -eq 0) {
        Write-UiLog "Không có dữ liệu để copy."
        return
    }
    $sb = New-Object System.Text.StringBuilder
    $headers = @($activeGrid.Columns | ForEach-Object { $_.HeaderText })
    [void]$sb.AppendLine(($headers -join "`t"))
    foreach ($row in $activeGrid.Rows) {
        $vals = @($row.Cells | ForEach-Object {
            if ($null -eq $_.Value) { "" } else { ([string]$_.Value) -replace '[\r\n\t]+', ' ' }
        })
        [void]$sb.AppendLine(($vals -join "`t"))
    }
    [System.Windows.Forms.Clipboard]::SetText($sb.ToString())
    Write-UiLog "Đã copy $($activeGrid.Rows.Count) dòng vào clipboard (dán trực tiếp vào Excel)."
})

$form.Add_FormClosing({
    if ($null -ne $script:Session) {
        Disconnect-HisAcs -Session $script:Session
        $script:Session = $null
    }
})

# Initial UI State
Update-FilterButtonsUi
Update-CodeCount
Update-ActionButtonsState

if ($DryRunUI) {
    $form.CreateControl()
    $form.PerformLayout()
    $menuStrip.PerformLayout()
    $pnlHeader.PerformLayout()
    $pnlHeaderRight.PerformLayout()
    $pnlSidebar.PerformLayout()
    $pnlRulesSection.PerformLayout()
    $pnlMain.PerformLayout()

    if ($menuStrip.Items.Count -ne 5) {
        throw "LAYOUT_ERR: Expected 5 top menu items, got $($menuStrip.Items.Count)"
    }
    if ($pnlHeader.Top -lt $menuStrip.Bottom) {
        throw "LAYOUT_ERR: pnlHeader.Top ($($pnlHeader.Top)) < menuStrip.Bottom ($($menuStrip.Bottom))"
    }
    if ($pnlSidebar.Top -lt $pnlHeader.Bottom) {
        throw "LAYOUT_ERR: pnlSidebar.Top ($($pnlSidebar.Top)) < pnlHeader.Bottom ($($pnlHeader.Bottom))"
    }
    if ($pnlRulesSection.Top -lt $pnlInputSection.Bottom) {
        throw "LAYOUT_ERR: pnlRulesSection.Top ($($pnlRulesSection.Top)) < pnlInputSection.Bottom ($($pnlInputSection.Bottom))"
    }
    if ($pnlRulesSection.Bottom -gt $pnlSideActions.Top) {
        throw "LAYOUT_ERR: pnlRulesSection.Bottom ($($pnlRulesSection.Bottom)) > pnlSideActions.Top ($($pnlSideActions.Top))"
    }
    if ($chkRules.Top -lt $chkAllEmrDocs.Bottom) {
        throw "LAYOUT_ERR: chkRules.Top ($($chkRules.Top)) < chkAllEmrDocs.Bottom ($($chkAllEmrDocs.Bottom))"
    }
    if ($chkRules.Bottom -gt $pnlRuleBtns.Top) {
        throw "LAYOUT_ERR: chkRules.Bottom ($($chkRules.Bottom)) > pnlRuleBtns.Top ($($pnlRuleBtns.Top))"
    }
    if ($chkRules.Height -lt 250) {
        throw "LAYOUT_ERR: chkRules.Height ($($chkRules.Height)) < 250"
    }
    if ($btnHelp.Right -gt $pnlHeaderRight.Width) {
        throw "LAYOUT_ERR: btnHelp.Right ($($btnHelp.Right)) > pnlHeaderRight.Width ($($pnlHeaderRight.Width))"
    }
    if ($tabs.TabPages.Count -ne 3) {
        throw "LAYOUT_ERR: Expected 3 tabs, got $($tabs.TabPages.Count)"
    }
    foreach ($fnName in @("Show-LoginDialog", "Show-HelpDialog", "Show-ConfigDialog", "Invoke-OpenSelectedOnHis", "Invoke-CheckAppUpdate", "Get-LocalAppVersion")) {
        if ($null -eq (Get-Command -Name $fnName -ErrorAction SilentlyContinue)) {
            throw "LAYOUT_ERR: Missing $fnName"
        }
    }
    if ($null -eq $script:AppIcon) {
        throw "LAYOUT_ERR: AppIcon failed to load"
    }
    if ($null -eq $picLogo.Image) {
        throw "LAYOUT_ERR: Header logo.png failed to load"
    }
    if ($mnuHelp.DropDownItems.Count -lt 3) {
        throw "LAYOUT_ERR: Help menu missing Update item"
    }

    Write-Output "DRYRUN_OK menus=$($menuStrip.Items.Count) helpItems=$($mnuHelp.DropDownItems.Count) rules=$($script:AllRules.Count) tabs=$($tabs.TabPages.Count) chkRulesH=$($chkRules.Height) ver=$((Get-LocalAppVersion).Version) logoLoaded=$($null -ne $picLogo.Image) iconLoaded=$($null -ne $script:AppIcon)"
    $form.Dispose()
    exit 0
}

# Show startup login popup before opening the main window
if (-not (Show-LoginDialog)) {
    $form.Dispose()
    exit 0
}
Update-LoginBadge
Write-UiLog "Đã đăng nhập: $($script:Session.LoginName)."
Update-ActionButtonsState

[void]$form.ShowDialog()
