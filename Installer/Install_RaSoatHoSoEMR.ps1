Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.Windows.Forms
$ErrorActionPreference = 'Stop'

$installRoot = Join-Path $env:LOCALAPPDATA "RaSoatHoSoEMR"
$payloadZip = Join-Path $PSScriptRoot "payload.zip"

if (-not (Test-Path -LiteralPath $payloadZip)) {
    [System.Windows.Forms.MessageBox]::Show("Không tìm thấy gói dữ liệu payload.zip.", "Lỗi cài đặt", "OK", "Error") | Out-Null
    exit 1
}

try {
    if (-not (Test-Path -LiteralPath $installRoot)) {
        New-Item -ItemType Directory -Path $installRoot -Force | Out-Null
    }

    # Backup existing config.json if upgrading
    $configPath = Join-Path $installRoot "HIS_Tool\config.json"
    $savedConfig = $null
    if (Test-Path -LiteralPath $configPath) {
        $savedConfig = [System.IO.File]::ReadAllBytes($configPath)
    }

    # Extract payload overwriting old app files
    $zip = [System.IO.Compression.ZipFile]::OpenRead($payloadZip)
    try {
        foreach ($entry in $zip.Entries) {
            if ([string]::IsNullOrEmpty($entry.Name)) { continue }
            $destPath = Join-Path $installRoot $entry.FullName
            $destDir = Split-Path -Parent $destPath
            if (-not (Test-Path -LiteralPath $destDir)) {
                New-Item -ItemType Directory -Path $destDir -Force | Out-Null
            }
            [System.IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $destPath, $true)
        }
    } finally {
        $zip.Dispose()
    }

    # Restore previous config.json or seed from config.default.json
    if ($null -ne $savedConfig) {
        [System.IO.File]::WriteAllBytes($configPath, $savedConfig)
    } elseif (-not (Test-Path -LiteralPath $configPath)) {
        $defaultCfg = Join-Path $installRoot "HIS_Tool\config.default.json"
        if (Test-Path -LiteralPath $defaultCfg) {
            Copy-Item -LiteralPath $defaultCfg -Destination $configPath -Force
        }
    }

    $targetScript = Join-Path $installRoot "HIS_Tool\RaSoatKySo.ps1"
    $iconPath = Join-Path $installRoot "HIS_Tool\logo.ico"
    $ws = New-Object -ComObject WScript.Shell

    $shortcutTargets = @(
        @{ Label = "Desktop";    Dir = [Environment]::GetFolderPath("Desktop") },
        @{ Label = "Start Menu"; Dir = [Environment]::GetFolderPath("Programs") }
    )
    $createdShortcuts = New-Object System.Collections.Generic.List[string]
    $failedShortcuts = New-Object System.Collections.Generic.List[string]

    foreach ($st in $shortcutTargets) {
        try {
            if ([string]::IsNullOrWhiteSpace($st.Dir)) { continue }
            if (-not (Test-Path -LiteralPath $st.Dir)) {
                New-Item -ItemType Directory -Path $st.Dir -Force | Out-Null
            }
            $lnkPath = Join-Path $st.Dir "Ra soat ho so EMR.lnk"
            $sc = $ws.CreateShortcut($lnkPath)
            $sc.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
            $sc.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$targetScript`""
            $sc.WorkingDirectory = (Join-Path $installRoot "HIS_Tool")
            if (Test-Path -LiteralPath $iconPath) {
                $sc.IconLocation = "$iconPath,0"
            }
            $sc.Description = "Ra soat ho so EMR - HIS"
            $sc.Save()
            [void]$createdShortcuts.Add($st.Label)
        } catch {
            [void]$failedShortcuts.Add("$($st.Label) ($($_.Exception.Message))")
        }
    }

    $msg = "Cài đặt hoàn tất vào:`r`n$installRoot"
    if ($createdShortcuts.Count -gt 0) {
        $msg += "`r`n`r`nĐã tạo shortcut tại: $($createdShortcuts -join ', ')."
    }
    if ($failedShortcuts.Count -gt 0) {
        $msg += "`r`n`r`nKhông tạo được shortcut tại: $($failedShortcuts -join '; ')."
        $msg += "`r`nBạn vẫn mở được app bằng file Chay_Ra_Soat_Ky_So.bat trong thư mục cài."
    }
    $msg += "`r`n`r`nMở ứng dụng ngay bây giờ?"

    if ($createdShortcuts.Count -eq 0) {
        Start-Process -FilePath "explorer.exe" -ArgumentList "`"$installRoot`"" | Out-Null
    }

    $ans = [System.Windows.Forms.MessageBox]::Show(
        $msg,
        "Cài đặt thành công",
        "YesNo",
        "Information"
    )
    if ($ans -eq [System.Windows.Forms.DialogResult]::Yes) {
        Start-Process -FilePath "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" `
            -ArgumentList "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File `"$targetScript`"" | Out-Null
    }
} catch {
    [System.Windows.Forms.MessageBox]::Show("Cài đặt thất bại:`r`n$($_.Exception.Message)", "Lỗi cài đặt", "OK", "Error") | Out-Null
    exit 1
}
