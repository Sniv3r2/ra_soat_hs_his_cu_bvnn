Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$ErrorActionPreference = 'Stop'

$repoRoot = Split-Path -Parent $PSScriptRoot
$distDir = Join-Path $repoRoot "dist"
if (-not (Test-Path -LiteralPath $distDir)) {
    New-Item -ItemType Directory -Path $distDir -Force | Out-Null
}

$cscPath = "$env:SystemRoot\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path -LiteralPath $cscPath)) {
    throw "Không tìm thấy trình biên dịch .NET csc.exe tại $cscPath"
}

$stageDir = Join-Path ([System.IO.Path]::GetTempPath()) ("his_audit_pkg_" + [Guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

try {
    $payloadZip = Join-Path $stageDir "payload.zip"
    $includeFiles = @(
        @{ Src = "HIS_Tool\RaSoatKySo.ps1";      Entry = "HIS_Tool/RaSoatKySo.ps1" },
        @{ Src = "HIS_Tool\HisAudit.psm1";       Entry = "HIS_Tool/HisAudit.psm1" },
        @{ Src = "HIS_Tool\HisApi.psm1";         Entry = "HIS_Tool/HisApi.psm1" },
        @{ Src = "HIS_Tool\HisTool.ps1";         Entry = "HIS_Tool/HisTool.ps1" },
        @{ Src = "HIS_Tool\audit_rules.json";    Entry = "HIS_Tool/audit_rules.json" },
        @{ Src = "HIS_Tool\config.default.json"; Entry = "HIS_Tool/config.default.json" },
        @{ Src = "HIS_Tool\version.json";        Entry = "HIS_Tool/version.json" },
        @{ Src = "logo.png";                     Entry = "HIS_Tool/logo.png" },
        @{ Src = "HIS_Tool\logo.ico";            Entry = "HIS_Tool/logo.ico" },
        @{ Src = "Chay_Ra_Soat_Ky_So.bat";       Entry = "Chay_Ra_Soat_Ky_So.bat" },
        @{ Src = "cac muc can ra soat.txt.txt";  Entry = "cac muc can ra soat.txt.txt" }
    )

    $zip = [System.IO.Compression.ZipFile]::Open($payloadZip, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($item in $includeFiles) {
            $fullSrc = Join-Path $repoRoot $item.Src
            if (-not (Test-Path -LiteralPath $fullSrc)) {
                throw "Thiếu file đóng gói: $fullSrc"
            }
            [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
                $zip,
                $fullSrc,
                $item.Entry,
                [System.IO.Compression.CompressionLevel]::Optimal
            )
        }
    } finally {
        $zip.Dispose()
    }

    $installScriptSrc = Join-Path $PSScriptRoot "Install_RaSoatHoSoEMR.ps1"
    $installScriptDst = Join-Path $stageDir "Install_RaSoatHoSoEMR.ps1"
    Copy-Item -LiteralPath $installScriptSrc -Destination $installScriptDst -Force

    $csPath = Join-Path $stageDir "SetupBootstrapper.cs"
    $csCode = @'
using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

internal static class SetupBootstrapper {
    [STAThread]
    private static int Main() {
        string tempDir = Path.Combine(Path.GetTempPath(), "RaSoatHoSoEMR_Setup_" + Guid.NewGuid().ToString("N"));
        try {
            Directory.CreateDirectory(tempDir);
            Assembly asm = Assembly.GetExecutingAssembly();
            ExtractResource(asm, "payload.zip", Path.Combine(tempDir, "payload.zip"));
            string psScript = Path.Combine(tempDir, "Install_RaSoatHoSoEMR.ps1");
            ExtractResource(asm, "Install_RaSoatHoSoEMR.ps1", psScript);

            ProcessStartInfo psi = new ProcessStartInfo();
            psi.FileName = Path.Combine(Environment.SystemDirectory, @"WindowsPowerShell\v1.0\powershell.exe");
            psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File \"" + psScript + "\"";
            psi.WorkingDirectory = tempDir;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;

            using (Process p = Process.Start(psi)) {
                p.WaitForExit();
                return p.ExitCode;
            }
        } catch (Exception ex) {
            MessageBox.Show("Khong the khoi chay bo cai dat:\r\n" + ex.Message, "Loi cai dat", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        } finally {
            try {
                if (Directory.Exists(tempDir)) { Directory.Delete(tempDir, true); }
            } catch { }
        }
    }

    private static void ExtractResource(Assembly asm, string resName, string destPath) {
        using (Stream s = asm.GetManifestResourceStream(resName)) {
            if (s == null) { throw new InvalidOperationException("Missing embedded resource: " + resName); }
            using (FileStream fs = File.Create(destPath)) {
                s.CopyTo(fs);
            }
        }
    }
}
'@
    [System.IO.File]::WriteAllText($csPath, $csCode, [System.Text.Encoding]::UTF8)

    $manifestPath = Join-Path $stageDir "app.manifest"
    $manifestXml = @'
<?xml version="1.0" encoding="utf-8"?>
<assembly manifestVersion="1.0" xmlns="urn:schemas-microsoft-com:asm.v1">
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v2">
    <security>
      <requestedPrivileges xmlns="urn:schemas-microsoft-com:asm.v3">
        <requestedExecutionLevel level="asInvoker" uiAccess="false" />
      </requestedPrivileges>
    </security>
  </trustInfo>
</assembly>
'@
    [System.IO.File]::WriteAllText($manifestPath, $manifestXml, (New-Object System.Text.UTF8Encoding($false)))

    $outExe = Join-Path $distDir "Setup_RaSoatHoSoEMR.exe"
    if (Test-Path -LiteralPath $outExe) { Remove-Item -LiteralPath $outExe -Force }

    $icoPath = Join-Path $repoRoot "HIS_Tool\logo.ico"
    $cscArgs = @(
        "/nologo",
        "/target:winexe",
        "/optimize+",
        "/out:`"$outExe`"",
        "/win32icon:`"$icoPath`"",
        "/win32manifest:`"$manifestPath`"",
        "/reference:System.Windows.Forms.dll",
        "/resource:`"$payloadZip`",payload.zip",
        "/resource:`"$installScriptDst`",Install_RaSoatHoSoEMR.ps1",
        "`"$csPath`""
    )
    $proc = Start-Process -FilePath $cscPath -ArgumentList ($cscArgs -join " ") -Wait -PassThru -NoNewWindow
    if ($proc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $outExe)) {
        throw "Biên dịch Setup_RaSoatHoSoEMR.exe thất bại (exit=$($proc.ExitCode))"
    }
    $size = (Get-Item -LiteralPath $outExe).Length
    Write-Output "BUILD_INSTALLER_OK path=$outExe size=$size bytes"
} finally {
    if (Test-Path -LiteralPath $stageDir) {
        Remove-Item -LiteralPath $stageDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
