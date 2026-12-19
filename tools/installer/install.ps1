param(
    [string]$SourceDir = "",
    [string]$InstallDir = "",
    [switch]$SkipShortcut,
    [switch]$SkipAssoc,
    [switch]$ForceDefault,
    [switch]$VerifySignature,
    [switch]$VerifyManifest,
    [switch]$Portable,
    [switch]$Quiet
)

$ErrorActionPreference = "Stop"

# PowerShell 5.1 safe Chinese string helpers via [char]0xXXXX
function S-Title { return (-join ([char[]]@(0x5B89,0x88C5,0x5B8C,0x6210))) }
function S-AppDesc { return ("Zan Office " + (-join ([char[]]@(0x684C,0x9762,0x529E,0x516C,0x5957,0x4EF6)))) }
function S-XlsxDesc { return ("Zan Office " + (-join ([char[]]@(0x5DE5,0x4F5C,0x7C3F))) + " (.xlsx)") }
function S-DocxDesc { return ("Zan Office " + (-join ([char[]]@(0x6587,0x6863))) + " (.docx)") }
function S-PptxDesc { return ("Zan Office " + (-join ([char[]]@(0x6F14,0x793A,0x6587,0x7A3F))) + " (.pptx)") }
function S-ZbitDesc { return ("Zan Office " + (-join ([char[]]@(0x591A,0x7EF4,0x8868,0x683C))) + " (.zbit)") }
function S-FlowDesc { return ("Zan Office " + (-join ([char[]]@(0x5DE5,0x4F5C,0x6D41))) + " (.zanflow)") }

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = Resolve-Path (Join-Path $scriptDir "..\..")

if ([string]::IsNullOrWhiteSpace($SourceDir)) {
    $candBuild = Join-Path $repoRoot "build"
    if (Test-Path (Join-Path $scriptDir "ZanOffice.exe")) {
        $SourceDir = $scriptDir
    } elseif (Test-Path (Join-Path $candBuild "ZanOffice.exe")) {
        $SourceDir = $candBuild
    } else {
        throw "ZanOffice.exe not found. Pass -SourceDir explicitly."
    }
}

$exeSrc = Join-Path $SourceDir "ZanOffice.exe"
if (-not (Test-Path $exeSrc)) {
    throw "ZanOffice.exe not found in SourceDir: $SourceDir"
}
if ($VerifySignature) {
    $sig = Get-AuthenticodeSignature -FilePath $exeSrc
    if ($sig.Status -ne "Valid") {
        throw "Authenticode signature verification failed for ZanOffice.exe: $($sig.Status) ($($sig.StatusMessage))"
    }
}
$manifestSrc = Join-Path $SourceDir "manifest.json"
if (($VerifyManifest -or $VerifySignature) -and (Test-Path $manifestSrc)) {
    $m = Get-Content -Path $manifestSrc -Raw -Encoding UTF8 | ConvertFrom-Json
    foreach ($entry in $m.files) {
        if ($entry.path -eq "ZanOffice.exe" -and -not [string]::IsNullOrWhiteSpace($entry.sha256)) {
            $actualHash = (Get-FileHash -Path $exeSrc -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($actualHash -ne $entry.sha256.ToLowerInvariant()) {
                throw "SHA-256 manifest verification failed for ZanOffice.exe: expected $($entry.sha256), got $actualHash"
            }
        }
    }
}

if ($Portable -and [string]::IsNullOrWhiteSpace($InstallDir)) {
    throw "Portable mode requires an explicit InstallDir."
}
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "ZanOffice"
}

New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null

# Copy EXE + required DLLs + optional manifest/pubkey + uninstall script
Copy-Item -Path $exeSrc -Destination (Join-Path $InstallDir "ZanOffice.exe") -Force
Get-ChildItem -Path $SourceDir -Filter "*.dll" -File | ForEach-Object {
    Copy-Item -Path $_.FullName -Destination (Join-Path $InstallDir $_.Name) -Force
}
foreach ($optFile in @("manifest.json", "trusted_signer.pub")) {
    $optPath = Join-Path $SourceDir $optFile
    if (Test-Path $optPath) {
        Copy-Item -Path $optPath -Destination (Join-Path $InstallDir $optFile) -Force
    }
}
$uninstallSrc = Join-Path $scriptDir "uninstall.ps1"
if (Test-Path $uninstallSrc) {
    Copy-Item -Path $uninstallSrc -Destination (Join-Path $InstallDir "uninstall.ps1") -Force
}

$installedExe = (Resolve-Path (Join-Path $InstallDir "ZanOffice.exe")).Path

if (-not $Portable) {
    if (-not $SkipShortcut) {
        $wsh = New-Object -ComObject WScript.Shell
        $desktop = [Environment]::GetFolderPath("Desktop")
        $startMenu = Join-Path ([Environment]::GetFolderPath("Programs")) "Zan Office"
        New-Item -ItemType Directory -Force -Path $startMenu | Out-Null

        foreach ($lnkPath in @(
            (Join-Path $desktop "Zan Office.lnk"),
            (Join-Path $startMenu "Zan Office.lnk")
        )) {
            $sc = $wsh.CreateShortcut($lnkPath)
            $sc.TargetPath = $installedExe
            $sc.WorkingDirectory = $InstallDir
            $sc.Description = (S-AppDesc)
            $sc.IconLocation = "$installedExe,0"
            $sc.Save()
        }
    }

    if (-not $SkipAssoc) {
        $assocMap = @(
            @{ Ext = ".xlsx"; ProgId = "ZanOffice.Xlsx.1"; Desc = (S-XlsxDesc) },
            @{ Ext = ".docx"; ProgId = "ZanOffice.Docx.1"; Desc = (S-DocxDesc) },
            @{ Ext = ".pptx"; ProgId = "ZanOffice.Pptx.1"; Desc = (S-PptxDesc) },
            @{ Ext = ".zbit"; ProgId = "ZanOffice.Bitable.1"; Desc = (S-ZbitDesc) },
            @{ Ext = ".zanflow"; ProgId = "ZanOffice.Workflow.1"; Desc = (S-FlowDesc) }
        )
        # Register Windows 10/11 RegisteredApplications + Capabilities (compliant with Default Apps UI)
        $capKey = "Registry::HKEY_CURRENT_USER\Software\ZanOffice\Capabilities"
        $capAssocKey = $capKey + "\FileAssociations"
        $regAppsKey = "Registry::HKEY_CURRENT_USER\Software\RegisteredApplications"
        New-Item -Path $capAssocKey -Force | Out-Null
        Set-ItemProperty -Path $capKey -Name "ApplicationName" -Value "Zan Office"
        Set-ItemProperty -Path $capKey -Name "ApplicationDescription" -Value (S-AppDesc)
        New-Item -Path $regAppsKey -Force | Out-Null
        Set-ItemProperty -Path $regAppsKey -Name "ZanOffice" -Value "Software\ZanOffice\Capabilities"

        foreach ($item in $assocMap) {
            $extKey = "Registry::HKEY_CURRENT_USER\Software\Classes\" + $item.Ext
            $openWithKey = $extKey + "\OpenWithProgids"
            $pidKey = "Registry::HKEY_CURRENT_USER\Software\Classes\" + $item.ProgId
            $icoKey = $pidKey + "\DefaultIcon"
            $cmdKey = $pidKey + "\shell\open\command"

            New-Item -Path $pidKey -Force | Out-Null
            Set-Item -Path $pidKey -Value $item.Desc
            New-Item -Path $icoKey -Force | Out-Null
            Set-Item -Path $icoKey -Value ('"' + $installedExe + '",0')
            New-Item -Path $cmdKey -Force | Out-Null
            Set-Item -Path $cmdKey -Value ('"' + $installedExe + '" "%1"')

            # Always register OpenWithProgids and Capabilities; only take direct default if unowned or -ForceDefault
            New-Item -Path $openWithKey -Force | Out-Null
            Set-ItemProperty -Path $openWithKey -Name $item.ProgId -Type Binary -Value ([byte[]]@())
            Set-ItemProperty -Path $capAssocKey -Name $item.Ext -Value $item.ProgId

            $curDefault = ""
            if (Test-Path $extKey) {
                $curDefault = [string]((Get-ItemProperty -Path $extKey -ErrorAction SilentlyContinue).'(default)')
            }
            if ($ForceDefault -or [string]::IsNullOrWhiteSpace($curDefault) -or $item.Ext -eq ".zbit") {
                New-Item -Path $extKey -Force | Out-Null
                Set-Item -Path $extKey -Value $item.ProgId
            }
        }
    }

    # Register per-user Uninstall entry (no UAC needed)
    $uninstReg = "Registry::HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\ZanOffice"
    New-Item -Path $uninstReg -Force | Out-Null
    $installedUninst = Join-Path $InstallDir "uninstall.ps1"
    $uninstCmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File `"$installedUninst`" -InstallDir `"$InstallDir`""
    Set-ItemProperty -Path $uninstReg -Name "DisplayName" -Value "Zan Office"
    Set-ItemProperty -Path $uninstReg -Name "DisplayVersion" -Value "1.0.0"
    Set-ItemProperty -Path $uninstReg -Name "Publisher" -Value "Zan Office"
    Set-ItemProperty -Path $uninstReg -Name "InstallLocation" -Value $InstallDir
    Set-ItemProperty -Path $uninstReg -Name "DisplayIcon" -Value "$installedExe,0"
    Set-ItemProperty -Path $uninstReg -Name "UninstallString" -Value $uninstCmd
    Set-ItemProperty -Path $uninstReg -Name "NoModify" -Type DWord -Value 1
    Set-ItemProperty -Path $uninstReg -Name "NoRepair" -Type DWord -Value 1
}

if (-not $Quiet) {
    Write-Host ((S-Title) + ": " + $installedExe)
}
