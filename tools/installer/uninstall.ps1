param(
    [string]$InstallDir = "",
    [switch]$RemoveUserData,
    [switch]$Portable,
    [switch]$Quiet
)

$ErrorActionPreference = "Continue"

function S-Done { return (-join ([char[]]@(0x5378,0x8F7D,0x5B8C,0x6210))) }

if ($Portable -and [string]::IsNullOrWhiteSpace($InstallDir)) {
    throw "Portable mode requires an explicit InstallDir."
}
if ([string]::IsNullOrWhiteSpace($InstallDir)) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "ZanOffice"
}

if (-not $Portable) {
    # Remove HKCU file associations only when owned by ZanOffice
    $extToProgId = @{
        ".xlsx" = "ZanOffice.Xlsx.1"
        ".docx" = "ZanOffice.Docx.1"
        ".pptx" = "ZanOffice.Pptx.1"
        ".zbit" = "ZanOffice.Bitable.1"
    }
    foreach ($ext in $extToProgId.Keys) {
        $extKey = "Registry::HKEY_CURRENT_USER\Software\Classes\" + $ext
        if (Test-Path $extKey) {
            $cur = (Get-ItemProperty -Path $extKey -ErrorAction SilentlyContinue).'(default)'
            if ($cur -eq $extToProgId[$ext]) {
                Remove-Item -Path $extKey -Recurse -Force -ErrorAction SilentlyContinue
            }
        }
        $openWithKey = $extKey + "\OpenWithProgids"
        if (Test-Path $openWithKey) {
            Remove-ItemProperty -Path $openWithKey -Name $extToProgId[$ext] -ErrorAction SilentlyContinue
        }
        $pidKey = "Registry::HKEY_CURRENT_USER\Software\Classes\" + $extToProgId[$ext]
        if (Test-Path $pidKey) {
            Remove-Item -Path $pidKey -Recurse -Force -ErrorAction SilentlyContinue
        }
    }

    $regAppsKey = "Registry::HKEY_CURRENT_USER\Software\RegisteredApplications"
    if (Test-Path $regAppsKey) {
        Remove-ItemProperty -Path $regAppsKey -Name "ZanOffice" -ErrorAction SilentlyContinue
    }
    $capRoot = "Registry::HKEY_CURRENT_USER\Software\ZanOffice"
    if (Test-Path $capRoot) {
        Remove-Item -Path $capRoot -Recurse -Force -ErrorAction SilentlyContinue
    }

    $uninstReg = "Registry::HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall\ZanOffice"
    if (Test-Path $uninstReg) {
        Remove-Item -Path $uninstReg -Recurse -Force -ErrorAction SilentlyContinue
    }

    # Remove shortcuts
    $desktopLnk = Join-Path ([Environment]::GetFolderPath("Desktop")) "Zan Office.lnk"
    if (Test-Path $desktopLnk) { Remove-Item -Path $desktopLnk -Force -ErrorAction SilentlyContinue }
    $startMenuDir = Join-Path ([Environment]::GetFolderPath("Programs")) "Zan Office"
    if (Test-Path $startMenuDir) { Remove-Item -Path $startMenuDir -Recurse -Force -ErrorAction SilentlyContinue }
}

# Remove installed binaries
if (Test-Path $InstallDir) {
    Remove-Item -LiteralPath $InstallDir -Recurse -Force -ErrorAction Stop
}

if ($RemoveUserData -and -not $Portable) {
    foreach ($dataDir in @(
        (Join-Path $env:USERPROFILE ".zan-office"),
        (Join-Path $env:LOCALAPPDATA "ZanOffice")
    )) {
        if (Test-Path $dataDir) {
            Remove-Item -Path $dataDir -Recurse -Force -ErrorAction SilentlyContinue
        }
    }
}

if (-not $Quiet) {
    Write-Host ((S-Done) + ": " + $InstallDir)
}
