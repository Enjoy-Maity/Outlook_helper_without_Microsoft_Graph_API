<#
.SYNOPSIS
Uninstalls the Outlook Native Bridge client package for the current user.

.DESCRIPTION
Stops the helper/native host, removes the HKCU Run startup entry, removes the
per-user Chrome/Edge native messaging host registration (if it points inside the
install folder) and deletes the install folder. The browser extension itself has
to be removed manually from chrome://extensions or edge://extensions.

.PARAMETER InstallDir
Installation folder. Default: %LOCALAPPDATA%\OutlookNativeBridge

.PARAMETER KeepFiles
Keep the install folder (binaries + logs) and only remove processes/registry.
#>
param(
    [string]$InstallDir = "",
    [switch]$KeepFiles
)

$ErrorActionPreference = "Continue"

$HostName = "com.example.outlook_draft_helper"
$RunValueName = "OutlookNativeBridgeHelper"
if (-not $InstallDir) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "OutlookNativeBridge"
}
$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)

Write-Host "Outlook Native Bridge - uninstaller" -ForegroundColor Cyan
Write-Host "Install folder: $InstallDir"

$existing = Get-Process -Name "OutlookHelper", "OutlookNativeHost" -ErrorAction SilentlyContinue
if ($existing) {
    $existing | ForEach-Object {
        try { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } catch { }
    }
    Start-Sleep -Milliseconds 800
    Write-Host "Stopped running helper/native host processes."
}

$runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
if (Test-Path $runKey) {
    try {
        $runItem = Get-ItemProperty -Path $runKey -ErrorAction SilentlyContinue
        if ($runItem -and ($runItem.PSObject.Properties.Name -contains $RunValueName)) {
            $runValue = [string]$runItem.$RunValueName
            if ((-not $runValue) -or $runValue.ToLowerInvariant().Contains($InstallDir.ToLowerInvariant())) {
                Remove-ItemProperty -Path $runKey -Name $RunValueName -ErrorAction SilentlyContinue
                Write-Host "Removed startup entry: $RunValueName"
            } else {
                Write-Host "Leaving startup entry (points to $runValue)."
            }
        }
    } catch { }
}

foreach ($regPath in @(
    "HKCU:\Software\Google\Chrome\NativeMessagingHosts\$HostName",
    "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
)) {
    try {
        $key = Get-Item -Path $regPath -ErrorAction SilentlyContinue
        if ($key) {
            $manifestPath = [string]$key.GetValue("")
            if ((-not $manifestPath) -or $manifestPath.ToLowerInvariant().StartsWith($InstallDir.ToLowerInvariant())) {
                Remove-Item -Path $regPath -Recurse -Force -ErrorAction SilentlyContinue
                Write-Host "Removed native host registration: $regPath"
            } else {
                Write-Host "Leaving $regPath (points to $manifestPath)."
            }
        }
    } catch { }
}

if ($KeepFiles) {
    Write-Host "Keeping files in $InstallDir (-KeepFiles)."
} elseif (Test-Path -LiteralPath $InstallDir) {
    try {
        Remove-Item -LiteralPath $InstallDir -Recurse -Force
        Write-Host "Deleted install folder: $InstallDir"
    } catch {
        Write-Warning "Could not delete $InstallDir completely: $($_.Exception.Message)"
    }
} else {
    Write-Host "Install folder not found: $InstallDir"
}

Write-Host ""
Write-Host "Done. Remove the 'Outlook Native Bridge' extension manually in chrome://extensions or edge://extensions if you no longer need it."
