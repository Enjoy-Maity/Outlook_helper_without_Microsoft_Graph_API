<#
.SYNOPSIS
Installs the Outlook Native Bridge client package for the current user.
No administrator rights and no Python installation are required.

.DESCRIPTION
What this script does:
  1. Copies OutlookHelper.exe and OutlookNativeHost.exe to
     %LOCALAPPDATA%\OutlookNativeBridge (or -InstallDir).
  2. Extracts OutlookNativeBridge-extension.zip to
     <InstallDir>\OutlookNativeBridge-extension.
  3. Registers OutlookNativeHost.exe as the per-user Chrome/Edge native
     messaging host (unless -NoNativeHost).
  4. Registers OutlookHelper.exe to start at sign-in in the background
     (HKCU Run value OutlookNativeBridgeHelper, unless -NoStartup) and starts it
     immediately (unless -NoStart).
  5. Waits for http://127.0.0.1:8765/health to confirm the helper is running.

.PARAMETER InstallDir
Installation folder. Default: %LOCALAPPDATA%\OutlookNativeBridge

.PARAMETER NoStartup
Do not register the helper to start automatically at sign-in.

.PARAMETER NoStart
Do not launch the helper now / do not wait for /health.

.PARAMETER NoNativeHost
Do not register the Chrome/Edge native messaging host (helper fallback only).

.PARAMETER OpenExtensionsPage
Try to open chrome://extensions or edge://extensions in the default browser
after installation (the extension still has to be loaded once via "Load unpacked").

.EXAMPLE
.\Install-OutlookBridge.ps1
.EXAMPLE
.\Install-OutlookBridge.ps1 -InstallDir "D:\Tools\OutlookNativeBridge"
#>
param(
    [string]$InstallDir = "",
    [switch]$NoStartup,
    [switch]$NoStart,
    [switch]$NoNativeHost,
    [switch]$OpenExtensionsPage
)

$ErrorActionPreference = "Stop"

$HostName = "com.example.outlook_draft_helper"
$ExtensionId = "acciccdpiddkkoehcmdcocajbffjnlec"
$ExtensionFolderName = "OutlookNativeBridge-extension"
$RunValueName = "OutlookNativeBridgeHelper"
$PackageDir = $PSScriptRoot

if (-not $InstallDir) {
    $InstallDir = Join-Path $env:LOCALAPPDATA "OutlookNativeBridge"
}
$InstallDir = [System.IO.Path]::GetFullPath($InstallDir)

$helperSrc = Join-Path $PackageDir "OutlookHelper.exe"
$nativeSrc = Join-Path $PackageDir "OutlookNativeHost.exe"
$extZip = Join-Path $PackageDir "OutlookNativeBridge-extension.zip"

foreach ($required in @($helperSrc, $extZip)) {
    if (-not (Test-Path -LiteralPath $required)) {
        throw "Package file not found: $required`nRun this script from the extracted OutlookNativeBridge package folder."
    }
}

Write-Host "Outlook Native Bridge - installer" -ForegroundColor Cyan
Write-Host "Install folder: $InstallDir"

# --- stop existing processes so files can be replaced and mutex is released ---
$existing = Get-Process -Name "OutlookHelper", "OutlookNativeHost" -ErrorAction SilentlyContinue
if ($existing) {
    Write-Host "Stopping running Outlook helper/native host..."
    $existing | ForEach-Object {
        try { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue } catch { }
    }
    Start-Sleep -Milliseconds 800
}

# --- copy binaries ------------------------------------------------------------
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$helperDest = Join-Path $InstallDir "OutlookHelper.exe"
Copy-Item -LiteralPath $helperSrc -Destination $helperDest -Force
Write-Host "Copied: $helperDest"

$nativeDest = Join-Path $InstallDir "OutlookNativeHost.exe"
if (Test-Path -LiteralPath $nativeSrc) {
    Copy-Item -LiteralPath $nativeSrc -Destination $nativeDest -Force
    Write-Host "Copied: $nativeDest"
}

# Keep uninstaller + README alongside the binaries so the user can uninstall
# from the install folder without the original package.
foreach ($extraName in @("Uninstall-OutlookBridge.ps1", "README.md")) {
    $extraSrc = Join-Path $PackageDir $extraName
    if (Test-Path -LiteralPath $extraSrc) {
        $extraDest = Join-Path $InstallDir $extraName
        Copy-Item -LiteralPath $extraSrc -Destination $extraDest -Force
        Write-Host "Copied: $extraDest"
    }
}

# --- extract browser extension ------------------------------------------------
$extDest = Join-Path $InstallDir $ExtensionFolderName
if (Test-Path -LiteralPath $extDest) {
    Remove-Item -LiteralPath $extDest -Recurse -Force
}
Expand-Archive -LiteralPath $extZip -DestinationPath $InstallDir -Force
if (-not (Test-Path -LiteralPath (Join-Path $extDest "manifest.json"))) {
    throw "Extension extraction failed: $extDest\manifest.json was not created."
}
Write-Host "Extracted extension: $extDest"

# --- register native messaging host (current user) ----------------------------
if (-not $NoNativeHost) {
    if (Test-Path -LiteralPath $nativeDest) {
        $manifestPath = Join-Path $InstallDir "$HostName.json"
        $manifest = [ordered]@{
            name            = $HostName
            description     = "Outlook Native Bridge native messaging host"
            path            = $nativeDest
            type            = "stdio"
            allowed_origins = @("chrome-extension://$ExtensionId/")
        }
        $json = $manifest | ConvertTo-Json -Depth 5
        $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText($manifestPath, $json, $utf8NoBom)
        Write-Host "Wrote native host manifest: $manifestPath"

        foreach ($regPath in @(
            "HKCU:\Software\Google\Chrome\NativeMessagingHosts\$HostName",
            "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
        )) {
            New-Item -Path $regPath -Force -Value $manifestPath | Out-Null
            Write-Host "Registered: $regPath"
        }
    } else {
        Write-Warning "OutlookNativeHost.exe not found in the package; skipping native messaging registration. The background helper will still handle Outlook jobs."
    }
} else {
    Write-Host "Skipping native messaging host registration (-NoNativeHost)."
}

# --- register background helper at sign-in ------------------------------------
if (-not $NoStartup) {
    $runKey = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run"
    if (-not (Test-Path $runKey)) {
        New-Item -Path $runKey -Force | Out-Null
    }
    $runCommand = '"' + $helperDest + '" --background'
    Set-ItemProperty -Path $runKey -Name $RunValueName -Value $runCommand
    Write-Host "Registered startup at sign-in (HKCU Run): $runCommand"
} else {
    Write-Host "Skipping startup registration (-NoStartup)."
}

# --- start helper now and verify ----------------------------------------------
$helperHealthy = $false
if (-not $NoStart) {
    Start-Process -FilePath $helperDest -ArgumentList "--background" -WindowStyle Hidden
    Write-Host "Starting helper and waiting for http://127.0.0.1:8765/health ..."
    for ($attempt = 0; $attempt -lt 40; $attempt++) {
        Start-Sleep -Milliseconds 500
        try {
            $resp = Invoke-WebRequest -UseBasicParsing -Uri "http://127.0.0.1:8765/health" -TimeoutSec 2
            if ($resp.StatusCode -eq 200 -and ($resp.Content -match '"ok"\s*:\s*true')) {
                $helperHealthy = $true
                break
            }
        } catch { }
    }
    if ($helperHealthy) {
        Write-Host "Local helper is running (health OK)." -ForegroundColor Green
    } else {
        Write-Warning "The helper did not answer /health within the wait time. Check $(Join-Path $InstallDir 'helper.log'). It is registered to start at sign-in."
    }
} else {
    Write-Host "Skipping starting the helper (-NoStart)."
}

# --- browser policy note ------------------------------------------------------
$policyBlocked = $false
foreach ($policyPath in @(
    "HKLM:\Software\Policies\Google\Chrome",
    "HKCU:\Software\Policies\Google\Chrome",
    "HKLM:\Software\Policies\Microsoft\Edge",
    "HKCU:\Software\Policies\Microsoft\Edge"
)) {
    try {
        $item = Get-ItemProperty -Path $policyPath -ErrorAction SilentlyContinue
        if ($item -and $item.PSObject.Properties.Name -contains "NativeMessagingUserLevelHosts" -and [string]$item.NativeMessagingUserLevelHosts -eq "0") {
            $policyBlocked = $true
        }
    } catch { }
}

Write-Host ""
if ($helperHealthy) {
    Write-Host "Helper status: RUNNING on 127.0.0.1:8765 (starts automatically at sign-in)." -ForegroundColor Green
}
Write-Host "Next step - load the browser extension (one-time):" -ForegroundColor Cyan
Write-Host "  Chrome: open chrome://extensions -> enable Developer mode -> Load unpacked -> select:"
Write-Host "          $extDest"
Write-Host "  Edge  : open edge://extensions   -> enable Developer mode -> Load unpacked -> select the same folder"
Write-Host ""
Write-Host "Then open (or refresh) the Django page and choose channel 'Client (Outlook COM)'."
Write-Host "Logs: $InstallDir\helper.log and $InstallDir\native_host.log"
if ($policyBlocked) {
    Write-Host ""
    Write-Host "Note: a browser policy (NativeMessagingUserLevelHosts=0) blocks user-level native messaging on this PC." -ForegroundColor Yellow
    Write-Host "      The background helper fallback handles Outlook jobs automatically, so the client channel still works." -ForegroundColor Yellow
}
if ($OpenExtensionsPage -and -not $NoStart) {
    try {
        $chrome = Get-Command "chrome.exe" -ErrorAction SilentlyContinue
        if ($chrome) { Start-Process -FilePath $chrome.Source -ArgumentList "chrome://extensions" } else {
            $edge = Get-Command "msedge.exe" -ErrorAction SilentlyContinue
            if ($edge) { Start-Process -FilePath $edge.Source -ArgumentList "edge://extensions" }
        }
    } catch { }
}
