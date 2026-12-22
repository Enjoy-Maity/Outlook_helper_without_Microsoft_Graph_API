<#
.SYNOPSIS
Removes the native messaging host registration for Chrome and Edge (current user).
#>
$ErrorActionPreference = "Stop"

$HostName = "com.example.outlook_draft_helper"
$Here = $PSScriptRoot

foreach ($key in @(
    "HKCU:\Software\Google\Chrome\NativeMessagingHosts\$HostName",
    "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
)) {
    if (Test-Path $key) {
        Remove-Item -Path $key -Recurse -Force
        Write-Host "Removed: $key"
    }
}

foreach ($file in @("$HostName.json", "native_host_launcher.exe", "run_host.bat", "native_host.log")) {
    $path = Join-Path $Here $file
    if (Test-Path $path) {
        Remove-Item $path -Force
        Write-Host "Deleted: $path"
    }
}

Write-Host "Uninstalled. Remove the extension from chrome://extensions if you no longer need it."
