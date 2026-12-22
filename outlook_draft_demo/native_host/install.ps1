<#
.SYNOPSIS
Installs the native messaging host "com.example.outlook_draft_helper" for Chrome and Edge.
Per-user install (HKCU): no admin rights required.

.DESCRIPTION
1. Compiles a tiny launcher exe (C#) that pipes stdio to python native_host.py.
2. Writes the native host manifest JSON.
3. Registers the manifest for Chrome and Edge.

The Outlook Draft Helper extension (chrome_extension folder) has a pinned ID:
  acciccdpiddkkoehcmdcocajbffjnlec

.PARAMETER PythonPath
Python executable to use. Defaults to the first "python" on PATH.
Use the interpreter that has pywin32 installed.

.PARAMETER UseBat
Use a .bat launcher instead of compiling the launcher exe (debugging fallback).

.EXAMPLE
.\install.ps1
.EXAMPLE
.\install.ps1 -PythonPath "C:\Users\me\.venv\Scripts\python.exe"
#>
param(
    [string]$PythonPath = "",
    [switch]$UseBat
)

$ErrorActionPreference = "Stop"

$HostName = "com.example.outlook_draft_helper"
$ExtensionId = "acciccdpiddkkoehcmdcocajbffjnlec"
$Here = $PSScriptRoot

if (-not $PythonPath) {
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if (-not $cmd) {
        throw "python.exe not found on PATH. Pass -PythonPath C:\path\to\python.exe (the one with pywin32 installed)."
    }
    $PythonPath = $cmd.Source
}
if (-not (Test-Path $PythonPath)) { throw "Python not found at: $PythonPath" }

$HostScript = Join-Path $Here "native_host.py"
if (-not (Test-Path $HostScript)) { throw "native_host.py not found in $Here" }

# --- 1) Launcher -----------------------------------------------------------
if ($UseBat) {
    $Launcher = Join-Path $Here "run_host.bat"
    $bat = "@echo off`r`n`"$PythonPath`" `"$HostScript`"`r`n"
    Set-Content -Path $Launcher -Value $bat -Encoding ASCII
    Write-Host "Wrote launcher: $Launcher"
} else {
    $Launcher = Join-Path $Here "native_host_launcher.exe"
    $cs = @'
using System;
using System.Diagnostics;
using System.IO;
using System.Threading;

public static class NativeHostLauncher
{
    // Explicit blocking pump: read a chunk, write it immediately, flush.
    static void Pump(Stream src, Stream dst)
    {
        var buf = new byte[4096];
        try
        {
            while (true)
            {
                int n = src.Read(buf, 0, buf.Length);
                if (n <= 0) break;
                dst.Write(buf, 0, n);
                dst.Flush();
            }
        }
        catch (IOException) { }
        catch (ObjectDisposedException) { }
    }

    public static int Main()
    {
        const string Python = @"__PYTHON__";
        const string Script = @"__SCRIPT__";
        var psi = new ProcessStartInfo(Python, "\"" + Script + "\"")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true
        };
        using (var child = Process.Start(psi))
        {
            var toChild = new Thread(() => Pump(Console.OpenStandardInput(), child.StandardInput.BaseStream));
            var fromChild = new Thread(() => Pump(child.StandardOutput.BaseStream, Console.OpenStandardOutput()));
            var fromErr = new Thread(() => Pump(child.StandardError.BaseStream, Console.OpenStandardError()));
            toChild.IsBackground = fromChild.IsBackground = fromErr.IsBackground = true;
            toChild.Start();
            fromChild.Start();
            fromErr.Start();
            child.WaitForExit();
            return child.ExitCode;
        }
    }
}
'@
    $cs = $cs.Replace("__PYTHON__", $PythonPath).Replace("__SCRIPT__", $HostScript)
    if (Test-Path $Launcher) { Remove-Item $Launcher -Force }
    Add-Type -TypeDefinition $cs -OutputAssembly $Launcher -OutputType ConsoleApplication
    Write-Host "Compiled launcher: $Launcher"
}

# --- 2) Manifest ----------------------------------------------------------
$ManifestPath = Join-Path $Here "$HostName.json"
$manifest = [ordered]@{
    name            = $HostName
    description     = "Outlook Draft Helper native host (creates Outlook drafts via COM)"
    path            = $Launcher
    type            = "stdio"
    allowed_origins = @("chrome-extension://$ExtensionId/")
}
$json = $manifest | ConvertTo-Json -Depth 5
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($ManifestPath, $json, $utf8NoBom)
Write-Host "Wrote manifest: $ManifestPath"

# --- 3) Registry (Chrome + Edge, current user) ------------------------------
$regPaths = @(
    "HKCU:\Software\Google\Chrome\NativeMessagingHosts\$HostName",
    "HKCU:\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
)
foreach ($key in $regPaths) {
    New-Item -Path $key -Force -Value $ManifestPath | Out-Null
    Write-Host "Registered: $key"
}

Write-Host ""
Write-Host "Done. Now load the extension:"
Write-Host "  Chrome: chrome://extensions -> enable 'Developer mode' -> 'Load unpacked' -> select outlook_draft_demo\chrome_extension"
Write-Host "  Edge  : edge://extensions  -> enable 'Developer mode' -> 'Load unpacked' -> select outlook_draft_demo\chrome_extension"
Write-Host "The extension ID is pinned to: $ExtensionId"
Write-Host ""
Write-Host "Requires pywin32 in the chosen Python: $PythonPath -m pip install pywin32"
