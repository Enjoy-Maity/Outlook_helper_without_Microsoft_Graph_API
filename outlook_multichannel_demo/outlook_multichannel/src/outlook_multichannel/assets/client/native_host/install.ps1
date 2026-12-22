<#
.SYNOPSIS
Installs the native messaging host "com.example.outlook_draft_helper" for Chrome and Edge.
Per-user install (HKCU): no admin rights required.

.DESCRIPTION
1. Writes a launcher (.bat by default, or compiles a tiny C# .exe with -CompileExe)
   that pipes stdio to python native_host.py.
2. Writes the native host manifest JSON.
3. Registers the manifest for Chrome and Edge.

The Outlook Native Bridge extension (client_extension\extension folder) has a pinned ID:
  acciccdpiddkkoehcmdcocajbffjnlec

.PARAMETER PythonPath
Python executable to use. Defaults to the first "python" on PATH.
Use the interpreter that has pywin32 installed.

.PARAMETER UseBat
Use a .bat launcher (default). Chromium launches non-.exe hosts through cmd.exe,
which avoids endpoint security blocking unsigned freshly compiled executables.

.PARAMETER CompileExe
Compile the small C# launcher exe instead of using the .bat launcher.

.PARAMETER Machine
Register the host for all users (HKLM) instead of the current user (HKCU).
Needed when the browser policy NativeMessagingUserLevelHosts=0 blocks
per-user hosts ("Access to the native messaging host was disabled by the
system administrator"). Requires an elevated PowerShell.

.EXAMPLE
.\install.ps1
.EXAMPLE
.\install.ps1 -PythonPath "C:\Users\me\.venv\Scripts\python.exe"
.EXAMPLE
.\install.ps1 -Machine
#>
param(
    [string]$PythonPath = "",
    [switch]$UseBat,
    [switch]$CompileExe,
    [switch]$Machine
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
# Default to the .bat launcher: browser launches it via cmd.exe, and it is not
# affected by endpoint security removing freshly compiled unsigned .exe files.
if ($CompileExe -and -not $UseBat) {
    $Launcher = Join-Path $Here "native_host_launcher.exe"
    $cs = @'
using System;
using System.Diagnostics;
using System.IO;
using System.Threading;

public static class NativeHostLauncher
{
    // Explicit blocking pump: read a chunk, write it immediately, flush.
    // Close the destination when the source reaches EOF, otherwise the child
    // (python host) never sees EOF on its stdin and lingers after each job.
    static void Pump(Stream src, Stream dst, bool closeDst)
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
        finally
        {
            if (closeDst)
            {
                try { dst.Close(); } catch (Exception) { }
            }
        }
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
            var toChild = new Thread(() => Pump(Console.OpenStandardInput(), child.StandardInput.BaseStream, true));
            var fromChild = new Thread(() => Pump(child.StandardOutput.BaseStream, Console.OpenStandardOutput(), false));
            var fromErr = new Thread(() => Pump(child.StandardError.BaseStream, Console.OpenStandardError(), false));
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

    # Stop running host instances so the launcher exe can be replaced.
    Get-CimInstance Win32_Process | Where-Object {
        $_.Name -eq "native_host_launcher.exe" -or
        ($_.Name -match "^python" -and $_.CommandLine -match "native_host\.py")
    } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Sleep -Milliseconds 500

    if (Test-Path $Launcher) { Remove-Item $Launcher -Force }
    Add-Type -TypeDefinition $cs -OutputAssembly $Launcher -OutputType ConsoleApplication
    Write-Host "Compiled launcher: $Launcher"
} else {
    $Launcher = Join-Path $Here "run_host.bat"
    $bat = "@echo off`r`n`"$PythonPath`" -u `"$HostScript`"`r`n"
    Set-Content -Path $Launcher -Value $bat -Encoding ASCII
    Write-Host "Wrote launcher: $Launcher"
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

# --- 3) Registry (Chrome + Edge) --------------------------------------------
$hive = if ($Machine) { "HKLM:" } else { "HKCU:" }
if ($Machine) {
    $principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw "Machine-wide install needs an elevated PowerShell (Run as Administrator), or omit -Machine."
    }
}
$regPaths = @(
    "$hive\Software\Google\Chrome\NativeMessagingHosts\$HostName",
    "$hive\Software\Microsoft\Edge\NativeMessagingHosts\$HostName"
)
foreach ($key in $regPaths) {
    New-Item -Path $key -Force -Value $ManifestPath | Out-Null
    Write-Host "Registered: $key"
}

Write-Host ""
Write-Host "Done. Now load the extension:"
Write-Host "  Chrome: chrome://extensions -> enable 'Developer mode' -> 'Load unpacked' -> select outlook_multichannel_demo\client_extension\extension"
Write-Host "  Edge  : edge://extensions  -> enable 'Developer mode' -> 'Load unpacked' -> select outlook_multichannel_demo\client_extension\extension"
Write-Host "The extension ID is pinned to: $ExtensionId"
Write-Host ""
Write-Host "Requires pywin32 in the chosen Python: $PythonPath -m pip install pywin32"
