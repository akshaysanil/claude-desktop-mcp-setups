<#
  3ds Max MCP (cl0nazepamm/3dsmax-mcp, official Windows Setup) -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-3dsmax-mcp.ps1

  What it does:
    1. Downloads the official 3dsmax-mcp Setup.exe from GitHub and checks its SHA-256.
    2. Runs it (Windows asks for permission; it installs to C:\Program Files\3dsmax-mcp and adds the 3ds Max plugin).
    3. Adds the "3dsmax-mcp" entry to EVERY Claude Desktop config location. The official installer only writes the
       old %APPDATA%\Claude file, but newer Claude Desktop reads %LOCALAPPDATA%\Claude-Data\<package>\.

  Safe to run again: if this version is already installed it skips the download and just repairs the config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Version  = '2.0.1',
    [string]$Sha256   = '53b5af9ac0094384d88616a101b13886e87620e64745d1b6242b07c0372919e0',
    [switch]$Reinstall
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes big downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$EntryName  = '3dsmax-mcp'
$InstallDir = Join-Path $env:ProgramFiles '3dsmax-mcp'
$PythonExe  = Join-Path $InstallDir 'runtime\python.exe'
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can configure the wrong user profile.
#    (The official installer asks for admin rights by itself when it needs them.)
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-3dsMax-MCP.bat by double-clicking it normally." }
Write-Host "Setting up 3ds Max MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0b. Claude Desktop must be closed, or it can overwrite the config when it quits.
#     Match only the desktop app (not the Claude Code CLI, which is also claude.exe).
function Get-ClaudeDesktop {
    Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
    }
}
if (Get-ClaudeDesktop) {
    Write-Host "`nClaude Desktop is open. It has to be closed during setup." -ForegroundColor Yellow
    Read-Host "Save anything you're typing in Claude, then press Enter to close it"
    Get-ClaudeDesktop | Stop-Process -Force -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 20 -and (Get-ClaudeDesktop); $i++) { Start-Sleep -Milliseconds 500 }
    if (Get-ClaudeDesktop) { Stop-Setup "Could not close Claude Desktop. Quit it from the system tray (right-click the Claude icon -> Quit) and run this again." }
    Write-Host "Claude Desktop closed."
}

# 1. Find every Claude Desktop config location, and check they are readable BEFORE installing anything.
#    Newer Claude Desktop: %LOCALAPPDATA%\Claude-Data\<package>\claude_desktop_config.json (the live one).
#    Older versions: %APPDATA%\Claude\ or the MSIX LocalCache\Roaming\Claude\ folder.
Write-Step "Checking Claude Desktop config"
$candidates = @()
$dataRoot = Join-Path $env:LOCALAPPDATA 'Claude-Data'
if (Test-Path $dataRoot) {
    Get-ChildItem $dataRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        $candidates += Join-Path $_.FullName 'claude_desktop_config.json'
    }
}
$candidates += Join-Path $env:APPDATA 'Claude\claude_desktop_config.json'
Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter '*Claude_*' -ErrorAction SilentlyContinue | ForEach-Object {
    $candidates += Join-Path $_.FullName 'LocalCache\Roaming\Claude\claude_desktop_config.json'
}
$targets = @($candidates | Where-Object { Test-Path (Split-Path $_) })
if ($targets.Count -eq 0) {
    Stop-Setup ("Claude Desktop's settings folder was not found. Is Claude Desktop installed?`n" +
        "Open Claude Desktop once, sign in, quit it (system tray icon -> Quit), then run this setup again.")
}
foreach ($cfgPath in $targets) {
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        if ($raw.Trim()) {
            try { $null = $raw | ConvertFrom-Json }
            catch {
                Stop-Setup ("This Claude config file is not valid JSON, so it was left unchanged:`n  $cfgPath`n" +
                    "Usually a missing comma or bracket from a manual edit. Fix it (or send it to the person who shared this setup), then run setup again.")
            }
        }
    }
    Write-Host "  found: $cfgPath"
}

# 2. Is this version already installed? (Inno Setup registers itself under ...\Uninstall\<id>_is1.)
function Get-MaxMcpInstall {
    $roots = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
             'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall',
             'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
    foreach ($r in $roots) {
        Get-ChildItem $r -ErrorAction SilentlyContinue | ForEach-Object {
            $p = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
            if ($p.DisplayName -like '3dsmax-mcp*') { $p }
        }
    }
}
$existing = @(Get-MaxMcpInstall) | Select-Object -First 1
$haveIt = (Test-Path $PythonExe) -and $existing -and ($existing.DisplayVersion -eq $Version)
if ($haveIt -and -not $Reinstall) {
    Write-Step "3dsmax-mcp $Version is already installed - skipping the download"
} else {
    # 2b. 3ds Max must be closed, or its plugin files can't be replaced. Never force-close it (unsaved scenes).
    while (Get-Process -Name 3dsmax -ErrorAction SilentlyContinue) {
        Write-Host "`n3ds Max is open. It has to be closed while the plugin installs." -ForegroundColor Yellow
        Read-Host "Save your scene, close 3ds Max, then press Enter"
    }

    # 3. Download the official Setup.exe and check its SHA-256.
    $exeName = "3dsmax-mcp-$Version-Setup.exe"
    $url     = "https://github.com/cl0nazepamm/3dsmax-mcp/releases/download/v$Version/$exeName"
    Write-Step "Downloading $exeName (about 58 MB)"
    $dlDir = Join-Path $env:TEMP '3dsmax-mcp-setup'
    New-Item -ItemType Directory -Force -Path $dlDir | Out-Null
    $exePath = Join-Path $dlDir $exeName
    try { Invoke-WebRequest -Uri $url -OutFile $exePath -UseBasicParsing }
    catch { Stop-Setup "Could not download $url`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
    $hash = (Get-FileHash $exePath -Algorithm SHA256).Hash.ToLower()
    if ($hash -ne $Sha256) {
        Remove-Item $exePath -Force -ErrorAction SilentlyContinue
        Stop-Setup "The download is damaged or not the official file (checksum mismatch). Run setup again."
    }
    Write-Host "  download verified (SHA-256 OK)"
    Unblock-File $exePath -ErrorAction SilentlyContinue

    # 4. Run the official installer. Windows asks for permission; the user clicks through its screens.
    Write-Step "Running the 3dsmax-mcp installer"
    Write-Host "  - If Windows asks 'Do you want to allow this app to make changes?', click Yes."
    Write-Host "  - In the installer, tick Claude Desktop if it asks which apps to connect, keep the defaults, and click through to Finish."
    Write-Host "  This window waits until the installer is closed..."
    try { $proc = Start-Process -FilePath $exePath -Wait -PassThru }
    catch { Stop-Setup "The installer could not start (was the Windows permission prompt answered 'No'?). Run setup again and click Yes. Details: $($_.Exception.Message)" }
    if ($proc.ExitCode -ne 0) { Stop-Setup "The installer did not finish (exit code $($proc.ExitCode)). If you cancelled it, run setup again." }
    Remove-Item $exePath -Force -ErrorAction SilentlyContinue
}

# 5. Check the installed server actually loads (catches broken installs now, not later inside Claude).
Write-Step "Checking the server loads"
if (-not (Test-Path $PythonExe)) { Stop-Setup "The server was not found at $PythonExe after install. Run setup again, and finish the installer." }
$check = Start-Process -FilePath $PythonExe -ArgumentList '-c', '"import maxmcp.server"' -NoNewWindow -PassThru
if (-not $check.WaitForExit(60000)) { $check.Kill(); Stop-Setup "The server check did not finish within 60 seconds. Antivirus may be scanning $InstallDir - try again in a minute." }
if ($check.ExitCode -ne 0) { Stop-Setup "The server is installed but does not load (see the messages above). Run setup again with a reinstall: powershell -ExecutionPolicy Bypass -File .\setup-3dsmax-mcp.ps1 -Reinstall" }
Write-Host "  server loads OK"

# 6. Add the server to every Claude Desktop config, keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $PythonExe
    args    = @('-m', 'maxmcp.server')
}
foreach ($cfgPath in $targets) {
    $cfg = $null
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        if ($raw.Trim()) { $cfg = $raw | ConvertFrom-Json }   # re-read: the installer may have just written this file
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) {
        $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    # Remove any other 3ds Max MCP entry under a different name, so the server is not loaded twice.
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'maxmcp|3dsmax-mcp|3dsmax_mcp') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older 3ds Max MCP entry '$($p.Name)'"
        }
    }
    $others = @($cfg.mcpServers.PSObject.Properties | Where-Object { $_.Name -ne $EntryName } | ForEach-Object { $_.Name })
    $cfg.mcpServers | Add-Member -NotePropertyName $EntryName -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 50
    [IO.File]::WriteAllText($cfgPath, $json, (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    if ($others.Count) { $kept = "other MCP servers kept: $($others -join ', ')" } else { $kept = 'first MCP server in this config' }
    Write-Host "  wrote $cfgPath ($kept)"
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open 3ds Max FIRST and wait until it has fully loaded.
  2. Then open Claude Desktop.
  3. Settings -> Developer (or Extensions -> Local MCP servers): '$EntryName' should show as running.
  4. Try: "Check the 3ds Max bridge status, then create a box at the origin, 50 units on each side."

Tips:
  - Save your scene before asking Claude for big changes.
  - If a request hangs, close any pop-up box that is open in 3ds Max.

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
