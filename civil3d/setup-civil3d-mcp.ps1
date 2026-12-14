<#
  Civil 3D MCP (HorizunGroup/horizun-civil3d-mcp, Community release 0.9.7) -> Claude Desktop
  Made for Civil 3D 2024. Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal
  (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-civil3d-mcp.ps1

  What it does:
    1. Checks that Civil 3D 2024 is installed and that Civil 3D and Claude Desktop are closed.
    2. Downloads the official Horizun Civil 3D MCP release zip from GitHub and checks its SHA-256.
    3. Runs the installer that ships inside that zip. It copies the Civil 3D plugin to
       %APPDATA%\Autodesk\ApplicationPlugins\Horizun.Civil3D.bundle and the server to
       %LOCALAPPDATA%\Programs\Horizun\Civil3D-MCP\server, re-checks every installed file (SHA-256),
       rolls back if anything fails, and adds the plugin folder to Civil 3D's trusted locations
       (existing Civil 3D profiles only, with a backup). Nothing needs admin rights.
    4. Adds the "horizun-civil3d" entry to EVERY Claude Desktop config location. The release's own installer
       only knows the old %APPDATA%\Claude file, but newer Claude Desktop reads %LOCALAPPDATA%\Claude-Data\<package>\.

  Safe to run again: if this version is already installed it skips the download and just repairs the config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Version = '0.9.7',
    [string]$Sha256  = '268caa5b567a1c6a01e7e64c8e8838e951c7ff9de6d5bf1564a45350cef3ddee',
    [switch]$Reinstall
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes big downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$EntryName   = 'horizun-civil3d'
$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\Horizun\Civil3D-MCP'
$ServerDir   = Join-Path $InstallRoot 'server'
$ServerExe   = Join-Path $ServerDir 'horizun-civil3d-mcp.exe'
$BundleDir   = Join-Path $env:APPDATA 'Autodesk\ApplicationPlugins\Horizun.Civil3D.bundle'
$Supported   = @(2024, 2025, 2026)   # years this release has a build for; 2024 is the one this setup is made for
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can configure the wrong user profile.
#    Everything here installs per user, so admin rights are never needed.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-Civil3D-MCP.bat by double-clicking it normally." }
Write-Host "Setting up Civil 3D MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0b. Claude Desktop must be closed: it can overwrite the config when it quits, and it locks the server file.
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

# 2. Find Civil 3D. The Horizun installer looks only in C:\Program Files\Autodesk\AutoCAD <year>\C3D,
#    and plain AutoCAD (no C3D folder) does not count.
Write-Step "Looking for Civil 3D"
$civilYears = @(2018..2027 | Where-Object { Test-Path "C:\Program Files\Autodesk\AutoCAD $_\C3D\AeccDbMgd.dll" })
if ($civilYears.Count) { Write-Host "  found Civil 3D $($civilYears -join ', ')" }
if ($civilYears -notcontains 2024) {
    $usable = @($civilYears | Where-Object { $Supported -contains $_ })
    if ($usable.Count -eq 0) {
        if ($civilYears.Count) {
            Stop-Setup ("This PC has Civil 3D $($civilYears -join ', '), but this tool works only with Civil 3D 2024 (and 2025/2026).`n" +
                "Civil 3D 2023 and older are not supported. Nothing was changed.")
        }
        Stop-Setup ("Civil 3D 2024 was not found (looked in C:\Program Files\Autodesk\AutoCAD 2024\C3D).`n" +
            "This needs full Civil 3D, not plain AutoCAD. Nothing was changed.")
    }
    Write-Host "  Civil 3D 2024 is not installed. This setup is made for 2024, but the package also has a build for $($usable -join ', '), so it continues." -ForegroundColor Yellow
}
# Civil 3D writes its profile (where trusted folders are kept) the first time it is opened. Plain AutoCAD 2024
# uses the same R24.3 key, so look for a Civil 3D profile (the only ones the Horizun installer updates).
$civil2024Opened = @(Get-ChildItem 'HKCU:\Software\Autodesk\AutoCAD\R24.3' -ErrorAction SilentlyContinue | Where-Object {
    (Test-Path -LiteralPath "$($_.PSPath)\Profiles\<<C3D_Metric>>") -or (Test-Path -LiteralPath "$($_.PSPath)\Profiles\<<C3D_Imperial>>")
}).Count -gt 0

# 3. Is this version already installed? (The Horizun installer writes manifest.json with its version.)
$installedVersion = $null
$manifestPath = Join-Path $InstallRoot 'manifest.json'
if (Test-Path $manifestPath) {
    try { $installedVersion = (Get-Content $manifestPath -Raw | ConvertFrom-Json).version } catch { }
}
$haveIt = ($installedVersion -eq $Version) -and (Test-Path $ServerExe) -and (Test-Path (Join-Path $BundleDir 'PackageContents.xml'))
if ($haveIt -and -not $Reinstall) {
    Write-Step "Horizun Civil 3D MCP $Version is already installed - skipping the download"
} else {
    # 3b. Civil 3D must be closed, or its plugin files can't be replaced. Never force-close it (unsaved drawings).
    while (Get-Process -Name acad -ErrorAction SilentlyContinue) {
        Write-Host "`nCivil 3D (or AutoCAD) is open. It has to be closed while the plugin installs." -ForegroundColor Yellow
        Read-Host "Save your drawings, close every Civil 3D window, then press Enter"
    }
    # The server file is locked while an AI app (for example Claude Code) is running it.
    $serverPrefix = $ServerDir.TrimEnd('\') + '\'
    $busy = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        try { $_.Path -and $_.Path.StartsWith($serverPrefix, [StringComparison]::OrdinalIgnoreCase) } catch { $false }
    })
    if ($busy.Count) { Stop-Setup "The Civil 3D MCP server is still running, probably in Claude Code or another AI app. Close those apps, then run setup again." }

    # 4. Download the official release zip and check its SHA-256.
    $zipName = "horizun-civil3d-mcp-$Version.zip"
    $url     = "https://github.com/HorizunGroup/horizun-civil3d-mcp/releases/download/v$Version/$zipName"
    Write-Step "Downloading $zipName (about 45 MB)"
    $dlDir = Join-Path $env:TEMP 'civil3d-mcp-setup'
    if (Test-Path $dlDir) { Remove-Item $dlDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $dlDir | Out-Null
    $zipPath = Join-Path $dlDir $zipName
    try { Invoke-WebRequest -Uri $url -OutFile $zipPath -UseBasicParsing }
    catch { Stop-Setup "Could not download $url`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
    $hash = (Get-FileHash $zipPath -Algorithm SHA256).Hash.ToLower()
    if ($hash -ne $Sha256) {
        Remove-Item $dlDir -Recurse -Force -ErrorAction SilentlyContinue
        Stop-Setup "The download is damaged or not the official file (checksum mismatch). Run setup again."
    }
    Write-Host "  download verified (SHA-256 OK)"

    $pkgDir = Join-Path $dlDir 'package'
    try { Expand-Archive -Path $zipPath -DestinationPath $pkgDir -Force }
    catch { Stop-Setup "Could not unpack the download. Antivirus may be blocking it. Details: $($_.Exception.Message)" }
    Get-ChildItem $pkgDir -Recurse -File | Unblock-File -ErrorAction SilentlyContinue
    $installer = Join-Path $pkgDir 'install.ps1'
    if (-not (Test-Path $installer) -or -not (Test-Path (Join-Path $pkgDir 'Horizun.Civil3D.bundle'))) {
        Stop-Setup "The download does not contain the expected installer. Run setup again."
    }

    # 5. Run the release's own installer: copies, verifies (SHA-256), rolls back on failure, and adds the
    #    plugin folder to Civil 3D's trusted locations. Claude Desktop is registered in step 7 instead.
    Write-Step "Running the Horizun installer"
    $psExe = Join-Path $PSHOME 'powershell.exe'
    & $psExe -NoProfile -ExecutionPolicy Bypass -File $installer -RegisterTrustedPath
    $rc = $LASTEXITCODE
    if ($rc -eq 3) {
        Write-Host "`n  Some Civil 3D versions on this PC were skipped (see the line above). The others were installed." -ForegroundColor Yellow
    } elseif ($rc -ne 0) {
        Stop-Setup ("The Horizun installer stopped (exit code $rc). The red ERROR line above says why.`n" +
            "It changes nothing, or puts the previous version back, when it stops.")
    }
    if (($civilYears -contains 2024) -and -not (Test-Path (Join-Path $BundleDir 'Contents\2024\Horizun.Civil3D.dll'))) {
        Stop-Setup "The plugin for Civil 3D 2024 was not installed. The lines above say why."
    }
    Remove-Item $dlDir -Recurse -Force -ErrorAction SilentlyContinue
}

# 6. Check the installed server actually starts (catches antivirus blocks now, not later inside Claude).
Write-Step "Checking the server starts"
if (-not (Test-Path $ServerExe)) { Stop-Setup "The server was not found at $ServerExe after install. Run setup again." }
$started = $true
try { $serverVersion = & $ServerExe --version; if ($LASTEXITCODE -ne 0) { $started = $false } }
catch { $started = $false }   # a blocked exe throws instead of returning an exit code
if (-not $started) {
    Stop-Setup ("The server is installed but does not start. Antivirus may be blocking $ServerExe.`n" +
        "Then run setup again with a reinstall: powershell -ExecutionPolicy Bypass -File .\setup-civil3d-mcp.ps1 -Reinstall")
}
Write-Host "  $serverVersion"

# 7. Add the server to every Claude Desktop config, keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $ServerExe
    args    = @()
}
foreach ($cfgPath in $targets) {
    $cfg = $null
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        if ($raw.Trim()) { $cfg = $raw | ConvertFrom-Json }
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) {
        $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    # Remove any other Horizun Civil 3D entry under a different name, so the server is not loaded twice.
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'horizun-civil3d-mcp') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older Civil 3D MCP entry '$($p.Name)'"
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
if (($civilYears -contains 2024) -and -not $civil2024Opened) {
    Write-Host @"
Civil 3D 2024 has not been opened on this Windows account yet, so its trusted folders could not be updated.
The first time it opens, it may ask whether to load Horizun.Civil3D.dll. Choose Always Load.
"@ -ForegroundColor Yellow
}
Write-Host @"
Next:
  1. Open Civil 3D 2024 FIRST and open a drawing. For a first try, use a COPY of a real drawing.
     If Civil 3D asks whether to load Horizun.Civil3D.dll, choose Always Load.
  2. On the 'Horizun Hub' ribbon tab, click 'Estado del puente' (bridge status), or type HZ_STATUS.
     The line 'Canal: ... (publicado: Claude puede conectarse)' means Claude can connect.
  3. Then open Claude Desktop. Settings -> Developer: '$EntryName' should show as running.
  4. Try: "Check the Civil 3D connection, then list the surfaces and alignments in this drawing."

Tips:
  - Claude plans each change first (a dry run) and then applies it. Undo in Civil 3D with Ctrl+Z.
  - Saving, exporting, purging and PDF plotting stay off until you click 'Escritura completa' (full write)
    on the ribbon. It switches itself off when Civil 3D restarts.

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
