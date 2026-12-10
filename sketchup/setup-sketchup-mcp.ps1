<#
  SketchUp MCP (2ez4gcx/sketchup-mcp, Claude Desktop extension + SU MCP Bridge) -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-sketchup-mcp.ps1

  What it does:
    1. Downloads the official sketchup-mcp .mcpb (Claude Desktop extension) and su_mcp .rbz (SketchUp bridge)
       from GitHub and checks their SHA-256. Keeps copies in C:\Tools\SketchUp-MCP.
    2. Copies the SU MCP Bridge into the Plugins folder of every SketchUp version on this PC
       (%APPDATA%\SketchUp\SketchUp 20xx\SketchUp\Plugins).
    3. Removes older SketchUp MCP entries from the Claude Desktop config (they would give duplicate tools).
    4. Opens the .mcpb so Claude Desktop shows its "Install" dialog (or tells you how to add it by hand).
  No Python or Node.js needed: the extension runs on the Node.js built into Claude Desktop.

  Safe to run again: it re-copies the bridge and skips step 4 when this version of the extension is already installed.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Version    = '1.9.0',
    [string]$McpbSha256 = 'd966577373e8e5001a125c08a4ca30a9beb7e1cfae009087cb1db2a0c0fc5be5',
    [string]$RbzSha256  = 'f331dbbe443d7139f235ffac049a52292f07c0e007dc22366a088a4e6169832f',
    [string]$ToolsDir   = 'C:\Tools\SketchUp-MCP',
    [switch]$Reinstall,
    [switch]$NoLaunch      # for testing: don't open Claude Desktop or Explorer at the end
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$BaseUrl  = "https://github.com/2ez4gcx/sketchup-mcp/releases/download/v$Version"
$McpbName = "sketchup-mcp-$Version.mcpb"
$RbzName  = "su_mcp-$Version.rbz"
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can configure the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-SketchUp-MCP.bat by double-clicking it normally." }
Write-Host "Setting up SketchUp MCP $Version for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0b. Claude Desktop must be closed while the config is edited (it can overwrite the file when it quits).
#     Match only the desktop app (not the Claude Code CLI, which is also claude.exe).
function Get-ClaudeDesktop {
    Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
        # Store/MSIX build runs from ...\WindowsApps\AnthropicPBC.Claude_<ver>\app\Claude.exe
        $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
    }
}
function Open-ClaudeDesktop {
    if ($script:claudeExe -and (Test-Path $script:claudeExe) -and $script:claudeExe -notmatch '\\WindowsApps\\') { Start-Process $script:claudeExe; return $true }
    $classic = Join-Path $env:LOCALAPPDATA 'AnthropicClaude\claude.exe'
    if (Test-Path $classic) { Start-Process $classic; return $true }
    $pkg = Get-AppxPackage -ErrorAction SilentlyContinue | Where-Object { $_.Name -like '*Claude*' } | Select-Object -First 1
    if ($pkg) {
        try {
            [xml]$man = Get-Content (Join-Path $pkg.InstallLocation 'AppxManifest.xml')
            $appId = @($man.Package.Applications.Application)[0].Id
            Start-Process "shell:AppsFolder\$($pkg.PackageFamilyName)!$appId"; return $true
        } catch { }
    }
    return $false
}
$claudeExe = (Get-ClaudeDesktop | Select-Object -First 1).Path
if (Get-ClaudeDesktop) {
    Write-Host "`nClaude Desktop is open. It has to be closed during setup (it is reopened at the end)." -ForegroundColor Yellow
    Read-Host "Save anything you're typing in Claude, then press Enter to close it"
    Get-ClaudeDesktop | Stop-Process -Force -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 20 -and (Get-ClaudeDesktop); $i++) { Start-Sleep -Milliseconds 500 }
    if (Get-ClaudeDesktop) { Stop-Setup "Could not close Claude Desktop. Quit it from the system tray (right-click the Claude icon -> Quit) and run this again." }
    Write-Host "Claude Desktop closed."
}

# 0c. SketchUp must be closed so the bridge files can be replaced. Never force-close it (unsaved models).
while (Get-Process -Name SketchUp -ErrorAction SilentlyContinue) {
    Write-Host "`nSketchUp is open. It has to be closed while the bridge installs." -ForegroundColor Yellow
    Read-Host "Save your model, close SketchUp, then press Enter"
}

# 1. Find the Claude Desktop data folders and config files, and check the configs are readable BEFORE changing anything.
#    Newer Claude Desktop: %LOCALAPPDATA%\Claude-Data\<package>\ (live). Older: %APPDATA%\Claude\ or the MSIX LocalCache.
Write-Step "Checking Claude Desktop"
$claudeDirs = @()
$dataRoot = Join-Path $env:LOCALAPPDATA 'Claude-Data'
if (Test-Path $dataRoot) { $claudeDirs += @(Get-ChildItem $dataRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object FullName) }
$claudeDirs += Join-Path $env:APPDATA 'Claude'
Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter '*Claude_*' -ErrorAction SilentlyContinue | ForEach-Object {
    $claudeDirs += Join-Path $_.FullName 'LocalCache\Roaming\Claude'
}
$claudeDirs = @($claudeDirs | Where-Object { Test-Path $_ })
if ($claudeDirs.Count -eq 0) {
    Stop-Setup ("Claude Desktop's settings folder was not found. Is Claude Desktop installed?`n" +
        "Open Claude Desktop once, sign in, quit it (system tray icon -> Quit), then run this setup again.")
}
$configs = @($claudeDirs | ForEach-Object { Join-Path $_ 'claude_desktop_config.json' } | Where-Object { Test-Path $_ })
foreach ($cfgPath in $configs) {
    $raw = [IO.File]::ReadAllText($cfgPath)
    if ($raw.Trim()) {
        try { $null = $raw | ConvertFrom-Json }
        catch {
            Stop-Setup ("This Claude config file is not valid JSON, so it was left unchanged:`n  $cfgPath`n" +
                "Usually a missing comma or bracket from a manual edit. Fix it (or send it to the person who shared this setup), then run setup again.")
        }
    }
    Write-Host "  config: $cfgPath"
}

# Is this version of the extension already installed? (Claude unpacks it to <data>\Claude Extensions\<id>\manifest.json)
$installedVersions = @()
foreach ($d in $claudeDirs) {
    Get-ChildItem (Join-Path $d 'Claude Extensions') -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        $m = Join-Path $_.FullName 'manifest.json'
        if (Test-Path $m) {
            try { $j = [IO.File]::ReadAllText($m) | ConvertFrom-Json } catch { return }
            if ($j.name -eq 'sketchup-mcp') { $installedVersions += [string]$j.version }
        }
    }
}
if ($installedVersions.Count) { Write-Host "  SketchUp MCP extension already in Claude: v$($installedVersions -join ', v')" }

# 2. Find SketchUp's per-user Plugins folders (one per SketchUp version that has been opened at least once).
Write-Step "Looking for SketchUp"
$suRoot = Join-Path $env:APPDATA 'SketchUp'
$suVersions = @(Get-ChildItem $suRoot -Directory -Filter 'SketchUp 20*' -ErrorAction SilentlyContinue |
    Where-Object { $_.Name -match '^SketchUp 20\d\d$' -and [int]($_.Name.Substring(9)) -ge 2017 } | Sort-Object Name)
if ($suVersions.Count -eq 0) {
    Stop-Setup ("No SketchUp 2017 or newer was found for this Windows user.`n" +
        "Install SketchUp, open it once (so it creates its settings folder), close it, then run this setup again.")
}
$suVersions | ForEach-Object { Write-Host "  found: $($_.Name)" }

# 3. Download the official files and check their SHA-256.
Write-Step "Downloading SketchUp MCP $Version from GitHub"
New-Item -ItemType Directory -Force -Path $ToolsDir | Out-Null
foreach ($f in @(@{ Name = $McpbName; Sha = $McpbSha256 }, @{ Name = $RbzName; Sha = $RbzSha256 })) {
    $dest = Join-Path $ToolsDir $f.Name
    $ok = (Test-Path $dest) -and ((Get-FileHash $dest -Algorithm SHA256).Hash.ToLower() -eq $f.Sha)
    if (-not $ok) {
        try { Invoke-WebRequest -Uri "$BaseUrl/$($f.Name)" -OutFile $dest -UseBasicParsing }
        catch { Stop-Setup "Could not download $BaseUrl/$($f.Name)`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
        if ((Get-FileHash $dest -Algorithm SHA256).Hash.ToLower() -ne $f.Sha) {
            Remove-Item $dest -Force -ErrorAction SilentlyContinue
            Stop-Setup "$($f.Name) is damaged or not the official file (checksum mismatch). Run setup again."
        }
    }
    Unblock-File $dest -ErrorAction SilentlyContinue
    Write-Host "  $($f.Name) verified (SHA-256 OK)"
}

# 4. Install the SU MCP Bridge: su_mcp.rb + su_mcp\main.rb from the .rbz (a zip) into every Plugins folder.
#    Same files and folders as the extension's own install_sketchup_bridge tool; the bridge's token file is created there too.
Write-Step "Installing the SU MCP Bridge into SketchUp"
Add-Type -AssemblyName System.IO.Compression.FileSystem
$stage = Join-Path $env:TEMP "sketchup-mcp-bridge-$Version"
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
[IO.Compression.ZipFile]::ExtractToDirectory((Join-Path $ToolsDir $RbzName), $stage)
if (-not (Test-Path (Join-Path $stage 'su_mcp.rb')) -or -not (Test-Path (Join-Path $stage 'su_mcp\main.rb'))) {
    Stop-Setup "The bridge package does not contain the expected files. Run setup again."
}
foreach ($v in $suVersions) {
    $plugins = Join-Path $v.FullName 'SketchUp\Plugins'
    try {
        New-Item -ItemType Directory -Force -Path (Join-Path $plugins 'su_mcp') | Out-Null
        Copy-Item (Join-Path $stage 'su_mcp.rb') $plugins -Force
        Copy-Item (Join-Path $stage 'su_mcp\main.rb') (Join-Path $plugins 'su_mcp') -Force
        Write-Host "  $($v.Name): $plugins"
    } catch { Stop-Setup "Could not copy the bridge into $plugins. Is SketchUp still running? Details: $($_.Exception.Message)" }
}
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue

# 5. Remove older SketchUp MCP servers from the config (mhyrr sketchup-mcp, zinin sketchup-mcp2, etc.):
#    the extension's own notes say they cause duplicate tools. Everything else is kept.
Write-Step "Checking the Claude Desktop config for older SketchUp MCP servers"
$removedAny = $false
foreach ($cfgPath in $configs) {
    $raw = [IO.File]::ReadAllText($cfgPath)
    if (-not $raw.Trim()) { continue }
    $cfg = $raw | ConvertFrom-Json
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) { continue }
    $old = @($cfg.mcpServers.PSObject.Properties | Where-Object {
        $_.Name -match '^sketchup' -or (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'sketchup[-_]?mcp|su_mcp')
    } | ForEach-Object { $_.Name })
    if ($old.Count) {
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $old) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($cfgPath, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "  removed '$($old -join ', ')' from $cfgPath (backup saved)"
        $removedAny = $true
    }
}
if (-not $removedAny) { Write-Host "  none found" }

# 6. Install the Claude Desktop extension.
$mcpbPath = Join-Path $ToolsDir $McpbName
if (($installedVersions -contains $Version) -and -not $Reinstall) {
    Write-Step "SketchUp MCP $Version is already installed in Claude Desktop - skipping"
    $needManual = $false
    if (-not $NoLaunch) { $null = Open-ClaudeDesktop }
} else {
    Write-Step "Adding the SketchUp MCP extension to Claude Desktop"
    # Double-click install only works where Claude registered .mcpb files (the Store version does not).
    $hasAssoc = (Test-Path 'Registry::HKEY_CLASSES_ROOT\.mcpb') -or (Test-Path 'HKCU:\Software\Classes\.mcpb')
    $needManual = $true
    if ($hasAssoc -and -not $NoLaunch) {
        try { Start-Process -FilePath $mcpbPath; $needManual = $false } catch { }
    }
    if ($needManual -and -not $NoLaunch) {
        if (-not (Open-ClaudeDesktop)) { Write-Host "  (Open Claude Desktop yourself from the Start menu.)" -ForegroundColor Yellow }
        Start-Process explorer.exe "/select,`"$mcpbPath`""
    }
}

Write-Step "Done"
if ($needManual) {
    Write-Host @"
Last step - add the extension in Claude Desktop (an Explorer window shows the file):
  1. In Claude Desktop: Settings -> Extensions -> Advanced settings -> 'Install Extension...'
  2. Pick:  $mcpbPath
  3. Click Install. Leave 'Allow run_ruby' ON unless you open models from people you don't know.
"@ -ForegroundColor Yellow
} elseif (-not ($installedVersions -contains $Version) -or $Reinstall) {
    Write-Host "In the Claude Desktop window that opened, click Install for 'SketchUp MCP'." -ForegroundColor Yellow
}
Write-Host @"

Then:
  1. Open SketchUp. Check Extensions -> SU MCP Bridge -> Status: the server should be running on 127.0.0.1:9876.
  2. In Claude Desktop: Settings -> Extensions -> 'SketchUp MCP' should be Enabled.
  3. Try: "Ping SketchUp, then tell me what's in my model."

Tips:
  - Each change Claude makes is one Undo step in SketchUp. Save your model before big requests.
  - Claude asks before running tools; read run_ruby code before you allow it.

Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude Extensions page.
"@
