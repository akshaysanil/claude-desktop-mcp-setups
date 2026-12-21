<#
  STAAD.Pro MCP (BentleySystems/openstaad-mcp, official Bentley Claude Desktop extension) -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-staad-mcp.ps1

  What it does:
    1. Checks Windows (Bentley supports Windows 11) and looks for STAAD.Pro 2025 or newer.
    2. Downloads Bentley's official openstaad-mcp .mcpb (Claude Desktop extension) from GitHub and checks its SHA-256.
       Keeps a copy in C:\Tools\STAAD-MCP. If github.com is blocked, a copy of the same file placed next to this
       script is used instead (it is checked the same way).
    3. Removes older or hand-made STAAD MCP entries from the Claude Desktop config (they would give duplicate tools).
    4. Opens the .mcpb so Claude Desktop shows its "Install" dialog (or tells you how to add it by hand), and lists
       this PC's drives (C:\, D:\, ...) to add as Allowed Directories, so models can be anywhere on the PC.
  No Python, Node.js or admin rights needed: the extension is one signed program (openstaad-mcp.exe) that Claude runs.

  Safe to run again: it skips step 4 when this version of the extension is already installed.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Tag          = 'v26.0.2.41',          # GitHub release tag
    [string]$McpbVersion  = '26.0.2-41',           # "version" inside the .mcpb manifest for that tag
    [string]$McpbSha256   = '77bcacc641054a9ec44de7f9869d931ed406b571d00742a8ab29bde7b95b5117',
    [string]$ToolsDir     = 'C:\Tools\STAAD-MCP',
    [switch]$Reinstall,
    [switch]$AllowOldStaad,  # continue even if only STAAD.Pro 2024 or older is found (Bentley warns results may be wrong)
    [switch]$NoLaunch        # for testing: don't open Claude Desktop or Explorer at the end
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$DownloadUrl = "https://github.com/BentleySystems/openstaad-mcp/releases/download/$Tag/openstaad-mcp.mcpb"
$McpbName    = "openstaad-mcp-$($Tag.TrimStart('v')).mcpb"
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can configure the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-STAAD-MCP.bat by double-clicking it normally." }
Write-Host "Setting up STAAD.Pro MCP ($Tag) for Windows user: $env:USERNAME ($env:USERPROFILE)"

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

# 1. Windows version. Bentley supports Windows 11 only; Windows 10 is not blocked, but it is untested.
Write-Step "Checking Windows"
$build = [Environment]::OSVersion.Version.Build
if ($build -ge 22000) { Write-Host "  Windows 11 (build $build)" }
else {
    Write-Host "  Windows 10 or older (build $build). Bentley supports this server on Windows 11 only." -ForegroundColor Yellow
    Write-Host "  Setup continues, but it may not work on this PC." -ForegroundColor Yellow
}
# Smart App Control (Windows 11) blocked older, unsigned releases of openstaad-mcp.exe ("spawn UNKNOWN").
# 0 = off, 1 = on, 2 = evaluation. Only reported here; the setup never changes it.
$sac = $null
try { $sac = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -ErrorAction Stop).VerifiedAndReputablePolicyState } catch { }
if ($sac -eq 1 -or $sac -eq 2) {
    Write-Host "  Smart App Control is $(if ($sac -eq 1) { 'ON' } else { 'in evaluation mode' })." -ForegroundColor Yellow
    Write-Host "  This release is signed by Bentley, so it should be allowed. If Claude later says" -ForegroundColor Yellow
    Write-Host "  'Unable to connect to the extension server', see the guide (If something goes wrong)." -ForegroundColor Yellow
}

# 2. STAAD.Pro. Bentley supports 2025 (25.0.1) or newer; on older versions its own server warns that
#    "some results may be inaccurate due to known bugs in older releases".
Write-Step "Looking for STAAD.Pro"
$uninstallKeys = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
    'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
)
$staad = @(Get-ItemProperty $uninstallKeys -ErrorAction SilentlyContinue | Where-Object {
    $_.PSObject.Properties['DisplayName'] -and $_.DisplayName -match 'STAAD\s*\.?\s*Pro' -and $_.DisplayName -notmatch 'Help|Documentation|Example|Advisor|Licens'
} | ForEach-Object {
    $year = 0
    if ($_.DisplayName -match '\b(20\d\d)\b') { $year = [int]$Matches[1] }
    elseif ($_.PSObject.Properties['DisplayVersion'] -and "$($_.DisplayVersion)" -match '^(\d+)\.') {
        $major = [int]$Matches[1]
        # Since STAAD.Pro 2023 the version number is the year (23.x = 2023). CONNECT Edition is 22.x and older.
        $year = if ($major -ge 23 -and $major -lt 100) { 2000 + $major } else { 2022 }
    }
    elseif ($_.DisplayName -match 'CONNECT') { $year = 2022 }
    [pscustomobject]@{ Name = $_.DisplayName; Version = "$($_.DisplayVersion)"; Year = $year }
} | Sort-Object Year -Descending)

if ($staad.Count -eq 0) {
    Write-Host "  STAAD.Pro was not found in the list of installed programs." -ForegroundColor Yellow
    Write-Host "  The server needs STAAD.Pro 2025 or newer, installed and licensed on this PC." -ForegroundColor Yellow
    $ans = Read-Host "  Type Y and press Enter if STAAD.Pro 2025 or newer IS installed, or just press Enter to stop"
    if ($ans -notmatch '^[Yy]') { Stop-Setup "Install STAAD.Pro 2025 or newer first, then run this setup again." }
} else {
    $staad | ForEach-Object { Write-Host "  found: $($_.Name) $($_.Version)" }
    $best = $staad[0]
    if ($best.Year -lt 2025) {
        $msg = "The newest STAAD.Pro on this PC is '$($best.Name)'. Bentley's server supports STAAD.Pro 2025 or newer;`n" +
               "on older versions it warns that some results may be inaccurate because of known bugs in those releases."
        if (-not $AllowOldStaad) { Stop-Setup "$msg`nInstall STAAD.Pro 2025 or newer, then run this setup again." }
        Write-Host "  $msg" -ForegroundColor Yellow
        Write-Host "  Continuing because -AllowOldStaad was given. Check every result by hand." -ForegroundColor Yellow
    }
}

# 3. Find the Claude Desktop data folders and config files, and check the configs are readable BEFORE changing anything.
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

# Is this version of the extension already installed? Claude unpacks it to <data>\Claude Extensions\<id>\manifest.json.
# The same manifest name is used whether it came from GitHub or from Claude's extension directory.
$installedVersions = @()
foreach ($d in $claudeDirs) {
    Get-ChildItem (Join-Path $d 'Claude Extensions') -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        $m = Join-Path $_.FullName 'manifest.json'
        if (Test-Path $m) {
            try { $j = [IO.File]::ReadAllText($m) | ConvertFrom-Json } catch { return }
            if ($j.name -eq 'openstaad-mcp') { $installedVersions += [string]$j.version }
        }
    }
}
if ($installedVersions.Count) { Write-Host "  OpenSTAAD MCP extension already in Claude: $($installedVersions -join ', ')" }

# 4. Get the official .mcpb and check its SHA-256 (a copy next to this script is used if it matches).
Write-Step "Getting OpenSTAAD MCP $Tag (Bentley Systems)"
New-Item -ItemType Directory -Force -Path $ToolsDir | Out-Null
$dest = Join-Path $ToolsDir $McpbName
function Test-Sha($p) { (Test-Path $p) -and ((Get-FileHash $p -Algorithm SHA256).Hash.ToLower() -eq $McpbSha256) }
if (-not (Test-Sha $dest)) {
    $local = @('openstaad-mcp.mcpb', $McpbName) | ForEach-Object { Join-Path $PSScriptRoot $_ } | Where-Object { Test-Sha $_ } | Select-Object -First 1
    if ($local) {
        Copy-Item $local $dest -Force
        Write-Host "  using the copy next to this script: $local"
    } else {
        try { Invoke-WebRequest -Uri $DownloadUrl -OutFile $dest -UseBasicParsing }
        catch {
            Stop-Setup ("Could not download $DownloadUrl`nCheck the internet connection (or ask IT whether github.com is blocked;" +
                " IT can put openstaad-mcp.mcpb next to this script instead). Details: $($_.Exception.Message)")
        }
        if (-not (Test-Sha $dest)) {
            Remove-Item $dest -Force -ErrorAction SilentlyContinue
            Stop-Setup "The downloaded file is damaged or not the official file (checksum mismatch). Run setup again."
        }
    }
}
Unblock-File $dest -ErrorAction SilentlyContinue
Write-Host "  $McpbName verified (SHA-256 OK)"

# 5. Remove older or hand-made STAAD MCP servers from the config (e.g. a manual "openstaad" uvx entry, or another
#    STAAD MCP): with the extension installed they would give Claude two sets of STAAD tools. Everything else is kept.
Write-Step "Checking the Claude Desktop config for other STAAD MCP servers"
$removedAny = $false
foreach ($cfgPath in $configs) {
    $raw = [IO.File]::ReadAllText($cfgPath)
    if (-not $raw.Trim()) { continue }
    $cfg = $raw | ConvertFrom-Json
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) { continue }
    $old = @($cfg.mcpServers.PSObject.Properties | Where-Object {
        $_.Name -match '^(open)?staad' -or (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'openstaad|staad[-_ ]?mcp')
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

# 6. Install the Claude Desktop extension (Claude asks the user to confirm every new extension, so this can't be automated).
$alreadyThere = $installedVersions -contains $McpbVersion
if ($alreadyThere -and -not $Reinstall) {
    Write-Step "OpenSTAAD MCP $McpbVersion is already installed in Claude Desktop - skipping"
    $needManual = $false
    if (-not $NoLaunch) { $null = Open-ClaudeDesktop }
} else {
    Write-Step "Adding the OpenSTAAD MCP extension to Claude Desktop"
    # Double-click install only works where Claude registered .mcpb files (the Store version does not).
    $hasAssoc = (Test-Path 'Registry::HKEY_CLASSES_ROOT\.mcpb') -or (Test-Path 'HKCU:\Software\Classes\.mcpb')
    $needManual = $true
    if ($hasAssoc -and -not $NoLaunch) {
        try { Start-Process -FilePath $dest; $needManual = $false } catch { }
    }
    if ($needManual -and -not $NoLaunch) {
        if (-not (Open-ClaudeDesktop)) { Write-Host "  (Open Claude Desktop yourself from the Start menu.)" -ForegroundColor Yellow }
        Start-Process explorer.exe "/select,`"$dest`""
    }
}

# Models can be anywhere on the PC, so every local hard drive is allowed (C:\, D:\, ...). The server itself
# still refuses Windows, Program Files, ProgramData and network paths whatever is allowed here.
$drives = @(Get-CimInstance Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction SilentlyContinue |
    ForEach-Object { "$($_.DeviceID)\" } | Sort-Object)
if ($drives.Count -eq 0) { $drives = @("$env:SystemDrive\") }
$driveList  = $drives -join '   '
$allowSteps = @"
Under 'Allowed Directories', ADD EACH DRIVE of this PC, so Claude can open, create and export
STAAD models wherever they are:   $driveList
(Click to add a folder, choose 'This PC', select the drive, click 'Select Folder'.
Desktop and Documents can stay.) Then make sure the extension is Enabled.
"@

Write-Step "Done"
if ($needManual) {
    Write-Host @"
Last step - add the extension in Claude Desktop (an Explorer window shows the file):
  1. In Claude Desktop: Settings -> Extensions -> Advanced settings -> 'Install Extension...'
  2. Pick:  $dest
  3. Click Install.
$allowSteps
"@ -ForegroundColor Yellow
} elseif (-not $alreadyThere -or $Reinstall) {
    Write-Host @"
In the Claude Desktop window that opened, click Install for 'OpenSTAAD MCP Server'.
$allowSteps
"@ -ForegroundColor Yellow
} else {
    Write-Host @"
To let Claude open, create and export STAAD files anywhere on this PC, check the extension's
Allowed Directories (Settings -> Extensions -> OpenSTAAD MCP Server) include:   $driveList
"@
}
Write-Host @"

Then:
  1. In STAAD.Pro, start a new empty model, or open a COPY of an existing one (not a live project file).
  2. In Claude Desktop: Settings -> Extensions -> 'OpenSTAAD MCP Server' should be Enabled.
  3. Start a new chat and try: "Check the STAAD.Pro connection, then summarise this model."

Tips:
  - Claude asks before it runs a STAAD tool. Read what it wants to do before you click Allow.
  - Claude saves only when you ask, before an analysis, or after adding new geometry.
    Work on a copy until you trust it.
  - Check every result Claude gives you, as you would check a junior engineer's work.

Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude Extensions page.
"@
