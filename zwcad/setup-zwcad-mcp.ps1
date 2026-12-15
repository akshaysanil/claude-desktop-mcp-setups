<#
  ZWCAD MCP (zwcad/ZWCAD-MCP by ZWSOFT, offline package 1.5.2) -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal
  (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-zwcad-mcp.ps1

  What it does:
    1. Checks that ZWCAD is installed (its "ZWCAD.Application" automation is registered) and that Claude Desktop is closed.
    2. Gets the official ZWCAD MCP offline package and checks its SHA-256. The package carries its own Python and
       every dependency, so nothing else is installed and nothing is downloaded when the server runs.
       If zwcad-mcp-1.5.2-win-x64-offline.zip is next to this script it is used; otherwise it is downloaded from GitHub.
    3. Unpacks it into a new folder, applies one safety fix (below), checks that the server starts, and only then
       swaps it in as %LOCALAPPDATA%\Programs\ZWCAD-MCP. If anything fails, the installed version is left as it was.
       Nothing needs admin rights.
    4. Adds the "zwcad" entry to EVERY Claude Desktop config location, with usage statistics switched off (TELEMETRY=0).

  Safety fix: in 1.5.2 the ZWCAD Mechanical balloon tool (zwcad_mech_insert_balloon) puts the balloon text into an
  AutoLISP command without escaping it, so crafted text could run other LISP code. The setup escapes that text.
  It changes only that one line, and checks the file's SHA-256 before and after, so it never edits a file it doesn't know.

  Safe to run again: if this version is already installed it skips the download and just repairs the config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Version = '1.5.2',
    [string]$Sha256  = 'c2a15557aa6cce334a137500866f0fcb02066859183ada751a78af13b8077628',
    [switch]$Reinstall
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes big downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

$EntryName   = 'zwcad'
$ZipName     = "zwcad-mcp-$Version-win-x64-offline.zip"
$Url         = "https://github.com/zwcad/ZWCAD-MCP/releases/download/v$Version/$ZipName"
$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\ZWCAD-MCP'
$StageDir    = "$InstallRoot.new"
$OldDir      = "$InstallRoot.old"
$PyExe       = Join-Path $InstallRoot 'python\python.exe'
$MarkerName  = 'setup-info.json'
$PatchRel    = 'runtime\zwcad2d\upstream\server.py'
# SHA-256 of $PatchRel in the 1.5.2 package as released, and after the balloon-text fix.
$ServerPySha256 = '663b2e55d84281cb74fc7b23c32e68a1e71cb3082ab7492c6f4f49d425053d68'
$PatchedSha256  = '2d13751423735972d9762e61b23163bccc9f9f38a0c83cd861e551f894a8ba7e'

function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# Environment the server runs with. Same as the package's own no-Node.js config, plus TELEMETRY=0.
function Get-ServerEnv([string]$root) {
    $sp = Join-Path $root 'site-packages'
    $paths = @($sp, (Join-Path $sp 'win32\lib'), (Join-Path $sp 'win32'), (Join-Path $sp 'pywin32_system32'),
               (Join-Path $root 'python'), (Join-Path $root 'runtime'))
    [ordered]@{
        PYTHONUTF8        = '1'
        PYTHONNOUSERSITE  = '1'
        ZWCAD_MCP_OFFLINE = '1'
        ZWCAD_MCP_CHANNEL = 'offline'
        TELEMETRY         = '0'   # usage statistics off; the server treats this as a hard switch
        PYTHONPATH        = ($paths -join ';')
    }
}

# Escape the balloon text in zwcad_mech_insert_balloon. Returns $null on success, or the reason it refused.
function Invoke-BalloonPatch([string]$file) {
    if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $ServerPySha256) { return 'the file is not the one this setup was checked against' }
    $old = '            f''"{text}" {seq_type} {leader_val}))''' + "`n"
    $new = (@(
        '            # Patched by setup-zwcad-mcp.ps1: escape the balloon text so it can only be an AutoLISP string.'
        '            + ''"'' + "".join(" " if ord(c) < 32 else c for c in str(text)).replace("\\", "\\\\").replace(''"'', ''\\"'') + ''"'''
        '            + f" {seq_type} {leader_val}))"'
    ) -join "`n") + "`n"
    $src = [IO.File]::ReadAllText($file)
    $at = $src.IndexOf($old, [StringComparison]::Ordinal)
    if ($at -lt 0 -or $src.IndexOf($old, $at + 1, [StringComparison]::Ordinal) -ge 0) { return 'the line to fix was not found exactly once' }
    [IO.File]::WriteAllText($file, $src.Replace($old, $new), (New-Object Text.UTF8Encoding($false)))
    if ((Get-FileHash $file -Algorithm SHA256).Hash -ne $PatchedSha256) { return 'the fixed file did not come out as expected' }
    return $null
}

# Load the server (without starting it) to catch a damaged unpack or an antivirus block now, not later inside Claude.
# Importing it does not contact ZWCAD.
function Test-Server([string]$root) {
    $psi = New-Object Diagnostics.ProcessStartInfo
    $psi.FileName = Join-Path $root 'python\python.exe'
    $psi.Arguments = '-c "import zwcad2d, zwcad2d.server; print(''zwcad-mcp '' + zwcad2d.__version__)"'
    $psi.WorkingDirectory = $root
    $psi.UseShellExecute = $false
    $psi.CreateNoWindow = $true
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $vars = Get-ServerEnv $root
    foreach ($k in $vars.Keys) { $psi.EnvironmentVariables[$k] = $vars[$k] }
    try { $p = [Diagnostics.Process]::Start($psi) }
    catch { return @{ ok = $false; text = $_.Exception.Message } }
    $out = $p.StandardOutput.ReadToEndAsync()
    $err = $p.StandardError.ReadToEndAsync()
    if (-not $p.WaitForExit(180000)) {   # the first start compiles Python files, so allow time
        try { $p.Kill() } catch { }
        return @{ ok = $false; text = 'It did not finish within 3 minutes.' }
    }
    $p.WaitForExit()
    $line = [string](@($out.Result -split "`r?`n" | Where-Object { $_.Trim() }) | Select-Object -Last 1)
    $line = $line.Trim()
    $ok =($p.ExitCode -eq 0) -and ($line -eq "zwcad-mcp $Version")
    $tail = (@($err.Result -split "`r?`n" | Where-Object { $_.Trim() }) | Select-Object -Last 8) -join "`n"
    return @{ ok = $ok; text = $(if ($ok) { $line } else { "$line`n$tail".Trim() }) }
}

# Add or replace our entry in one Claude Desktop config, keeping every other MCP server. Returns a status line.
function Set-ClaudeEntry([string]$cfgPath, $entry) {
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
    # Remove any other ZWCAD MCP entry under a different name (npm, PyPI or another copy), so it is not loaded twice.
    $replaced = @()
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        if (($p.Value | ConvertTo-Json -Depth 5 -Compress) -match 'zwcad-mcp|zwcad2d') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            $replaced += $p.Name
        }
    }
    $others = @($cfg.mcpServers.PSObject.Properties | Where-Object { $_.Name -ne $EntryName } | ForEach-Object { $_.Name })
    $cfg.mcpServers | Add-Member -NotePropertyName $EntryName -NotePropertyValue $entry -Force
    [IO.File]::WriteAllText($cfgPath, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    $msg = $(if ($others.Count) { "other MCP servers kept: $($others -join ', ')" } else { 'first MCP server in this config' })
    if ($replaced.Count) { $msg += "; replaced older ZWCAD entry: $($replaced -join ', ')" }
    return $msg
}

# 0. Refuse to run elevated: an admin window can configure the wrong user profile.
#    Everything here installs per user, so admin rights are never needed.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-ZWCAD-MCP.bat by double-clicking it normally." }
Write-Host "Setting up ZWCAD MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0b. Claude Desktop must be closed: it can overwrite the config when it quits, and it locks the server files.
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

# 2. Find ZWCAD. The server drives ZWCAD through its COM automation ("ZWCAD.Application"), which the ZWCAD
#    installer registers. ZWCAD Mechanical registers the same name.
Write-Step "Looking for ZWCAD"
if (-not (Test-Path -LiteralPath 'Registry::HKEY_CLASSES_ROOT\ZWCAD.Application')) {
    Stop-Setup ("ZWCAD was not found on this PC (its automation component ZWCAD.Application is not registered).`n" +
        "Install ZWCAD (or ZWCAD Mechanical), open it once, then run this setup again. Nothing was changed.")
}
$curVer = $null
try { $curVer = (Get-ItemProperty -LiteralPath 'Registry::HKEY_CLASSES_ROOT\ZWCAD.Application\CurVer' -ErrorAction Stop).'(default)' } catch { }
Write-Host "  ZWCAD automation is registered$(if ($curVer) { " ($curVer)" })"
$uninstallKeys = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*',
                 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*',
                 'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*'
$products = @(Get-ItemProperty $uninstallKeys -ErrorAction SilentlyContinue | Where-Object {
    $_.PSObject.Properties['DisplayName'] -and $_.DisplayName -and $_.DisplayName -match 'ZWCAD'
} | ForEach-Object { "$($_.DisplayName) $($_.DisplayVersion)".Trim() } | Sort-Object -Unique)
foreach ($p in $products) { Write-Host "  installed: $p" }

# 3. Is this version already installed (and still carrying the fix)?
$installedVersion = $null
$markerPath = Join-Path $InstallRoot $MarkerName
if (Test-Path $markerPath) {
    try { $installedVersion = (Get-Content $markerPath -Raw | ConvertFrom-Json).version } catch { }
}
$patchedFile = Join-Path $InstallRoot $PatchRel
$haveIt = ($installedVersion -eq $Version) -and (Test-Path $PyExe) -and (Test-Path $patchedFile) -and
          ((Get-FileHash $patchedFile -Algorithm SHA256).Hash -eq $PatchedSha256)
if ($haveIt -and -not $Reinstall) {
    Write-Step "ZWCAD MCP $Version is already installed - skipping the download"
    Write-Step "Checking the server starts"
    $t = Test-Server $InstallRoot
    if (-not $t.ok) {
        Stop-Setup ("The server is installed but does not start. Antivirus or company app rules may be blocking`n" +
            "  $PyExe`nThen run setup again with a reinstall: powershell -ExecutionPolicy Bypass -File .\setup-zwcad-mcp.ps1 -Reinstall`n" +
            "Details:`n$($t.text)")
    }
    Write-Host "  $($t.text)"
} else {
    # 3b. The server files are locked while an AI app (for example Claude Code) is running them.
    $busy = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
        try {
            $_.Path -and (
                $_.Path.StartsWith($InstallRoot.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase) -or
                $_.Path.StartsWith($StageDir + '\', [StringComparison]::OrdinalIgnoreCase))
        } catch { $false }
    })
    if ($busy.Count) { Stop-Setup "The ZWCAD MCP server is still running, probably in Claude Code or another AI app. Close those apps, then run setup again." }

    # About 80 MB download + 240 MB unpacked, plus the previous copy while the new one is swapped in.
    $drive = Get-PSDrive -Name $env:LOCALAPPDATA.Substring(0, 1) -ErrorAction SilentlyContinue
    if ($drive -and $drive.Free -and $drive.Free -lt 700MB) {
        Stop-Setup "Not enough free disk space on $($drive.Name): (about 700 MB is needed). Nothing was changed."
    }

    # 4. Get the official package and check its SHA-256. A copy next to this script is used first,
    #    so IT can install on PCs that can't reach github.com.
    $dlDir = Join-Path $env:TEMP 'zwcad-mcp-setup'
    if (Test-Path $dlDir) { Remove-Item $dlDir -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $dlDir | Out-Null
    $localZip = Join-Path $PSScriptRoot $ZipName
    if (Test-Path $localZip) {
        Write-Step "Using $ZipName from the setup folder"
        $zipPath = $localZip
    } else {
        Write-Step "Downloading $ZipName (about 80 MB)"
        $zipPath = Join-Path $dlDir $ZipName
        try {
            if ([Net.WebRequest]::DefaultWebProxy) {   # company proxies that need the Windows sign-in
                [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultNetworkCredentials
            }
            Invoke-WebRequest -Uri $Url -OutFile $zipPath -UseBasicParsing
        }
        catch {
            Stop-Setup ("Could not download $Url`nCheck the internet connection (or ask IT whether github.com is blocked).`n" +
                "IT can also download that file and put it next to this setup file. Details: $($_.Exception.Message)")
        }
    }
    $hash = (Get-FileHash $zipPath -Algorithm SHA256).Hash.ToLower()
    if ($hash -ne $Sha256) {
        Remove-Item $dlDir -Recurse -Force -ErrorAction SilentlyContinue
        if ($zipPath -eq $localZip) { Stop-Setup "$ZipName in the setup folder is damaged or not the official file (checksum mismatch). Delete it and run setup again." }
        Stop-Setup "The download is damaged or not the official file (checksum mismatch). Run setup again."
    }
    Write-Host "  package verified (SHA-256 OK)"

    # 5. Unpack into a new folder next to the installed one. The installed version is not touched until step 8.
    Write-Step "Unpacking (about 240 MB, can take a minute)"
    if (Test-Path $StageDir) { Remove-Item $StageDir -Recurse -Force }
    try {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $StageDir)
    } catch {
        Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
        Stop-Setup "Could not unpack the package. Antivirus may be blocking it. Details: $($_.Exception.Message)"
    }
    $bundleVersion = $null
    try { $bundleVersion = (Get-Content (Join-Path $StageDir 'bundle-info.json') -Raw | ConvertFrom-Json).version } catch { }
    if ($bundleVersion -ne $Version -or -not (Test-Path (Join-Path $StageDir 'python\python.exe'))) {
        Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
        Stop-Setup "The package does not contain the expected files. Run setup again."
    }

    # 6. The balloon-text safety fix (see the top of this file).
    Write-Step "Applying the safety fix to the balloon tool"
    $why = Invoke-BalloonPatch (Join-Path $StageDir $PatchRel)
    if ($why) {
        Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
        Stop-Setup "The safety fix could not be applied ($why). Nothing was changed."
    }
    Write-Host "  done (file checked before and after, SHA-256 OK)"

    # 7. Check the new copy starts before it replaces anything.
    Write-Step "Checking the server starts"
    $t = Test-Server $StageDir
    if (-not $t.ok) {
        Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
        Stop-Setup ("The server does not start, so nothing was changed. Antivirus or company app rules may be blocking`n" +
            "python.exe inside %LOCALAPPDATA%\Programs. Ask IT to allow it, then run setup again.`nDetails:`n$($t.text)")
    }
    Write-Host "  $($t.text)"
    [ordered]@{ version = $Version; packageSha256 = $Sha256; patchedFileSha256 = $PatchedSha256; installed = (Get-Date -Format s) } |
        ConvertTo-Json | Set-Content -Path (Join-Path $StageDir $MarkerName) -Encoding ASCII

    # 8. Swap it in. The previous version is kept until the new one is in place.
    Write-Step "Installing to $InstallRoot"
    if (Test-Path $OldDir) { Remove-Item $OldDir -Recurse -Force }
    if (Test-Path $InstallRoot) {
        try { Rename-Item $InstallRoot (Split-Path $OldDir -Leaf) }
        catch {
            Remove-Item $StageDir -Recurse -Force -ErrorAction SilentlyContinue
            Stop-Setup "Could not replace the installed version. Close any File Explorer window showing $InstallRoot, then run setup again."
        }
    }
    try { Rename-Item $StageDir (Split-Path $InstallRoot -Leaf) }
    catch {
        if (Test-Path $OldDir) { Rename-Item $OldDir (Split-Path $InstallRoot -Leaf) -ErrorAction SilentlyContinue }
        Stop-Setup "Could not move the new version into place, so the previous one was kept. Run setup again. Details: $($_.Exception.Message)"
    }
    if (Test-Path $OldDir) { Remove-Item $OldDir -Recurse -Force -ErrorAction SilentlyContinue }
    Remove-Item $dlDir -Recurse -Force -ErrorAction SilentlyContinue
    Write-Host "  installed"
}

# 9. Add the server to every Claude Desktop config, keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $PyExe
    args    = @('-m', 'zwcad2d')
    env     = (Get-ServerEnv $InstallRoot)   # an ordered dictionary: written as a JSON object, keys in this order
}
foreach ($cfgPath in $targets) {
    $status = Set-ClaudeEntry $cfgPath $entry
    Write-Host "  wrote $cfgPath ($status)"
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open ZWCAD and open a drawing. For a first try, use a COPY of a real drawing.
  2. Open Claude Desktop. Settings -> Developer: '$EntryName' should show as running.
  3. Try: "Check the ZWCAD connection, then list the layers in this drawing."

Tips:
  - Claude asks before it uses a ZWCAD tool. Read what it wants to change before you click Allow.
  - Undo Claude's changes in ZWCAD with Ctrl+Z. Nothing is saved to the DWG until you (or Claude) save it.
  - Usage statistics are switched off for this installation (TELEMETRY=0).

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
