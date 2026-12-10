<#
  Word MCP (GongRzhe/Office-Word-MCP-Server, PyPI: office-word-mcp-server) -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-word-mcp.ps1

  Safe to run again: it reinstalls the server and refreshes only its own config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$PackageVersion = '1.1.11',
    [string]$PythonVersion  = '3.12',
    [string]$WorkFolder     = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Claude-Word')
)

$ErrorActionPreference = 'Stop'
$EntryName = 'word-document-server'
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can install into, and configure, the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-Word-MCP.bat by double-clicking it normally." }
Write-Host "Setting up Word MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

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
# Write to every location whose folder exists, so whichever one this Claude version reads gets the entry.
$targets = @($candidates | Where-Object { Test-Path (Split-Path $_) })
if ($targets.Count -eq 0) {
    Stop-Setup ("Claude Desktop's settings folder was not found. Is Claude Desktop installed?`n" +
        "Open Claude Desktop once, sign in, quit it (system tray icon -> Quit), then run this setup again.")
}

$configs = @{}
foreach ($cfgPath in $targets) {
    $cfg = $null
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        if ($raw.Trim()) {
            try { $cfg = $raw | ConvertFrom-Json }
            catch {
                Stop-Setup ("This Claude config file is not valid JSON, so it was left unchanged:`n  $cfgPath`n" +
                    "Usually a missing comma or bracket from a manual edit. Fix it (or send it to the person who shared this setup), then run setup again.")
            }
        }
    }
    $configs[$cfgPath] = $cfg
    Write-Host "  found: $cfgPath"
}

# 2. uv (per-user install into %USERPROFILE%\.local\bin). uv also downloads its own Python, so no system Python is needed.
Write-Step "Installing uv"
$uvBin = Join-Path $env:USERPROFILE '.local\bin'
$uv = Join-Path $uvBin 'uv.exe'
if (-not (Test-Path $uv)) {
    try { Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression }
    catch { Stop-Setup "Could not download uv from astral.sh. Check the internet connection (or ask IT whether astral.sh / github.com are blocked). Details: $($_.Exception.Message)" }
}
if (-not (Test-Path $uv)) { Stop-Setup "uv.exe not found at $uv after install." }
$env:Path = "$uvBin;$env:Path"
& $uv --version

# 3. Install the server and ALL its requirements now (python-docx, fastmcp, docx2pdf, pywin32, ...),
#    so nothing has to be downloaded when Claude starts it.
Write-Step "Installing office-word-mcp-server $PackageVersion and its requirements (Python $PythonVersion)"
& $uv tool install --force --python $PythonVersion "office-word-mcp-server==$PackageVersion"
if ($LASTEXITCODE -ne 0) { Stop-Setup "Installing office-word-mcp-server failed (see the messages above). If it mentions 'Access is denied', restart the PC and run setup again." }
$serverExe = Join-Path $uvBin 'word_mcp_server.exe'
if (-not (Test-Path $serverExe)) { Stop-Setup "Server program not found at $serverExe" }
Write-Host "Server: $serverExe"

# 4. Check the installed server actually loads (catches broken installs now, not later inside Claude).
Write-Step "Checking the server loads"
$toolPy = Join-Path (& $uv tool dir) 'office-word-mcp-server\Scripts\python.exe'
& $toolPy -I -c "import docx, docx2pdf, win32com.client, word_document_server.main; print('  server and requirements load OK')"
if ($LASTEXITCODE -ne 0) { Stop-Setup "The server was installed but does not load (see the messages above)." }

# 5. Working folder for Word documents
Write-Step "Creating working folder"
if (-not (Test-Path $WorkFolder)) { New-Item -ItemType Directory -Force -Path $WorkFolder | Out-Null }
Write-Host "  $WorkFolder"

# 6. Add the server to the Claude Desktop config(s), keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $serverExe
    args    = @()
}
foreach ($cfgPath in $targets) {
    $cfg = $configs[$cfgPath]
    if (Test-Path $cfgPath) {
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
    } else {
        New-Item -ItemType Directory -Force -Path (Split-Path $cfgPath) | Out-Null
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) {
        $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    # Remove any older Word MCP entry under a different name (e.g. added by hand or by Smithery), so it is not loaded twice.
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'office-word-mcp-server|Office-Word-MCP-Server|word_mcp_server') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older Word MCP entry '$($p.Name)'"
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
  1. Open Claude Desktop.
  2. Settings -> Developer (or Extensions): '$EntryName' should be listed as running.
  3. Try: "Create a Word document at $WorkFolder\test.docx with a heading 'Hello' and a 2x2 table."

Tips:
  - Give Claude full file paths, e.g. $WorkFolder\report.docx
  - Close a document in Word before asking Claude to edit it.
  - Converting to PDF needs Microsoft Word installed and can take about a minute.

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
