<#
  AutoCAD MCP (U-C4N/Autocad-MCP, PyPI: autocad-mcp-pro) -> Claude Desktop
  Run this while LOGGED IN AS THE TARGET WINDOWS USER, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-autocad-mcp.ps1

  Optional: -AllowedPaths "D:\Projects,C:\Users\<user>\Documents\AutoCAD"
#>
param(
    [string]$AllowedPaths = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'AutoCAD'),
    [string]$PythonVersion = '3.12'
)

$ErrorActionPreference = 'Stop'
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }

# 0. Refuse to run elevated: elevated installs/configs can land in the wrong profile and COM won't match AutoCAD
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Write-Warning "This PowerShell is elevated. Re-run it in a normal (non-admin) window as the target user."; exit 1 }
Write-Host "Setting up for Windows user: $env:USERNAME ($env:USERPROFILE)"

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
    if (Get-ClaudeDesktop) { Write-Warning "Could not close Claude Desktop. Quit it from the system tray (right-click the icon -> Quit) and run this again."; exit 1 }
    Write-Host "Claude Desktop closed."
}

# 1. uv (per-user install into %USERPROFILE%\.local\bin)
Write-Step "Installing uv"
$uvBin = Join-Path $env:USERPROFILE '.local\bin'
$uv = Join-Path $uvBin 'uv.exe'
if (-not (Test-Path $uv)) {
    Invoke-RestMethod https://astral.sh/uv/install.ps1 | Invoke-Expression
}
if (-not (Test-Path $uv)) { throw "uv.exe not found at $uv after install." }
$env:Path = "$uvBin;$env:Path"
& $uv --version

# 2. Install the server as a uv tool (uv downloads its own Python if needed; no system Python required)
#    A server left running by an earlier install (killing Claude does not kill its child processes)
#    locks ...\uv\tools\autocad-mcp-pro\Scripts, and --force then fails with "Access is denied (os error 5)".
$toolDir = (& $uv tool dir 2>$null | Select-Object -First 1)
if (-not $toolDir) { $toolDir = Join-Path $env:APPDATA 'uv\tools' }
$toolEnv = Join-Path $toolDir.Trim() 'autocad-mcp-pro'
function Get-AutocadServer {
    Get-Process -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and ($_.Path -like "$toolEnv\*" -or $_.Path -like (Join-Path $uvBin 'autocad-mcp*.exe'))
    }
}
if (Get-AutocadServer) {
    Write-Host "Stopping an AutoCAD MCP server left running from an earlier install..."
    Get-AutocadServer | Stop-Process -Force -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 20 -and (Get-AutocadServer); $i++) { Start-Sleep -Milliseconds 500 }
}

Write-Step "Installing autocad-mcp-pro with COM/PDF/Office extras (Python $PythonVersion)"
& $uv tool install --force --python $PythonVersion "autocad-mcp-pro[com,pdf,office]"
if ($LASTEXITCODE -ne 0) {
    Write-Host "`nIf the error above says 'Access is denied', files of the old install are still in use." -ForegroundColor Yellow
    Write-Host "Restart Windows (or end 'autocad-mcp.exe' and 'python.exe' in Task Manager), then run this again." -ForegroundColor Yellow
    throw "uv tool install failed."
}
$serverExe = Join-Path $uvBin 'autocad-mcp.exe'
if (-not (Test-Path $serverExe)) { throw "Server exe not found at $serverExe" }
Write-Host "Server: $serverExe"

# 3. Allowed drawing folders
Write-Step "Creating allowed folders"
foreach ($p in ($AllowedPaths -split ',')) {
    $p = $p.Trim()
    if ($p -and -not (Test-Path $p)) { New-Item -ItemType Directory -Force -Path $p | Out-Null }
    Write-Host "  $p"
}

# 4. Find Claude Desktop config.
#    Newer Claude Desktop: %LOCALAPPDATA%\Claude-Data\<package>\claude_desktop_config.json (this is the live one).
#    Older versions: %APPDATA%\Claude\ or the MSIX LocalCache\Roaming\Claude\ folder.
Write-Step "Updating Claude Desktop config"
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
# Write to every location that exists, so whichever one this Claude version reads gets the entry.
$targets = @($candidates | Where-Object { Test-Path (Split-Path $_) })
if ($targets.Count -eq 0) { $targets = @($candidates[0]); New-Item -ItemType Directory -Force -Path (Split-Path $targets[0]) | Out-Null }

$entry = [pscustomobject]@{
    command = $serverExe
    args    = @()
    env     = [pscustomobject]@{
        AUTOCAD_MCP_BACKEND = 'com'
        ALLOWED_PATHS       = $AllowedPaths
        TOOL_PROFILE        = 'full'
        TOOL_PACKS          = 'all'
        DISCOVERY_MODE      = 'search'
    }
}

foreach ($cfgPath in $targets) {
    $cfg = $null
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        if ($raw.Trim()) { $cfg = $raw | ConvertFrom-Json }
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not $cfg.PSObject.Properties['mcpServers']) { $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) }
    $cfg.mcpServers | Add-Member -NotePropertyName autocad -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 20
    [IO.File]::WriteAllText($cfgPath, $json, (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    Write-Host "  wrote $cfgPath (existing servers kept, backup saved)"
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open AutoCAD (same user, not as admin).
  2. Open Claude Desktop.
  3. Settings -> Desktop app -> Extensions: 'autocad' should be listed as Running.
  4. Try: "Draw a 100x50 rectangle with a radius-20 circle at its centre."
If 'autocad' shows an error there, click 'View logs' next to it.

Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Extensions page.
"@
