<#
  Removes what setup-word-mcp.ps1 added: the Word MCP entry in Claude Desktop config(s), the program folder
  %LOCALAPPDATA%\Programs\WordMcp (uv, its private Python and the server), and the office-word-mcp-server
  uv tool that the earlier version of the setup installed. Leaves other MCP servers and your documents alone.
  Run as the same Windows user, in a normal (non-admin) PowerShell:
    powershell -ExecutionPolicy Bypass -File .\uninstall-word-mcp.ps1
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Programs\WordMcp')
)
$ErrorActionPreference = 'Stop'

# Claude Desktop must be closed, or it can write the old config back when it quits.
function Get-ClaudeDesktop {
    Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
    }
}
if (Get-ClaudeDesktop) {
    Write-Host "Claude Desktop is open. It has to be closed first." -ForegroundColor Yellow
    Read-Host "Save anything you're typing in Claude, then press Enter to close it"
    Get-ClaudeDesktop | Stop-Process -Force -ErrorAction SilentlyContinue
    for ($i = 0; $i -lt 20 -and (Get-ClaudeDesktop); $i++) { Start-Sleep -Milliseconds 500 }
    if (Get-ClaudeDesktop) { Write-Warning "Could not close Claude Desktop. Quit it from the system tray (right-click the Claude icon -> Quit) and run this again."; exit 1 }
}

$cands = @()
$dataRoot = Join-Path $env:LOCALAPPDATA 'Claude-Data'
if (Test-Path $dataRoot) { Get-ChildItem $dataRoot -Directory | ForEach-Object { $cands += Join-Path $_.FullName 'claude_desktop_config.json' } }
$cands += Join-Path $env:APPDATA 'Claude\claude_desktop_config.json'
Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter '*Claude_*' -ErrorAction SilentlyContinue | ForEach-Object {
    $cands += Join-Path $_.FullName 'LocalCache\Roaming\Claude\claude_desktop_config.json'
}
foreach ($p in $cands) {
    if (-not (Test-Path $p)) { continue }
    $raw = [IO.File]::ReadAllText($p)
    if (-not $raw.Trim()) { continue }
    try { $cfg = $raw | ConvertFrom-Json } catch { Write-Warning "Skipped (not valid JSON): $p"; continue }
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) { continue }
    $names = @($cfg.mcpServers.PSObject.Properties | Where-Object {
        $_.Name -eq 'word-document-server' -or
        (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'office-word-mcp-server|Office-Word-MCP-Server|word_mcp_server|word_live_mcp\.py')
    } | ForEach-Object { $_.Name })
    if ($names.Count) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $names) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed '$($names -join ', ')' from $p"
    }
}

if (Test-Path $InstallDir) {
    # Only ever delete a folder the setup made (guards against a mistyped -InstallDir).
    if (-not ((Test-Path (Join-Path $InstallDir 'word_live_mcp.py')) -or (Test-Path (Join-Path $InstallDir 'uv\uv.exe')))) {
        Write-Warning "$InstallDir is not a Word MCP install, so it was left alone."; exit 1
    }
    Get-Process -Name python, pythonw, uv -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and $_.Path.StartsWith($InstallDir, [StringComparison]::OrdinalIgnoreCase)
    } | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 500
    Remove-Item $InstallDir -Recurse -Force
    Write-Host "Removed $InstallDir"
}

# The earlier version of the setup installed the server as a uv tool.
$oldUv = Join-Path $env:USERPROFILE '.local\bin\uv.exe'
if ((Test-Path $oldUv) -and (Test-Path (Join-Path $env:USERPROFILE '.local\bin\word_mcp_server.exe'))) {
    Get-Process -Name word_mcp_server -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    # uv reports on stderr; with 'Stop', Windows PowerShell 5.1 would treat that as a failure.
    & { $ErrorActionPreference = 'Continue'; & $oldUv tool uninstall office-word-mcp-server 2>&1 | ForEach-Object { Write-Host "$_" } }
}
Write-Host "Done. Your documents (including Documents\Claude-Word) were not touched."
