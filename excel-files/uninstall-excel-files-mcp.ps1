<#
  Removes what setup-excel-files-mcp.ps1 added: the 'excel-files' entry in Claude Desktop config(s)
  and the program folder %LOCALAPPDATA%\Programs\ExcelFilesMcp (uv, its private Python and the server).
  Leaves other MCP servers and your workbooks alone.
  Run as the same Windows user, in a normal (non-admin) PowerShell:
    powershell -ExecutionPolicy Bypass -File .\uninstall-excel-files-mcp.ps1
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Programs\ExcelFilesMcp')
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
        $_.Name -eq 'excel-files' -or
        (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'excel_files_mcp\.py')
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
    if (-not ((Test-Path (Join-Path $InstallDir 'excel_files_mcp.py')) -or (Test-Path (Join-Path $InstallDir 'uv\uv.exe')))) {
        Write-Warning "$InstallDir is not an Excel Files MCP install, so it was left alone."; exit 1
    }
    Get-Process -Name python, pythonw, uv -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and $_.Path.StartsWith($InstallDir, [StringComparison]::OrdinalIgnoreCase)
    } | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 500
    Remove-Item $InstallDir -Recurse -Force
    Write-Host "Removed $InstallDir"
}
Write-Host "Done. Your workbooks were not touched."
Write-Host "If the older Excel MCP was switched off by the setup, run its INSTALL-Excel-MCP.bat to turn it back on."
