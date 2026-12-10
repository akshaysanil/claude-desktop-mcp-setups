<#
  Removes what setup-3dsmax-mcp.ps1 added: the 3ds Max MCP entry in Claude Desktop config(s),
  then starts the official 3dsmax-mcp uninstaller (removes C:\Program Files\3dsmax-mcp and the 3ds Max plugin).
  Leaves other MCP servers and your scenes alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with Claude Desktop and 3ds Max closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-3dsmax-mcp.ps1
#>
$ErrorActionPreference = 'Stop'

$running = Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
    $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
}
if ($running) { Write-Warning "Quit Claude Desktop first (system tray icon -> Quit), then run this again."; exit 1 }
if (Get-Process -Name 3dsmax -ErrorAction SilentlyContinue) { Write-Warning "Save your scene and close 3ds Max first, then run this again."; exit 1 }

# 1. Remove the entry from every Claude Desktop config.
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
        $_.Name -eq '3dsmax-mcp' -or
        (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'maxmcp|3dsmax-mcp|3dsmax_mcp')
    } | ForEach-Object { $_.Name })
    if ($names.Count) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $names) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed '$($names -join ', ')' from $p"
    }
}

# 2. Start the official uninstaller (Windows asks for permission).
$roots = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
         'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall',
         'HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall'
$app = foreach ($r in $roots) {
    Get-ChildItem $r -ErrorAction SilentlyContinue | ForEach-Object {
        $q = Get-ItemProperty $_.PSPath -ErrorAction SilentlyContinue
        if ($q.DisplayName -like '3dsmax-mcp*') { $q }
    }
}
$app = @($app) | Select-Object -First 1
if ($app -and $app.UninstallString) {
    $exe = ($app.UninstallString -replace '^"([^"]+)".*$', '$1')
    Write-Host "Starting the 3dsmax-mcp uninstaller. Click Yes if Windows asks for permission."
    Start-Process -FilePath $exe -Wait
} else {
    Write-Host "3dsmax-mcp is not listed in Installed apps (already removed)."
}
Write-Host "Done. Your 3ds Max scenes were not touched."
