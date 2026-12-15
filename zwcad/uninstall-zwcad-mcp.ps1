<#
  Removes what setup-zwcad-mcp.ps1 added:
    - the "zwcad" entry in every Claude Desktop config (with a backup)
    - the server: %LOCALAPPDATA%\Programs\ZWCAD-MCP (and any half-finished .new/.old copy from an interrupted setup)
  Leaves ZWCAD, your drawings and your other MCP servers alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with Claude Desktop closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-zwcad-mcp.ps1
#>
$ErrorActionPreference = 'Stop'

$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\ZWCAD-MCP'

$running = Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
    $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
}
if ($running) { Write-Warning "Quit Claude Desktop first (system tray icon -> Quit), then run this again."; exit 1 }
$busy = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
    try { $_.Path -and $_.Path.StartsWith($InstallRoot, [StringComparison]::OrdinalIgnoreCase) } catch { $false }
})
if ($busy.Count) { Write-Warning "The ZWCAD MCP server is still running, probably in Claude Code or another AI app. Close those apps, then run this again."; exit 1 }

# 1. Remove the entry from every Claude Desktop config: the "zwcad" entry, and any entry that runs the server
#    from the install folder above.
$installPattern = [regex]::Escape(($InstallRoot | ConvertTo-Json).Trim('"'))   # the path as it appears inside JSON text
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
        $_.Name -eq 'zwcad' -or (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match $installPattern)
    } | ForEach-Object { $_.Name })
    if ($names.Count) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $names) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed '$($names -join ', ')' from $p"
    }
}

# 2. Remove the server, and anything an interrupted setup left behind.
$removedAny = $false
foreach ($dir in $InstallRoot, "$InstallRoot.new", "$InstallRoot.old", (Join-Path $env:TEMP 'zwcad-mcp-setup')) {
    if (Test-Path $dir) { Remove-Item $dir -Recurse -Force; Write-Host "Removed $dir"; $removedAny = $true }
}
if (-not $removedAny) { Write-Host "The ZWCAD MCP server was not found (already removed)." }
Write-Host "Done. ZWCAD, your drawings and your other MCP connections were not touched."
