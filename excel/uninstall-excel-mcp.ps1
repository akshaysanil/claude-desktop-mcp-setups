<#
  Removes what setup-excel-mcp.ps1 added: the Excel MCP entry in Claude Desktop config(s)
  and the program folder %LOCALAPPDATA%\Programs\ExcelMcp. Leaves other MCP servers and your workbooks alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with Claude Desktop closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-excel-mcp.ps1
#>
$ErrorActionPreference = 'Stop'

$running = Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
    $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
}
if ($running) { Write-Warning "Quit Claude Desktop first (system tray icon -> Quit), then run this again."; exit 1 }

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
        $_.Name -eq 'excel-mcp' -or
        (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'mcp-excel\.exe|sbroenne')
    } | ForEach-Object { $_.Name })
    if ($names.Count) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $names) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed '$($names -join ', ')' from $p"
    }
}

Get-Process -Name mcp-excel -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500
$dir = Join-Path $env:LOCALAPPDATA 'Programs\ExcelMcp'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force; Write-Host "Removed $dir" }
Write-Host "Done. Your workbooks in Documents\Claude-Excel were not touched."
