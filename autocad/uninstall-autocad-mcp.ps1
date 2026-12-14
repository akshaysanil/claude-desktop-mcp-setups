<#
  Removes what setup-autocad-mcp.ps1 added: the 'autocad' entry in Claude Desktop config(s)
  and the autocad-mcp-pro uv tool. Leaves uv, Python, other MCP servers and drawings alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with Claude Desktop closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-autocad-mcp.ps1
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
    $cfg = $raw | ConvertFrom-Json
    if ($cfg.PSObject.Properties['mcpServers'] -and $cfg.mcpServers.PSObject.Properties['autocad']) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        $cfg.mcpServers.PSObject.Properties.Remove('autocad')
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 20), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed 'autocad' from $p"
    }
}

$uv = Join-Path $env:USERPROFILE '.local\bin\uv.exe'
if (Test-Path $uv) {
    # Stop a server left running (it locks its folder and the uninstall fails with "Access is denied")
    $toolDir = (& $uv tool dir 2>$null | Select-Object -First 1)
    if (-not $toolDir) { $toolDir = Join-Path $env:APPDATA 'uv\tools' }
    $toolEnv = Join-Path $toolDir.Trim() 'autocad-mcp-pro'
    $exe = Join-Path $env:USERPROFILE '.local\bin\autocad-mcp*.exe'
    Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.Path -and ($_.Path -like "$toolEnv\*" -or $_.Path -like $exe) } |
        Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 1
    & $uv tool uninstall autocad-mcp-pro
}
Write-Host "Done."
