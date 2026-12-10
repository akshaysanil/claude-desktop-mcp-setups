<#
  Removes what setup-sketchup-mcp.ps1 added:
    - the SU MCP Bridge files from every SketchUp Plugins folder (su_mcp.rb + su_mcp\)
    - the downloaded files in C:\Tools\SketchUp-MCP
  The Claude Desktop extension itself is removed in Claude: Settings -> Extensions -> SketchUp MCP -> Uninstall.
  Leaves other MCP servers, other SketchUp extensions and your models alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with SketchUp closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-sketchup-mcp.ps1
#>
param([string]$ToolsDir = 'C:\Tools\SketchUp-MCP')
$ErrorActionPreference = 'Stop'

if (Get-Process -Name SketchUp -ErrorAction SilentlyContinue) { Write-Warning "Save your model and close SketchUp first, then run this again."; exit 1 }

# 1. Remove the bridge from every SketchUp version's Plugins folder.
$found = $false
Get-ChildItem (Join-Path $env:APPDATA 'SketchUp') -Directory -Filter 'SketchUp 20*' -ErrorAction SilentlyContinue | ForEach-Object {
    $plugins = Join-Path $_.FullName 'SketchUp\Plugins'
    $rb  = Join-Path $plugins 'su_mcp.rb'
    $dir = Join-Path $plugins 'su_mcp'
    if ((Test-Path $rb) -or (Test-Path $dir)) {
        Remove-Item $rb -Force -ErrorAction SilentlyContinue
        Remove-Item $dir -Recurse -Force -ErrorAction SilentlyContinue
        Write-Host "Removed SU MCP Bridge from $($_.Name)"
        $found = $true
    }
}
if (-not $found) { Write-Host "SU MCP Bridge was not found in any SketchUp Plugins folder (already removed)." }

# 2. Remove the downloaded files.
if (Test-Path $ToolsDir) { Remove-Item $ToolsDir -Recurse -Force; Write-Host "Removed $ToolsDir" }

Write-Host @"

Last step, in Claude Desktop:
  Settings -> Extensions -> SketchUp MCP -> Uninstall

Done. Your SketchUp models and your other MCP connections were not touched.
"@
