<#
  Removes what setup-staad-mcp.ps1 added: the downloaded files in C:\Tools\STAAD-MCP.
  The Claude Desktop extension itself is removed in Claude: Settings -> Extensions -> OpenSTAAD MCP Server -> Uninstall.
  Leaves STAAD.Pro, your models and your other MCP servers alone.
  Run as the same Windows user, normal (non-admin) PowerShell:
    powershell -ExecutionPolicy Bypass -File .\uninstall-staad-mcp.ps1
#>
param([string]$ToolsDir = 'C:\Tools\STAAD-MCP')
$ErrorActionPreference = 'Stop'

if (Test-Path $ToolsDir) { Remove-Item $ToolsDir -Recurse -Force; Write-Host "Removed $ToolsDir" }
else { Write-Host "$ToolsDir was not found (already removed)." }

Write-Host @"

Last step, in Claude Desktop:
  Settings -> Extensions -> OpenSTAAD MCP Server -> Uninstall

Done. STAAD.Pro, your models and your other MCP connections were not touched.
"@
