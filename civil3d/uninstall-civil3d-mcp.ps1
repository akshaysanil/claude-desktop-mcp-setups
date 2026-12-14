<#
  Removes what setup-civil3d-mcp.ps1 added:
    - the "horizun-civil3d" entry in every Claude Desktop config (with a backup)
    - the plugin folder from Civil 3D's trusted locations (only the entries that point into it)
    - the Civil 3D plugin: %APPDATA%\Autodesk\ApplicationPlugins\Horizun.Civil3D.bundle
    - the server: %LOCALAPPDATA%\Programs\Horizun\Civil3D-MCP (including the installer's own backups)
  Keeps the Horizun settings and logs in %USERPROFILE%\.horizun\civil3d unless you add -RemoveData.
  Leaves other MCP servers, other Civil 3D plugins and your drawings alone.
  Run as the same Windows user, normal (non-admin) PowerShell, with Claude Desktop and Civil 3D closed:
    powershell -ExecutionPolicy Bypass -File .\uninstall-civil3d-mcp.ps1
#>
param([switch]$RemoveData)
$ErrorActionPreference = 'Stop'

$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\Horizun\Civil3D-MCP'
$ServerDir   = Join-Path $InstallRoot 'server'
$BundleDir   = Join-Path $env:APPDATA 'Autodesk\ApplicationPlugins\Horizun.Civil3D.bundle'
$DataDir     = Join-Path $env:USERPROFILE '.horizun\civil3d'

$running = Get-Process -Name claude -ErrorAction SilentlyContinue | Where-Object {
    $_.Path -and ($_.Path -match '\\WindowsApps\\[^\\]*Claude_' -or $_.Path -match '\\AnthropicClaude\\' -or $_.Path -match '\\Programs\\Claude\\')
}
if ($running) { Write-Warning "Quit Claude Desktop first (system tray icon -> Quit), then run this again."; exit 1 }
if (Get-Process -Name acad -ErrorAction SilentlyContinue) { Write-Warning "Save your drawings and close Civil 3D first, then run this again."; exit 1 }
$serverPrefix = $ServerDir.TrimEnd('\') + '\'
$busy = @(Get-Process -ErrorAction SilentlyContinue | Where-Object {
    try { $_.Path -and $_.Path.StartsWith($serverPrefix, [StringComparison]::OrdinalIgnoreCase) } catch { $false }
})
if ($busy.Count) { Write-Warning "The Civil 3D MCP server is still running, probably in Claude Code or another AI app. Close those apps, then run this again."; exit 1 }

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
        $_.Name -eq 'horizun-civil3d' -or
        (($_.Value | ConvertTo-Json -Depth 5 -Compress) -match 'horizun-civil3d-mcp')
    } | ForEach-Object { $_.Name })
    if ($names.Count) {
        Copy-Item $p "$p.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
        foreach ($n in $names) { $cfg.mcpServers.PSObject.Properties.Remove($n) }
        [IO.File]::WriteAllText($p, ($cfg | ConvertTo-Json -Depth 50), (New-Object Text.UTF8Encoding($false)))
        Write-Host "Removed '$($names -join ', ')' from $p"
    }
}

# 2. Take the plugin folder out of Civil 3D's trusted locations (TRUSTEDPATHS in each Civil 3D profile).
#    Only entries that point inside Horizun.Civil3D.bundle are removed; everything else is kept as it was.
$bundlePrefix = $BundleDir.TrimEnd('\') + '\'
$hkcu = [Microsoft.Win32.Registry]::CurrentUser
foreach ($series in 'R24.3', 'R25.0', 'R25.1', 'R26.0') {
    $seriesPath = "Software\Autodesk\AutoCAD\$series"
    $seriesKey = $hkcu.OpenSubKey($seriesPath)
    if ($null -eq $seriesKey) { continue }
    $products = @($seriesKey.GetSubKeyNames() | Where-Object { $_ -like 'ACAD-*' })
    $seriesKey.Dispose()
    foreach ($product in $products) {
        $profilesKey = $hkcu.OpenSubKey("$seriesPath\$product\Profiles")
        if ($null -eq $profilesKey) { continue }
        $profileNames = @($profilesKey.GetSubKeyNames())
        $profilesKey.Dispose()
        foreach ($prof in $profileNames) {
            $varPath = "$seriesPath\$product\Profiles\$prof\Variables"
            $key = $hkcu.OpenSubKey($varPath, $true)
            if ($null -eq $key) { continue }
            try {
                if (@($key.GetValueNames()) -notcontains 'TRUSTEDPATHS') { continue }
                $kind  = $key.GetValueKind('TRUSTEDPATHS')
                $value = [string]$key.GetValue('TRUSTEDPATHS', '', [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)
                $kept = @(); $removed = @()
                foreach ($entry in ($value -split ';')) {
                    if (-not $entry.Trim()) { continue }
                    $full = [Environment]::ExpandEnvironmentVariables($entry.Trim().Trim('"')).Replace('/', '\').TrimEnd('\') + '\'
                    if ($full.StartsWith($bundlePrefix, [StringComparison]::OrdinalIgnoreCase)) { $removed += $entry } else { $kept += $entry }
                }
                if ($removed.Count) {
                    $key.SetValue('TRUSTEDPATHS', ($kept -join ';'), $kind)
                    Write-Host "Removed the plugin folder from Civil 3D trusted locations ($series, profile $prof)"
                }
            } finally { $key.Dispose() }
        }
    }
}

# 3. Remove the plugin and the server.
if (Test-Path $BundleDir) { Remove-Item $BundleDir -Recurse -Force; Write-Host "Removed $BundleDir" }
else { Write-Host "The Civil 3D plugin was not found (already removed)." }
if (Test-Path $InstallRoot) { Remove-Item $InstallRoot -Recurse -Force; Write-Host "Removed $InstallRoot" }
else { Write-Host "The Civil 3D MCP server was not found (already removed)." }
$parent = Split-Path $InstallRoot   # ...\Programs\Horizun, shared with other Horizun products: remove only if empty
if ((Test-Path $parent) -and -not (Get-ChildItem $parent -Force)) { Remove-Item $parent -Force }

# 4. Settings and logs: kept unless asked.
if (Test-Path $DataDir) {
    if ($RemoveData) {
        Remove-Item $DataDir -Recurse -Force
        Write-Host "Removed $DataDir"
        $horizunHome = Split-Path $DataDir   # %USERPROFILE%\.horizun, shared with other Horizun products
        if ((Test-Path $horizunHome) -and -not (Get-ChildItem $horizunHome -Force)) { Remove-Item $horizunHome -Force }
    } else {
        Write-Host "Kept the Horizun settings and logs in $DataDir (run with -RemoveData to delete them)."
    }
}
Write-Host "Done. Your Civil 3D drawings and your other MCP connections were not touched."
