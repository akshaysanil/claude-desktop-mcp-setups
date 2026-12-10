<#
  Excel MCP (sbroenne/mcp-server-excel, "ExcelMcp") -> Claude Desktop
  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-excel-mcp.ps1

  Safe to run again: it reinstalls the server and refreshes only its own config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$Version    = '2.6.13',
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Programs\ExcelMcp'),
    [string]$WorkFolder = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Claude-Excel')
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes big downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$EntryName = 'excel-mcp'
# SHA-256 of the official release zips (from the release's SHA256SUMS file). Update together with $Version.
$Hashes = @{
    'ExcelMcp-MCP-Server-2.6.13-windows.zip'       = '809f92e2cbe8e114a123c5beaa8cd454d06aa064f028ee3c953298afeeb2874c'
    'ExcelMcp-MCP-Server-2.6.13-windows-arm64.zip' = 'c692c12c081d70dc4867f60feff33c58c42ba1b1bf562bc09a362dc403c16348'
}
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can install into, and configure, the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-Excel-MCP.bat by double-clicking it normally." }
Write-Host "Setting up Excel MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0a. Desktop Excel must be installed (the server drives the real Excel app).
$excelKey = [Microsoft.Win32.Registry]::ClassesRoot.OpenSubKey('Excel.Application\CLSID')
if (-not $excelKey) {
    Write-Host "`nWARNING: Desktop Excel was not found on this PC. The server needs Excel 2016 or later (Microsoft 365 is fine)." -ForegroundColor Yellow
    Write-Host "Setup will continue, but Claude won't be able to use Excel until it is installed." -ForegroundColor Yellow
}

# 0b. Smart App Control (Windows 11) blocks unsigned programs such as mcp-excel.exe. Warn early; step 5 confirms.
$sac = $null
try { $sac = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -Name VerifiedAndReputablePolicyState -ErrorAction Stop).VerifiedAndReputablePolicyState } catch {}
if ($sac -eq 1) {
    Write-Host "`nNOTE: Smart App Control is ON. It may block the Excel MCP program. Setup will test for this." -ForegroundColor Yellow
}

# 0c. Claude Desktop must be closed, or it can overwrite the config when it quits.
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
    if (Get-ClaudeDesktop) { Stop-Setup "Could not close Claude Desktop. Quit it from the system tray (right-click the Claude icon -> Quit) and run this again." }
    Write-Host "Claude Desktop closed."
}

# 1. Find every Claude Desktop config location, and check they are readable BEFORE installing anything.
#    Newer Claude Desktop: %LOCALAPPDATA%\Claude-Data\<package>\claude_desktop_config.json (the live one).
#    Older versions: %APPDATA%\Claude\ or the MSIX LocalCache\Roaming\Claude\ folder.
Write-Step "Checking Claude Desktop config"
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
# Write to every location whose folder exists, so whichever one this Claude version reads gets the entry.
$targets = @($candidates | Where-Object { Test-Path (Split-Path $_) })
if ($targets.Count -eq 0) {
    Stop-Setup ("Claude Desktop's settings folder was not found. Is Claude Desktop installed?`n" +
        "Open Claude Desktop once, sign in, quit it (system tray icon -> Quit), then run this setup again.")
}

$configs = @{}
foreach ($cfgPath in $targets) {
    $cfg = $null
    if (Test-Path $cfgPath) {
        $raw = [IO.File]::ReadAllText($cfgPath)
        if ($raw.Trim()) {
            try { $cfg = $raw | ConvertFrom-Json }
            catch {
                Stop-Setup ("This Claude config file is not valid JSON, so it was left unchanged:`n  $cfgPath`n" +
                    "Usually a missing comma or bracket from a manual edit. Fix it (or send it to the person who shared this setup), then run setup again.")
            }
        }
    }
    $configs[$cfgPath] = $cfg
    Write-Host "  found: $cfgPath"
}

# 2. Download the official release zip for this PC's CPU and check its SHA-256.
$arch = $env:PROCESSOR_ARCHITECTURE
if ($env:PROCESSOR_ARCHITEW6432) { $arch = $env:PROCESSOR_ARCHITEW6432 }
if ($arch -eq 'ARM64') { $zipName = "ExcelMcp-MCP-Server-$Version-windows-arm64.zip" } else { $zipName = "ExcelMcp-MCP-Server-$Version-windows.zip" }
$url = "https://github.com/sbroenne/mcp-server-excel/releases/download/v$Version/$zipName"
Write-Step "Downloading Excel MCP $Version ($zipName, about 65 MB)"
$tmp = Join-Path $env:TEMP "excelmcp-setup-$PID"
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
$zipPath = Join-Path $tmp $zipName
try { Invoke-WebRequest -Uri $url -OutFile $zipPath -UseBasicParsing }
catch { Stop-Setup "Could not download $url`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
$hash = (Get-FileHash $zipPath -Algorithm SHA256).Hash.ToLower()
if (-not $Hashes.ContainsKey($zipName)) { Stop-Setup "No known checksum for $zipName. This setup is pinned to version 2.6.13." }
if ($hash -ne $Hashes[$zipName]) { Stop-Setup "The download is damaged or not the official file (checksum mismatch). Run setup again." }
Write-Host "  download verified (SHA-256 OK)"

# 3. Install into the user's own Programs folder (no admin rights needed).
Write-Step "Installing to $InstallDir"
# A stale server from an earlier install would lock mcp-excel.exe.
Get-Process -Name mcp-excel -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Milliseconds 500
$extract = Join-Path $tmp 'x'
Expand-Archive -Path $zipPath -DestinationPath $extract -Force
if (-not (Test-Path (Join-Path $extract 'mcp-excel.exe'))) { Stop-Setup "mcp-excel.exe was not in the downloaded zip." }
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
try { Copy-Item (Join-Path $extract '*') $InstallDir -Recurse -Force }
catch { Stop-Setup "Could not copy files into $InstallDir (is mcp-excel.exe still running? Restart the PC and run setup again). Details: $($_.Exception.Message)" }
Get-ChildItem $InstallDir -Recurse -File | Unblock-File
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
$serverExe = Join-Path $InstallDir 'mcp-excel.exe'
Write-Host "  Server: $serverExe"

# 4. Working folder for workbooks
Write-Step "Creating working folder"
if (-not (Test-Path $WorkFolder)) { New-Item -ItemType Directory -Force -Path $WorkFolder | Out-Null }
Write-Host "  $WorkFolder"

# 5. Start the server once and do an MCP handshake, the same way Claude will.
#    Catches Smart App Control / antivirus blocks now instead of as "spawn UNKNOWN" inside Claude.
Write-Step "Checking the server starts"
$psi = New-Object Diagnostics.ProcessStartInfo
$psi.FileName = $serverExe
$psi.UseShellExecute = $false
$psi.RedirectStandardInput = $true
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.CreateNoWindow = $true
$proc = $null
try { $proc = [Diagnostics.Process]::Start($psi) }
catch {
    Stop-Setup ("Windows blocked mcp-excel.exe from starting: $($_.Exception.Message)`n" +
        "This is usually Smart App Control or antivirus. Smart App Control can only be turned off in`n" +
        "Windows Security -> App & browser control -> Smart App Control (it cannot be turned back on without resetting Windows),`n" +
        "so that decision is up to the PC's owner. Antivirus: allow $serverExe.")
}
$init = '{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"setup-check","version":"1"}}}'
$ok = $false
try {
    $proc.StandardInput.WriteLine($init)
    $proc.StandardInput.Flush()
    $line = $proc.StandardOutput.ReadLineAsync()
    if ($line.Wait(60000) -and $line.Result -match '"result"') { $ok = $true }
} catch {}
if (-not $proc.HasExited) { & taskkill /PID $proc.Id /T /F 2>&1 | Out-Null }
if (-not $ok) {
    $err = ''
    try { $err = $proc.StandardError.ReadToEnd() } catch {}
    Stop-Setup ("mcp-excel.exe started but did not answer correctly.`n$err`n" +
        "If Smart App Control or antivirus is active, it may have stopped the program.")
}
Write-Host "  server answers OK"

# 6. Add the server to the Claude Desktop config(s), keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $serverExe
    args    = @()
}
foreach ($cfgPath in $targets) {
    $cfg = $configs[$cfgPath]
    if (Test-Path $cfgPath) {
        Copy-Item $cfgPath "$cfgPath.bak-$(Get-Date -Format yyyyMMdd-HHmmss)"
    } else {
        New-Item -ItemType Directory -Force -Path (Split-Path $cfgPath) | Out-Null
    }
    if (-not $cfg) { $cfg = [pscustomobject]@{} }
    if (-not $cfg.PSObject.Properties['mcpServers'] -or -not $cfg.mcpServers) {
        $cfg | Add-Member -NotePropertyName mcpServers -NotePropertyValue ([pscustomobject]@{}) -Force
    }
    # Remove any older ExcelMcp entry under a different name (e.g. the manual C:\Tools\ExcelMcp setup), so it is not loaded twice.
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'mcp-excel\.exe|sbroenne') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older Excel MCP entry '$($p.Name)'"
        }
    }
    $others = @($cfg.mcpServers.PSObject.Properties | Where-Object { $_.Name -ne $EntryName } | ForEach-Object { $_.Name })
    $cfg.mcpServers | Add-Member -NotePropertyName $EntryName -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 50
    [IO.File]::WriteAllText($cfgPath, $json, (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    if ($others.Count) { $kept = "other MCP servers kept: $($others -join ', ')" } else { $kept = 'first MCP server in this config' }
    Write-Host "  wrote $cfgPath ($kept)"
}

# 7. Warn if the Excel MCP was also installed as a Claude Desktop extension (.mcpb), which would give Claude two copies.
$extRoots = @((Join-Path $env:APPDATA 'Claude\Claude Extensions'))
if (Test-Path $dataRoot) { Get-ChildItem $dataRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object { $extRoots += Join-Path $_.FullName 'Claude Extensions' } }
$dupes = @($extRoots | Where-Object { Test-Path $_ } | ForEach-Object { Get-ChildItem $_ -Directory -ErrorAction SilentlyContinue } | Where-Object { $_.Name -match 'excel' })
if ($dupes.Count) {
    Write-Host "`nNOTE: an Excel extension is also installed in Claude Desktop ($($dupes[0].Name))." -ForegroundColor Yellow
    Write-Host "To avoid two copies, open Claude -> Settings -> Extensions and disable or remove it." -ForegroundColor Yellow
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open Claude Desktop.
  2. Settings -> Developer (or Extensions): '$EntryName' should be listed as running.
  3. Try: "Open <full path of a real .xlsx> and list its worksheet names. Do not change or save the workbook."

Tips:
  - Give Claude full file paths, e.g. $WorkFolder\budget.xlsx
  - Claude works through the real Excel app, so Excel windows may open while it works.
  - Save and close a workbook in Excel yourself before asking Claude to change it,
    unless you ask Claude to work in the workbook that is already open.

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
