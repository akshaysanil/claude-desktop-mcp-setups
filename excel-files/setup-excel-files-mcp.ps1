<#
  Excel Files MCP (haris-musa/excel-mcp-server 2.5.4) -> Claude Desktop
  Claude reads and edits Excel files (.xlsx, .xlsm) directly, without opening the Excel app,
  and finds workbooks and folders by name anywhere on the PC's local drives. While a workbook
  is open in Excel, Claude edits it live in that Excel window, so the user watches the changes.

  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-excel-files-mcp.ps1

  Safe to run again: it reinstalls the server and refreshes only its own config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
  The older Excel MCP (ExcelMcp, which drives the Excel app) is switched off in Claude's config,
  because two Excel servers confuse Claude. Pass -KeepOldExcelMcp to leave it on.
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Programs\ExcelFilesMcp'),
    [switch]$KeepOldExcelMcp
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$EntryName       = 'excel-files'
$FoldersVariable = 'EXCEL_FILES_MCP_FOLDERS'
# uv installs Python and the server. Pinned, with the SHA-256 from the release's .sha256 file.
# The x64 build is used on ARM PCs too (Windows 11 runs it under emulation): one server
# dependency (cryptography) has no Windows-on-ARM wheel.
$UvVersion = '0.13.15'
$UvZip     = 'uv-x86_64-pc-windows-msvc.zip'
$UvSha256  = 'acd56d3aa1f34368c52f7f5d3230abdf3e17f43247c396c0096821f5219b5c6c'
$Python    = 'cpython-3.12-windows-x86_64-none'
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can install into, and configure, the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-Excel-Files-MCP.bat by double-clicking it normally." }
Write-Host "Setting up Excel Files MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0a. The files this setup installs must sit next to it (the ZIP must be extracted, not opened).
$requirements = Join-Path $PSScriptRoot 'requirements.txt'
$launcherFile = Join-Path $PSScriptRoot 'excel_files_mcp.py'
foreach ($f in @($requirements, $launcherFile)) {
    if (-not (Test-Path $f)) { Stop-Setup "$(Split-Path $f -Leaf) was not found next to this script. Extract the whole ZIP to a folder first, then run setup again." }
}

# 0b. Smart App Control (Windows 11) can block unsigned programs such as python.exe. Warn early; step 6 confirms.
$sac = $null
try { $sac = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -Name VerifiedAndReputablePolicyState -ErrorAction Stop).VerifiedAndReputablePolicyState } catch {}
if ($sac -eq 1) {
    Write-Host "`nNOTE: Smart App Control is ON. It may block the Python program the server runs on. Setup will test for this." -ForegroundColor Yellow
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

# 2. Download uv and check its SHA-256 (before touching an earlier install).
Write-Step "Downloading uv $UvVersion (installs Python and the server, about 20 MB)"
$tmp = Join-Path $env:TEMP "excelfilesmcp-setup-$PID"
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
$zipPath = Join-Path $tmp $UvZip
$url = "https://github.com/astral-sh/uv/releases/download/$UvVersion/$UvZip"
try { Invoke-WebRequest -Uri $url -OutFile $zipPath -UseBasicParsing }
catch { Stop-Setup "Could not download $url`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
if ((Get-FileHash $zipPath -Algorithm SHA256).Hash.ToLower() -ne $UvSha256) {
    Stop-Setup "The uv download is damaged or not the official file (checksum mismatch). Run setup again."
}
Write-Host "  download verified (SHA-256 OK)"

# 3. Clear out an earlier install. A server left running from it would lock its files.
Write-Step "Preparing $InstallDir"
function Stop-ServerProcesses {
    Get-Process -Name python, pythonw, uv -ErrorAction SilentlyContinue | Where-Object {
        $_.Path -and $_.Path.StartsWith($InstallDir, [StringComparison]::OrdinalIgnoreCase)
    } | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Milliseconds 500
}
if (Test-Path $InstallDir) {
    # Only ever delete a folder this setup made (guards against a mistyped -InstallDir).
    $ours = (Test-Path (Join-Path $InstallDir 'excel_files_mcp.py')) -or (Test-Path (Join-Path $InstallDir 'uv\uv.exe')) -or
            -not (Get-ChildItem $InstallDir -Force -ErrorAction SilentlyContinue | Select-Object -First 1)
    if (-not $ours) { Stop-Setup "$InstallDir already exists and is not an Excel Files MCP install, so it was left alone. Choose another -InstallDir." }
    Stop-ServerProcesses
    try { Remove-Item $InstallDir -Recurse -Force }
    catch { Stop-Setup "Could not remove the earlier install in $InstallDir (a file is in use). Restart the PC and run setup again. Details: $($_.Exception.Message)" }
}
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$uvDir = Join-Path $InstallDir 'uv'
Expand-Archive -Path $zipPath -DestinationPath $uvDir -Force
$uv = Join-Path $uvDir 'uv.exe'
if (-not (Test-Path $uv)) { Stop-Setup "uv.exe was not in the downloaded zip." }
Get-ChildItem $uvDir -File | Unblock-File

# uv keeps everything inside the install folder and ignores any uv settings on this PC.
$env:UV_PYTHON_INSTALL_DIR = Join-Path $InstallDir 'python'
$env:UV_CACHE_DIR          = Join-Path $tmp 'uv-cache'
$env:UV_NO_CONFIG          = '1'
$env:UV_MANAGED_PYTHON     = '1'    # never use another Python that happens to be installed
$env:UV_SYSTEM_CERTS       = '1'    # trust the Windows certificate store (company proxies)
function Invoke-Uv([string]$what, [string[]]$uvArgs) {
    try { & $uv @uvArgs }
    catch {
        Stop-Setup ("Windows blocked uv.exe from running: $($_.Exception.Message)`n" +
            "This is usually Smart App Control or antivirus. Antivirus: allow the folder $InstallDir.")
    }
    if ($LASTEXITCODE -ne 0) {
        Stop-Setup ("Could not $what (see the messages above).`n" +
            "Check the internet connection, or ask IT whether github.com, pypi.org and files.pythonhosted.org are blocked.")
    }
}

# 4. Python 3.12, private to this install (not added to PATH, not registered with Windows).
Write-Step "Installing Python 3.12 (about 30 MB)"
$venv = Join-Path $InstallDir 'venv'
Invoke-Uv 'install Python' @('venv', $venv, '--python', $Python, '--no-project')
$pythonExe = Join-Path $venv 'Scripts\python.exe'
if (-not (Test-Path $pythonExe)) { Stop-Setup "Python was not installed: $pythonExe is missing." }

# 5. The server and every package it needs, each pinned and checked by SHA-256 (requirements.txt).
Write-Step "Installing excel-mcp-server 2.5.4 (checked by SHA-256)"
Invoke-Uv 'install excel-mcp-server' @('pip', 'install', '--python', $pythonExe, '--require-hashes', '--only-binary', ':all:', '-r', $requirements)
$launcher = Join-Path $InstallDir 'excel_files_mcp.py'
Copy-Item $launcherFile $launcher -Force
Get-ChildItem $InstallDir -Recurse -File | Unblock-File
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "  Server: $launcher"

# 6. The user's real folders, so Claude can find "the file in Documents" even when OneDrive moved Documents.
Write-Step "Finding your folders"
$folders = New-Object System.Collections.Generic.List[object]
function Add-Folder([string]$name, [string]$path) {
    if (-not $path -or -not (Test-Path -LiteralPath $path -PathType Container)) { return }
    $full = (Resolve-Path -LiteralPath $path).ProviderPath.TrimEnd('\')
    foreach ($f in $folders) { if ($f.Path -eq $full) { return } }   # -eq ignores case
    $folders.Add([pscustomobject]@{ Name = ($name -replace '[=|]', ' '); Path = $full })
}
Add-Folder 'Desktop'   ([Environment]::GetFolderPath('Desktop'))
Add-Folder 'Documents' ([Environment]::GetFolderPath('MyDocuments'))
$downloads = $null
try {
    $downloads = (Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders' -Name '{374DE290-123F-4565-9164-39C4925E467B}' -ErrorAction Stop).'{374DE290-123F-4565-9164-39C4925E467B}'
    $downloads = [Environment]::ExpandEnvironmentVariables($downloads)
} catch {}
if (-not $downloads) { $downloads = Join-Path $env:USERPROFILE 'Downloads' }
Add-Folder 'Downloads' $downloads
foreach ($od in @($env:OneDriveCommercial, $env:OneDriveConsumer, $env:OneDrive)) {
    if ($od) { Add-Folder (Split-Path $od -Leaf) $od }
}
foreach ($f in $folders) { Write-Host ("  {0,-12} {1}" -f $f.Name, $f.Path) }
$foldersValue = ($folders | ForEach-Object { "$($_.Name)=$($_.Path)" }) -join '|'

# 7. Start the server once and do an MCP handshake, the same way Claude will.
#    Catches Smart App Control / antivirus blocks now instead of as an error inside Claude.
Write-Step "Checking the server starts"
$psi = New-Object Diagnostics.ProcessStartInfo
$psi.FileName = $pythonExe
$psi.Arguments = "-I `"$launcher`" stdio"
$psi.UseShellExecute = $false
$psi.RedirectStandardInput = $true
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.StandardOutputEncoding = New-Object Text.UTF8Encoding($false)
$psi.CreateNoWindow = $true
$psi.EnvironmentVariables[$FoldersVariable] = $foldersValue
$proc = $null
try { $proc = [Diagnostics.Process]::Start($psi) }
catch {
    Stop-Setup ("Windows blocked Python from starting: $($_.Exception.Message)`n" +
        "This is usually Smart App Control or antivirus. Smart App Control can only be turned off in`n" +
        "Windows Security -> App & browser control -> Smart App Control (it cannot be turned back on without resetting Windows),`n" +
        "so that decision is up to the PC's owner. Antivirus: allow the folder $InstallDir.")
}
$errText = $proc.StandardError.ReadToEndAsync()
$proc.StandardInput.NewLine = "`n"
$ok = $false
$live = $false
$problem = 'it did not answer'
try {
    $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"setup-check","version":"1"}}}')
    $proc.StandardInput.Flush()
    # The first start is slow: Windows scans the new Python files.
    $line = $proc.StandardOutput.ReadLineAsync()
    if ($line.Wait(120000) -and $line.Result -match '"result"') {
        $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","method":"notifications/initialized"}')
        $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","id":2,"method":"tools/list"}')
        $proc.StandardInput.Flush()
        $line = $proc.StandardOutput.ReadLineAsync()
        if ($line.Wait(60000) -and $line.Result -match '"find_workbooks"' -and $line.Result -match '"find_folders"' -and
            $line.Result -match '"read_range"') {
            $ok = $true
            $live = $line.Result -match '"open_in_excel"'   # live editing needs pywin32 to load
        }
        else { $problem = 'its tool list was incomplete' }
    }
} catch { $problem = $_.Exception.Message }
if (-not $proc.HasExited) { & taskkill /PID $proc.Id /T /F 2>&1 | Out-Null }
if (-not $ok) {
    $err = ''
    if ($errText.Wait(5000)) { $err = $errText.Result }
    Stop-Setup ("The server started but $problem.`n$err`n" +
        "If Smart App Control or antivirus is active, it may have stopped the program.")
}
Write-Host "  server answers OK (find_workbooks, find_folders and the Excel tools are there)"
if ($live) {
    Write-Host "  live editing of workbooks open in Excel is available"
} else {
    Write-Host ("  NOTE: live editing is not available (the pywin32 package did not load), so Claude will`n" +
        "  ask for a workbook to be closed in Excel before changing it. Everything else works.") -ForegroundColor Yellow
}

# 8. Add the server to the Claude Desktop config(s), keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $pythonExe
    # -I: ignore PYTHONPATH and similar settings other programs may have set on this PC.
    args    = @('-I', $launcher, 'stdio')
    env     = [pscustomobject]@{ $FoldersVariable = $foldersValue }
}
$switchedOff = @()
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
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'excel_files_mcp\.py') {
            # This server under another name: keep one copy.
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older entry '$($p.Name)'"
        } elseif (-not $KeepOldExcelMcp -and $text -match 'mcp-excel\.exe|sbroenne') {
            # The older ExcelMcp server, which drives the Excel app. Two Excel servers confuse Claude.
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            $switchedOff += $p.Name
            Write-Host "  switched off the older Excel MCP '$($p.Name)'"
        }
    }
    $others = @($cfg.mcpServers.PSObject.Properties | Where-Object { $_.Name -ne $EntryName } | ForEach-Object { $_.Name })
    $cfg.mcpServers | Add-Member -NotePropertyName $EntryName -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 50
    [IO.File]::WriteAllText($cfgPath, $json, (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    if ($others.Count) { $kept = "other MCP servers kept: $($others -join ', ')" } else { $kept = 'first MCP server in this config' }
    Write-Host "  wrote $cfgPath ($kept)"
}
if ($switchedOff.Count) {
    # A stuck old server can hold a hidden Excel open; it is not needed any more.
    Get-Process -Name mcp-excel -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open Claude Desktop.
  2. Settings -> Developer (or Extensions): '$EntryName' should be listed as running.
  3. In a new chat, try:
     "Find my Excel file named <a few words from its name> and list its sheets. Don't change it."

Tips:
  - No full path needed: give a few words of the file name, and the folder if you know it,
    for example "the Mosque 138 file in other works" or "the budget file in Documents".
    Claude looks for that folder anywhere on the PC's drives.
  - New files go in the folder you name. If that folder doesn't exist yet, Claude asks before creating it.
  - Excel does not need to be open. If a workbook IS open in Excel, Claude edits it live in that
    window: you see each change, nothing is saved until you save (or ask Claude to), and Ctrl+Z
    can't undo Claude's changes. Charts, pivot tables and some other changes need the file closed.
  - To watch Claude work, ask it to open the file in Excel first.
  - Old .xls files: open them in Excel and use File -> Save As -> .xlsx first.
  - If Claude can't open a file on a network drive, copy it to Documents first.
"@
if ($switchedOff.Count) {
    Write-Host "  - The older Excel MCP was switched off in Claude. Its program files are still in" -ForegroundColor Yellow
    Write-Host "    $env:LOCALAPPDATA\Programs\ExcelMcp; its own UNINSTALL-Excel-MCP.bat removes them." -ForegroundColor Yellow
}
Write-Host @"

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
