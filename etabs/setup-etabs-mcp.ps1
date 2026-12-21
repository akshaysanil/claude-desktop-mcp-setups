<#
  ETABS MCP (rclab-auth/csi-mcp 1.0.0 by V.K. Papanikolaou, MIT; unofficial, not made by CSI) -> Claude Desktop
  Claude builds and edits ETABS models, runs the analysis and design, and reads tables and results in the
  ETABS window that is open on this PC, through CSI's own API (COM).

  Our launcher (etabs_safe_mcp.py) runs the upstream server unchanged and adds three guards:
    - Claude can start only ETABS.exe from the CSI install folder (upstream starts any program path it is given);
    - file paths sent to ETABS are checked: no network (\\server) paths, and nothing but opening a model may
      touch Windows, Program Files, ProgramData or the Startup folders; models are saved as .edb only;
    - CSV exports must be .csv files and pass the same check.
  It also applies the company design standard in company_standard.json (design code, preferences, materials):
  Claude is told the standard, and a company_standards tool checks a model against it or applies it.
  To change the standard, edit company_standard.json next to this script, then run setup again.

  Run this while LOGGED IN AS THE WINDOWS USER who uses Claude, in a normal (NOT "Run as Administrator") PowerShell:

    powershell -ExecutionPolicy Bypass -File .\setup-etabs-mcp.ps1

  Safe to run again: it reinstalls the server and refreshes only its own config entry.
  Other MCP servers in the config are kept, and a backup is saved before every change.
#>
param(
    [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'Programs\EtabsMcp'),
    [string]$EtabsDir   = ''     # optional: the ETABS folder to use, if not the newest one in C:\Program Files\Computers and Structures
)

$ErrorActionPreference = 'Stop'
$ProgressPreference    = 'SilentlyContinue'   # the PowerShell 5.1 progress bar makes downloads very slow
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$EntryName = 'etabs'
# uv installs Python and the packages. Pinned, with the SHA-256 from the release's .sha256 file.
# The x64 build is used on ARM PCs too (Windows 11 runs it under emulation).
$UvVersion = '0.13.15'
$UvZip     = 'uv-x86_64-pc-windows-msvc.zip'
$UvSha256  = 'acd56d3aa1f34368c52f7f5d3230abdf3e17f43247c396c0096821f5219b5c6c'
$Python    = 'cpython-3.12-windows-x86_64-none'
# The server: the four .py files inside the release's Claude extension file, pinned by SHA-256.
$ServerTag    = 'v1.0.0'
$ServerFile   = 'csi-etabs-1.0.0.mcpb'
$ServerSha256 = '0874d4bc2888859fd1095e8387fc24f41d1ed649487010d268603fb5d37d19e2'
$ServerFiles  = @('csi_com.py', 'csi_docs.py', 'csi_tools.py', 'etabs_mcp.py')
$CsiRoot      = 'C:\Program Files\Computers and Structures'
function Write-Step($m) { Write-Host "`n==> $m" -ForegroundColor Cyan }
function Stop-Setup($m) { Write-Host "`nERROR: $m" -ForegroundColor Red; exit 1 }

# 0. Refuse to run elevated: an admin window can install into, and configure, the wrong user profile.
$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($isAdmin) { Stop-Setup "This window is running as Administrator. Close it and run INSTALL-ETABS-MCP.bat by double-clicking it normally." }
Write-Host "Setting up ETABS MCP for Windows user: $env:USERNAME ($env:USERPROFILE)"

# 0a. The files this setup installs must sit next to it (the ZIP must be extracted, not opened).
$requirements = Join-Path $PSScriptRoot 'requirements.txt'
$launcherFile = Join-Path $PSScriptRoot 'etabs_safe_mcp.py'
$standardCode = Join-Path $PSScriptRoot 'company_standard.py'
$standardFile = Join-Path $PSScriptRoot 'company_standard.json'
foreach ($f in @($requirements, $launcherFile, $standardCode, $standardFile)) {
    if (-not (Test-Path $f)) { Stop-Setup "$(Split-Path $f -Leaf) was not found next to this script. Extract the whole ZIP to a folder first, then run setup again." }
}
# The company standard is meant to be edited, so catch a typo now rather than inside Claude. (The server checks
# its contents in step 6.)
try { Get-Content -Raw -Encoding UTF8 $standardFile | ConvertFrom-Json | Out-Null }
catch { Stop-Setup "company_standard.json is not valid JSON (check commas, quotes and brackets): $($_.Exception.Message)" }

# 0b. ETABS v18 or newer (the API library and database tables the server uses exist since v18; v17 and older
#     used a different API). The server picks the newest 'ETABS <version>' folder, as found here.
Write-Step "Looking for ETABS"
$etabsFolders = @()
if ($EtabsDir) {
    if (-not (Test-Path (Join-Path $EtabsDir 'ETABS.exe'))) { Stop-Setup "ETABS.exe was not found in $EtabsDir." }
    $EtabsDir = (Resolve-Path $EtabsDir).ProviderPath.TrimEnd('\')
    $n = 0; if ((Split-Path $EtabsDir -Leaf) -match ' (\d+)$') { $n = [int]$Matches[1] }
    $etabsFolders += [pscustomobject]@{ Version = $n; Path = $EtabsDir }
} else {
    Get-ChildItem $CsiRoot -Directory -Filter 'ETABS *' -ErrorAction SilentlyContinue | ForEach-Object {
        if ($_.Name -match '^ETABS (\d+)$' -and (Test-Path (Join-Path $_.FullName 'ETABS.exe'))) {
            $etabsFolders += [pscustomobject]@{ Version = [int]$Matches[1]; Path = $_.FullName }
        }
    }
}
$etabsFolders = @($etabsFolders | Sort-Object Version -Descending)
if ($etabsFolders.Count -eq 0) {
    Stop-Setup ("ETABS was not found in $CsiRoot.`n" +
        "Install ETABS (version 18 or newer). If it is installed in another folder, run:`n" +
        "  powershell -ExecutionPolicy Bypass -File .\setup-etabs-mcp.ps1 -EtabsDir 'D:\Programs\Computers and Structures\ETABS 22'")
}
$etabsFolders | ForEach-Object { Write-Host "  found: $($_.Path)" }
$etabs = $etabsFolders[0]
if ($etabs.Version -gt 0 -and $etabs.Version -lt 18) {
    Stop-Setup "The newest ETABS on this PC is version $($etabs.Version). The server needs ETABS 18 or newer (older versions use a different API)."
}
Write-Host "  using: $($etabs.Path)"
if ($etabs.Version -gt 0 -and $etabs.Version -notin @(22, 23)) {
    Write-Host "  NOTE: the server's author tested ETABS 22 and 23. Version $($etabs.Version) is expected to work but is untested." -ForegroundColor Yellow
}
# CSI's installer registers the API for COM. Without it, Claude can't connect to ETABS.
$apiRegistered = (Test-Path 'Registry::HKEY_CLASSES_ROOT\CSI.ETABS.API.ETABSObject') -and (Test-Path 'Registry::HKEY_CLASSES_ROOT\ETABSv1.Helper')
if (-not $apiRegistered) {
    Write-Host "  NOTE: ETABS's programming interface (API) does not look registered on this PC, so Claude may not be able" -ForegroundColor Yellow
    Write-Host "        to connect. ETABS includes RegisterETABS.exe in its folder: ask IT to run it once as administrator." -ForegroundColor Yellow
}

# 0c. Smart App Control (Windows 11) can block unsigned programs such as python.exe. Warn early; step 6 confirms.
$sac = $null
try { $sac = (Get-ItemProperty 'HKLM:\SYSTEM\CurrentControlSet\Control\CI\Policy' -Name VerifiedAndReputablePolicyState -ErrorAction Stop).VerifiedAndReputablePolicyState } catch {}
if ($sac -eq 1) {
    Write-Host "`nNOTE: Smart App Control is ON. It may block the Python program the server runs on. Setup will test for this." -ForegroundColor Yellow
}

# 0d. Claude Desktop must be closed, or it can overwrite the config when it quits.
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
$claudeDirs = @()
$dataRoot = Join-Path $env:LOCALAPPDATA 'Claude-Data'
if (Test-Path $dataRoot) { $claudeDirs += @(Get-ChildItem $dataRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object FullName) }
$claudeDirs += Join-Path $env:APPDATA 'Claude'
Get-ChildItem (Join-Path $env:LOCALAPPDATA 'Packages') -Directory -Filter '*Claude_*' -ErrorAction SilentlyContinue | ForEach-Object {
    $claudeDirs += Join-Path $_.FullName 'LocalCache\Roaming\Claude'
}
# Write to every location whose folder exists, so whichever one this Claude version reads gets the entry.
$claudeDirs = @($claudeDirs | Where-Object { Test-Path $_ })
$targets = @($claudeDirs | ForEach-Object { Join-Path $_ 'claude_desktop_config.json' })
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
# The author's own Claude extension (csi-etabs .mcpb) would give Claude a second, unguarded set of ETABS tools.
$upstreamExtension = $false
foreach ($d in $claudeDirs) {
    Get-ChildItem (Join-Path $d 'Claude Extensions') -Directory -ErrorAction SilentlyContinue | ForEach-Object {
        $m = Join-Path $_.FullName 'manifest.json'
        if (Test-Path $m) {
            try { $j = [IO.File]::ReadAllText($m) | ConvertFrom-Json } catch { return }
            if ($j.name -eq 'csi-etabs') { $upstreamExtension = $true }
        }
    }
}

# 2. Download uv and the server, and check their SHA-256 (before touching an earlier install).
$tmp = Join-Path $env:TEMP "etabsmcp-setup-$PID"
New-Item -ItemType Directory -Force -Path $tmp | Out-Null
function Get-Verified([string]$url, [string]$dest, [string]$sha, [string]$what) {
    try { Invoke-WebRequest -Uri $url -OutFile $dest -UseBasicParsing }
    catch { Stop-Setup "Could not download $url`nCheck the internet connection (or ask IT whether github.com is blocked). Details: $($_.Exception.Message)" }
    if ((Get-FileHash $dest -Algorithm SHA256).Hash.ToLower() -ne $sha) {
        Stop-Setup "The $what download is damaged or not the official file (checksum mismatch). Run setup again."
    }
    Write-Host "  $what verified (SHA-256 OK)"
}
Write-Step "Downloading uv $UvVersion (installs Python and the packages, about 20 MB) and the ETABS MCP server 1.0.0"
$zipPath = Join-Path $tmp $UvZip
Get-Verified "https://github.com/astral-sh/uv/releases/download/$UvVersion/$UvZip" $zipPath $UvSha256 'uv'
# Saved as .zip: an .mcpb is a zip file, and Expand-Archive only accepts the .zip extension.
$serverZip = Join-Path $tmp 'csi-etabs.zip'
Get-Verified "https://github.com/rclab-auth/csi-mcp/releases/download/$ServerTag/$ServerFile" $serverZip $ServerSha256 'ETABS MCP server'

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
    $ours = (Test-Path (Join-Path $InstallDir 'etabs_safe_mcp.py')) -or (Test-Path (Join-Path $InstallDir 'uv\uv.exe')) -or
            -not (Get-ChildItem $InstallDir -Force -ErrorAction SilentlyContinue | Select-Object -First 1)
    if (-not $ours) { Stop-Setup "$InstallDir already exists and is not an ETABS MCP install, so it was left alone. Choose another -InstallDir." }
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

# 4. Python 3.12, private to this install (not added to PATH, not registered with Windows),
#    and the packages the server needs, each pinned and checked by SHA-256 (requirements.txt).
Write-Step "Installing Python 3.12 and the server's packages (checked by SHA-256)"
$venv = Join-Path $InstallDir 'venv'
Invoke-Uv 'install Python' @('venv', $venv, '--python', $Python, '--no-project')
$pythonExe = Join-Path $venv 'Scripts\python.exe'
if (-not (Test-Path $pythonExe)) { Stop-Setup "Python was not installed: $pythonExe is missing." }
Invoke-Uv 'install the packages' @('pip', 'install', '--python', $pythonExe, '--require-hashes', '--only-binary', ':all:', '-r', $requirements)

# 5. The server files (unchanged, from the verified download) and our launcher.
Write-Step "Installing the ETABS MCP server"
$unpack = Join-Path $tmp 'server'
Expand-Archive -Path $serverZip -DestinationPath $unpack -Force
$serverDir = Join-Path $InstallDir 'server'
New-Item -ItemType Directory -Force -Path $serverDir | Out-Null
foreach ($f in $ServerFiles) {
    $src = Join-Path $unpack "src\$f"
    if (-not (Test-Path $src)) { Stop-Setup "$f was not in the downloaded server package." }
    Copy-Item $src $serverDir -Force
}
Copy-Item (Join-Path $unpack 'LICENSE') (Join-Path $serverDir 'LICENSE') -Force -ErrorAction SilentlyContinue
$launcher = Join-Path $InstallDir 'etabs_safe_mcp.py'
Copy-Item $launcherFile $launcher -Force
Copy-Item $standardCode (Join-Path $InstallDir 'company_standard.py') -Force
Copy-Item $standardFile (Join-Path $InstallDir 'company_standard.json') -Force
Get-ChildItem $InstallDir -Recurse -File | Unblock-File
Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
Write-Host "  Server: $launcher"

# 6. Start the server once and do an MCP handshake, the same way Claude will.
#    Catches Smart App Control / antivirus blocks now instead of as an error inside Claude.
#    (It does not connect to ETABS: that happens when Claude first asks.)
Write-Step "Checking the server starts"
$psi = New-Object Diagnostics.ProcessStartInfo
$psi.FileName = $pythonExe
$psi.Arguments = "-I `"$launcher`""
$psi.UseShellExecute = $false
$psi.RedirectStandardInput = $true
$psi.RedirectStandardOutput = $true
$psi.RedirectStandardError = $true
$psi.StandardOutputEncoding = New-Object Text.UTF8Encoding($false)
$psi.CreateNoWindow = $true
if ($EtabsDir) { $psi.EnvironmentVariables['ETABS_DIR'] = $EtabsDir }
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
# The reply with this id; other lines (there should be none) are skipped.
function Read-Reply([int]$id, [int]$ms) {
    $until = (Get-Date).AddMilliseconds($ms)
    while ((Get-Date) -lt $until) {
        $left = [int][Math]::Max(1, ($until - (Get-Date)).TotalMilliseconds)
        $task = $proc.StandardOutput.ReadLineAsync()
        if (-not $task.Wait($left)) { return $null }
        if ($null -eq $task.Result) { return $null }
        if ($task.Result -match "`"id`":\s*$id[,}]") { return $task.Result }
    }
    return $null
}
$ok = $false
$problem = 'it did not answer'
try {
    $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-06-18","capabilities":{},"clientInfo":{"name":"setup-check","version":"1"}}}')
    $proc.StandardInput.Flush()
    # The first start is slow: Windows scans the new Python files.
    $reply = Read-Reply 1 120000
    if ($reply -and $reply -match 'company design standard could not be loaded: (.*?) Tell the user') {
        # the message arrives JSON-escaped: \\ for \ and \" for "
        $why = $Matches[1] -replace '\\\\', '\' -replace '\\"', '"'
        $problem = "could not load the company standard: $why"
    }
    elseif ($reply -and $reply -match '"result"') {
        $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","method":"notifications/initialized"}')
        $proc.StandardInput.WriteLine('{"jsonrpc":"2.0","id":2,"method":"tools/list"}')
        $proc.StandardInput.Flush()
        $reply = Read-Reply 2 60000
        if ($reply -and $reply -match '"connect"' -and $reply -match '"call_api"' -and $reply -match '"stories"' -and $reply -match '"get_table"' -and $reply -match '"company_standards"') { $ok = $true }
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
Write-Host "  server answers OK (19 ETABS tools, company standard loaded)"

# 7. Add the server to the Claude Desktop config(s), keeping every other MCP server.
Write-Step "Updating Claude Desktop config"
$entry = [pscustomobject]@{
    command = $pythonExe
    # -I: ignore PYTHONPATH and similar settings other programs may have set on this PC.
    args    = @('-I', $launcher)
}
if ($EtabsDir) { $entry | Add-Member -NotePropertyName env -NotePropertyValue ([pscustomobject]@{ ETABS_DIR = $EtabsDir }) }
$otherEtabs = @()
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
    # Remove any other entry for this same server under a different name (one added by hand from the
    # author's instructions), so it is not loaded twice without the guards. Other ETABS servers are only reported.
    foreach ($p in @($cfg.mcpServers.PSObject.Properties)) {
        if ($p.Name -eq $EntryName) { continue }
        $text = ($p.Value | ConvertTo-Json -Depth 5 -Compress)
        if ($text -match 'etabs_mcp\.py|etabs_safe_mcp\.py|csi-etabs') {
            $cfg.mcpServers.PSObject.Properties.Remove($p.Name)
            Write-Host "  replaced older ETABS MCP entry '$($p.Name)'"
        } elseif ($p.Name -match 'etabs' -or $text -match 'etabs') {
            $otherEtabs += $p.Name
        }
    }
    $others = @($cfg.mcpServers.PSObject.Properties | Where-Object { $_.Name -ne $EntryName } | ForEach-Object { $_.Name })
    $cfg.mcpServers | Add-Member -NotePropertyName $EntryName -NotePropertyValue $entry -Force
    $json = $cfg | ConvertTo-Json -Depth 50
    [IO.File]::WriteAllText($cfgPath, $json, (New-Object Text.UTF8Encoding($false)))   # UTF-8 without BOM
    if ($others.Count) { $kept = "other MCP servers kept: $($others -join ', ')" } else { $kept = 'first MCP server in this config' }
    Write-Host "  wrote $cfgPath ($kept)"
}

Write-Step "Done"
Write-Host @"
Next:
  1. Open ETABS and open a model (use a COPY of a model for your first tries).
  2. Open Claude Desktop. Settings -> Developer (or Extensions): '$EntryName' should be listed as running.
  3. In a new chat, try:
     "Connect to ETABS and list the stories of the open model."
     The first time, Claude takes about a minute longer: the server reads ETABS's API help once.

Tips:
  - Claude asks before it uses an ETABS tool. Read what it wants to do before you click Allow.
  - SAVE YOUR MODEL before asking Claude to open another model or start a new one: unsaved changes are lost.
  - An analysis needs a saved model, and after it ETABS locks the model. To edit it again, Claude unlocks it,
    which deletes the analysis results (as in ETABS itself).
  - Check every result Claude gives you, as you would check a junior engineer's work.
"@
if (-not $apiRegistered) {
    Write-Host "  - ETABS's API did not look registered. If Claude can't connect, ask IT to run RegisterETABS.exe" -ForegroundColor Yellow
    Write-Host "    from $($etabs.Path) once as administrator." -ForegroundColor Yellow
}
if ($upstreamExtension) {
    Write-Host "  - The author's own 'ETABS (unofficial)' Claude extension is also installed. Remove it, so Claude" -ForegroundColor Yellow
    Write-Host "    uses only this guarded setup: Settings -> Extensions -> ETABS (unofficial) -> Uninstall." -ForegroundColor Yellow
}
if ($otherEtabs.Count) {
    $names = ($otherEtabs | Select-Object -Unique) -join ', '
    Write-Host "  - Another ETABS server is also set up in Claude ($names). Two ETABS servers can confuse" -ForegroundColor Yellow
    Write-Host "    Claude; consider removing it." -ForegroundColor Yellow
}
Write-Host @"

If '$EntryName' shows an error, click 'View logs' next to it.
Need help? Contact the person who shared this setup with you,
and send a screenshot of this window and of the Claude settings page.
"@
