# MCP setups for Claude Desktop

Installers and setup guides that connect Claude Desktop on Windows to design and Office apps through MCP (Model Context Protocol) servers.

## Contents

| Folder | App | MCP server | What's included |
|---|---|---|---|
| `autocad/` | AutoCAD | [U-C4N/Autocad-MCP](https://github.com/U-C4N/Autocad-MCP) (PyPI `autocad-mcp-pro`) | `INSTALL-AutoCAD-MCP.bat`, setup and uninstall scripts, setup guides, zipped bundle |
| `excel/` | Excel | [sbroenne/mcp-server-excel](https://github.com/sbroenne/mcp-server-excel) (ExcelMcp 2.6.13, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle |
| `excel-files/` | Excel files, no Excel app needed (**in testing**) | [haris-musa/excel-mcp-server](https://github.com/haris-musa/excel-mcp-server) (PyPI `excel-mcp-server` 2.5.4; it and every dependency pinned and checked by SHA-256 in `requirements.txt`; uv 0.13.15 checked by SHA-256) | Install and uninstall `.bat` files and scripts, zipped bundle, and a launcher that adds: `find_workbooks` and `find_folders` (find a workbook or folder by name anywhere on the PC's local drives), `create_folder` (Claude must ask before a workbook goes into a folder that doesn't exist yet), and live editing: while a workbook is open in the user's Excel, the main tools edit it in that window (`open_in_excel`, `save_in_excel`). It switches off the `excel/` server in Claude's config, because two Excel servers confuse Claude |
| `word/` | Word (file search and live editing **in testing**) | [GongRzhe/Office-Word-MCP-Server](https://github.com/GongRzhe/Office-Word-MCP-Server) (PyPI `office-word-mcp-server` 1.1.11; it and every dependency pinned and checked by SHA-256 in `requirements.txt`; uv 0.13.15 checked by SHA-256) | Install and uninstall `.bat` files and scripts, zipped bundle, and a launcher (`word_live_mcp.py`) that adds: `find_documents` (finds a Word document by name anywhere on the PC's local drives) and `live_` tools that edit a document open in Word, so the user watches each change appear. Ctrl+Z in Word undoes a whole Claude change, and nothing is saved until the user saves or asks Claude to. The setup guide PDF describes the earlier setup and is left out of the zip until it is updated |
| `powerpoint/` | PowerPoint (**in testing**) | [GongRzhe/Office-PowerPoint-MCP-Server](https://github.com/GongRzhe/Office-PowerPoint-MCP-Server) (PyPI `office-powerpoint-mcp-server` 2.0.7, upstream archived; it and every dependency pinned and checked by SHA-256 in `requirements.txt`, with `mcp` kept below 2 because the server does not start on mcp 2.x; uv 0.13.15 checked by SHA-256) | Install and uninstall `.bat` files and scripts, zipped bundle, and a launcher (`ppt_live_mcp.py`) that fixes the server's "no presentation is currently loaded" bug, makes `save_presentation` careful (a full `.pptx` path, never into a missing, system or hidden folder, never over another file unless the user agreed), removes `manage_fonts`, and adds: `find_presentations`, `find_folders` and `create_folder` (Claude must ask before making a new folder), and `live_` tools that change a presentation open in PowerPoint, so the user watches each change; `live_new_presentation` starts one in PowerPoint, blank or from a company template. Nothing is saved until the user saves or asks Claude to |
| `revit/` | Revit | pyRevit MCP extension | Setup guide (`.docx`) |
| `sketchup/` | SketchUp | [2ez4gcx/sketchup-mcp](https://github.com/2ez4gcx/sketchup-mcp) (Claude extension `.mcpb` + SU MCP Bridge `.rbz` 1.9.0, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle. The last step (Install in Claude's Extensions settings) is one click by the user |
| `3dsmax/` | 3ds Max | [cl0nazepamm/3dsmax-mcp](https://github.com/cl0nazepamm/3dsmax-mcp) (official Setup.exe 2.0.1, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle |
| `civil3d/` | Civil 3D 2024 | [HorizunGroup/horizun-civil3d-mcp](https://github.com/HorizunGroup/horizun-civil3d-mcp) (Community release zip 0.9.7, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle. Civil 3D 2023 and older are not supported |
| `etabs/` | ETABS 18 or newer (**in testing**) | [rclab-auth/csi-mcp](https://github.com/rclab-auth/csi-mcp) by V.K. Papanikolaou, unofficial (release 1.0.0 `.mcpb`, of which only the four `.py` files are used, pinned and checked by SHA-256; `mcp` 1.30.0, `comtypes` 1.5.0 and every dependency pinned and checked by SHA-256 in `requirements.txt`; uv 0.13.15 checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle, and a launcher (`etabs_safe_mcp.py`) that runs the server unchanged and adds guards: Claude can start only `ETABS.exe` from the CSI folder (upstream starts any program path), file paths sent to ETABS can't be network paths or write into Windows, Program Files, ProgramData or Startup, models save only as `.edb`, and CSV exports must be `.csv`. It also applies the company design standard from `company_standard.json` (ACI 318-11 with fixed preferences, C40/32, FY460 and FY420; seismic values asked per project) through server instructions and a `company_standards` check/apply tool (`company_standard.py`) |
| `staad/` | STAAD.Pro 2025 or newer (**in testing**) | [BentleySystems/openstaad-mcp](https://github.com/BentleySystems/openstaad-mcp), Bentley's official server (Claude extension `.mcpb` 26.0.2.41, exe signed by Bentley, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle. The setup checks for Windows 11 and STAAD.Pro 2025+, and stops on older STAAD.Pro because Bentley warns its results may be inaccurate there. The last step (Install in Claude's Extensions settings) is one click by the user, who then adds each drive of the PC (`C:\`, `D:\`...) as an allowed folder, so models can be anywhere |
| `zwcad/` | ZWCAD and ZWCAD Mechanical | [zwcad/ZWCAD-MCP](https://github.com/zwcad/ZWCAD-MCP) by ZWSOFT (offline package 1.5.2 with its own Python, pinned and checked by SHA-256) | Install and uninstall `.bat` files and scripts, setup guide, zipped bundle. Usage statistics are switched off, and the setup fixes an unescaped-text bug in the Mechanical balloon tool |

`MCP_Setup_Guide.pdf` is the general guide that covers all of these.

## Installing on a client PC

1. Copy the app's zip to the client PC and extract it to `C:\Setup Files`.
2. Close Claude Desktop completely, including its tray icon.
3. Sign in as the Windows user who uses Claude, then double-click `INSTALL-<App>-MCP.bat`. **Don't** use "Run as administrator", because an elevated window sets up the wrong user profile.
4. Start Claude Desktop again and check that the server appears under connectors/tools.

Notes:

- You can run the scripts again safely. They update only their own entry in the Claude Desktop config, keep any other MCP servers, and save a backup of the config before each change.
- Server files are installed under `C:\Tools` or the user's `%LOCALAPPDATA%`, never on the Desktop.
- To remove a server, run `UNINSTALL-<App>-MCP.bat`. AutoCAD has no uninstall `.bat`, so run `uninstall-autocad-mcp.ps1` instead.

To run a script directly:

```powershell
powershell -ExecutionPolicy Bypass -File .\setup-excel-mcp.ps1
```

## Troubleshooting

- **Config not picked up:** newer Claude Desktop builds read their config from `%LOCALAPPDATA%\Claude-Data\<package>\` and not from `%APPDATA%\Claude`.
- **Revit fails on first launch with a pywin32 lock error:** install the dependencies by hand first, or use a dedicated venv.
- **Two Revit MCP extensions conflict:** keep only the official extension. The disabled fork is kept as a local backup and isn't committed to git.
- **Civil 3D on 2023 or older:** no Civil 3D MCP server with a ready-built plugin supports these versions. Horizun's plugin loads only on 2024 to 2026.
- **ZWCAD on PCs that can't reach github.com:** put `zwcad-mcp-1.5.2-win-x64-offline.zip` from the [v1.5.2 release](https://github.com/zwcad/ZWCAD-MCP/releases/tag/v1.5.2) next to `INSTALL-ZWCAD-MCP.bat`. The setup uses that copy and still checks its SHA-256.
- **Excel MCP (`excel/`) hangs for minutes, then says the workbook is "already reserved by another session":** ExcelMcp opens files in a hidden Excel. A pop-up in that Excel (sign-in, Protected View, "file in use", password) blocks it, and the hung request keeps the file locked until Claude Desktop is quit. Quit Claude from the tray to clear it. `excel-files/` avoids this because it doesn't use the Excel app.
- **Excel Files MCP (`excel-files/`) can't open a file:** it opens `.xlsx`, `.xlsm`, `.xltx` and `.xltm` only (save `.xls` as `.xlsx` in Excel first), and refuses network paths (copy the file to Documents first).
- **Excel Files MCP (`excel-files/`) says a workbook must be closed:** while a workbook is open in Excel, only describe, read, find, write, clear, format, merge, insert or delete rows and columns, and add, rename or delete sheets work live in the Excel window. Charts, pivot tables, sorting and the other changes need the file saved and closed. If Excel is busy (a cell is being edited or a dialog is open), press Enter or Esc in Excel, or close the dialog, and try again.
- **Word MCP (`word/`) says a document can't be saved because it is open in Word:** Word locks the files it has open, so the file tools (`add_paragraph`, `search_and_replace`...) can't change them. Ask Claude to edit it live in Word: the `live_` tools work in the open window. `.doc`, `.docm`, `.rtf` and `.odt` files also need the `live_` tools.
- **Word MCP (`word/`) says Word is busy or did not answer:** a dialog box is open in Word (Save As, sign-in, "file in use"), or a menu is open. Close it and try again. Each Word call gives up after 30 seconds (90 for opening and saving), so Claude doesn't hang.
- **PowerPoint MCP (`powerpoint/`) says a presentation can't be saved because it is open in PowerPoint:** PowerPoint locks the files it has open, so `save_presentation` can't write them. Ask Claude to change it live in PowerPoint: the `live_` tools work in the open window. `.ppt`, `.potx`, `.ppsx` and `.odp` files also need the `live_` tools.
- **PowerPoint MCP (`powerpoint/`) says PowerPoint is busy or did not answer:** a dialog box is open in PowerPoint (Save As, sign-in, "file in use"), or a menu is open. Close it and try again. Each PowerPoint call gives up after 30 seconds (90 for opening, saving and reading a long presentation), so Claude doesn't hang.
- **ETABS MCP (`etabs/`) can't connect to ETABS:** ETABS must be open, and not started with "Run as administrator" (COM can't reach an elevated ETABS from Claude). If it still fails, ETABS's API may not be registered: run `RegisterETABS.exe` from the ETABS folder once as administrator.
- **ETABS MCP (`etabs/`) loses unsaved changes:** opening another model or starting a new one through the API may not ask about unsaved changes. Users should save first; the guide says so.
- **STAAD.Pro MCP (`staad/`) says a path is "outside the allowed directories":** the server only opens, creates, imports and exports files in the folders chosen at install. Add that drive (for example `D:\`) in Claude Desktop under Settings, Extensions, OpenSTAAD MCP Server, then start a new chat. The model already open in STAAD.Pro needs no allowed folder. Network (`\\server\share`) paths and `C:\Windows`, `Program Files` and `ProgramData` are always refused: open a network model in STAAD.Pro yourself, or copy it to a local drive.
- **STAAD.Pro MCP (`staad/`) says "Unable to connect to the extension server":** Windows 11 Smart App Control blocked older, unsigned releases of `openstaad-mcp.exe` (upstream issue #51). 26.0.2.41 is signed by Bentley. If it is still blocked, IT can allow the Bentley signer.
- **ZWCAD server doesn't start:** antivirus or app-control rules may block `python.exe` in `%LOCALAPPDATA%\Programs\ZWCAD-MCP`. Allow it, then run the setup again.
