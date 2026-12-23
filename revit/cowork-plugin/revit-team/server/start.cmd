@echo off
rem Starts the Revit MCP server of the revit-team plugin. Claude runs it through the plugin's .mcp.json.
rem stdout carries the MCP messages to Claude, so every message of this script goes to stderr.
rem First run: finds uv (from the Revit setup guide, or from another MCP setup on this PC), then
rem installs Python 3.12 and the server's packages, each checked by SHA-256, into
rem %LOCALAPPDATA%\Programs\RevitTeamMcp. Later runs start the server at once.
setlocal EnableExtensions
set "PLUGIN_VERSION=0.1.0"
set "HERE=%~dp0"
set "HOME_DIR=%LOCALAPPDATA%\Programs\RevitTeamMcp"
set "VENV=%HOME_DIR%\venv-%PLUGIN_VERSION%"
if exist "%VENV%\ready.txt" goto run

set "UV="
for /f "delims=" %%U in ('where uv.exe 2^>nul') do if not defined UV set "UV=%%U"
if not defined UV if exist "%USERPROFILE%\.local\bin\uv.exe" set "UV=%USERPROFILE%\.local\bin\uv.exe"
if not defined UV for /d %%D in ("%LOCALAPPDATA%\Programs\*Mcp") do if not defined UV if exist "%%~D\uv\uv.exe" set "UV=%%~D\uv\uv.exe"
if not defined UV goto no_uv

>&2 echo revit-team: first start. Installing Python 3.12 and the Revit server packages into %VENV% with %UV%
set "UV_NO_CONFIG=1"
set "UV_MANAGED_PYTHON=1"
set "UV_SYSTEM_CERTS=1"
set "UV_PYTHON_INSTALL_DIR=%HOME_DIR%\python"
set "UV_CACHE_DIR=%HOME_DIR%\uv-cache"
if exist "%VENV%" rd /s /q "%VENV%"
"%UV%" venv --quiet --no-project --python cpython-3.12-windows-x86_64-none "%VENV%" 1>&2
if errorlevel 1 goto failed
"%UV%" pip install --quiet --python "%VENV%\Scripts\python.exe" --require-hashes --only-binary :all: -r "%HERE%requirements.txt" 1>&2
if errorlevel 1 goto failed
>"%VENV%\ready.txt" echo installed
rd /s /q "%UV_CACHE_DIR%" 2>nul
>&2 echo revit-team: install finished.

:run
"%VENV%\Scripts\python.exe" -I "%HERE%revit_team_mcp.py"
exit /b %errorlevel%

:no_uv
>&2 echo revit-team: uv was not found. Install it as in Step 5 of the Revit setup guide, then quit and reopen Claude.
exit /b 1

:failed
>&2 echo revit-team: the install failed, see the messages above. Check the internet connection, then quit and reopen Claude.
rd /s /q "%UV_CACHE_DIR%" 2>nul
exit /b 1
