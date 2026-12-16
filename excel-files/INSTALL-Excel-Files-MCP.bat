@echo off
title Excel Files MCP setup for Claude Desktop
cd /d "%~dp0"
if not exist "setup-excel-files-mcp.ps1" (
  echo setup-excel-files-mcp.ps1 was not found next to this file.
  echo Extract the whole ZIP to a folder first, then run this file again.
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\setup-excel-files-mcp.ps1'; & '.\setup-excel-files-mcp.ps1'; exit $LASTEXITCODE"
if errorlevel 1 (
  echo.
  echo Setup did not finish. For assistance, contact the person who shared this setup
  echo with you and send them a screenshot of this window.
)
echo.
pause
