@echo off
title Remove Excel Files MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-excel-files-mcp.ps1'; & '.\uninstall-excel-files-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
