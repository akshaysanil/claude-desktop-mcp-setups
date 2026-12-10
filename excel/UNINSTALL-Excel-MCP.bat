@echo off
title Remove Excel MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-excel-mcp.ps1'; & '.\uninstall-excel-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
