@echo off
title Remove ZWCAD MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-zwcad-mcp.ps1'; & '.\uninstall-zwcad-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
