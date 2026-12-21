@echo off
title Remove STAAD.Pro MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-staad-mcp.ps1'; & '.\uninstall-staad-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
