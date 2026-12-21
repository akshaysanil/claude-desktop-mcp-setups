@echo off
title Remove ETABS MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-etabs-mcp.ps1'; & '.\uninstall-etabs-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
