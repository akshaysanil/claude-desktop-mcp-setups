@echo off
title Remove 3ds Max MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-3dsmax-mcp.ps1'; & '.\uninstall-3dsmax-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
