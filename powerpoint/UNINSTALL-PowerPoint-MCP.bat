@echo off
title Remove PowerPoint MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-powerpoint-mcp.ps1'; & '.\uninstall-powerpoint-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
