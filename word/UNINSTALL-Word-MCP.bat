@echo off
title Remove Word MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-word-mcp.ps1'; & '.\uninstall-word-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
