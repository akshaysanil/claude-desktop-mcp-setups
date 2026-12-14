@echo off
title Remove Civil 3D MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-civil3d-mcp.ps1'; & '.\uninstall-civil3d-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
