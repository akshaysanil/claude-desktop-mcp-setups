@echo off
title Remove SketchUp MCP from Claude Desktop
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -Path '.\uninstall-sketchup-mcp.ps1'; & '.\uninstall-sketchup-mcp.ps1'; exit $LASTEXITCODE"
echo.
pause
