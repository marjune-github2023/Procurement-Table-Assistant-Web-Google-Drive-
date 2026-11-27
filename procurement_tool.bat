@echo off
REM Procurement Automation Tool Launcher
cd /d "%~dp0"

if "%~1"=="" (
    python procurement_tool.py interactive
) else (
    python procurement_tool.py %*
)
