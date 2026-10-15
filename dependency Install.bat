@echo off
setlocal EnableExtensions
title Cloud Cost Dashboard - One-Time Installer

REM ===================================================================
REM  Double-click wrapper for the one-time installer.
REM  It launches the PowerShell installer with the right settings and
REM  lets PowerShell handle the admin (UAC) prompt.
REM
REM  Keep this file next to "Install-CloudDashboard.ps1" in the
REM  Dashboard-WebApp folder.
REM ===================================================================

cd /d "%~dp0"

if not exist "Install-CloudDashboard.ps1" (
    echo [ERROR] Install-CloudDashboard.ps1 was not found next to this file.
    echo         Keep both files together in the Dashboard-WebApp folder.
    echo.
    pause
    exit /b 1
)

echo.
echo Starting the one-time setup. Approve the Windows security prompt
echo (User Account Control) if it appears...
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-CloudDashboard.ps1"

endlocal
exit /b 0
