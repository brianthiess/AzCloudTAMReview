@echo off
title Cloud TAM Cadence Report
cd /d "%~dp0report-app"

if not exist "launch.py" (
    echo  ERROR: Could not find launch.py in the report-app folder.
    echo  Expected here: %~dp0report-app
    echo.
    pause
    exit /b 1
)

REM launch.py sets up the packages on first run (about a minute), then opens
REM the wizard and this window closes.
where py >nul 2>&1
if %errorlevel%==0 (
    py -3 launch.py %*
) else (
    where python >nul 2>&1
    if errorlevel 1 goto nopython
    python launch.py %*
)
if errorlevel 1 pause
exit /b

:nopython
echo  Python is not installed, or it isn't on PATH.
echo  Run "dependency Install.bat" once, or install Python from
echo  https://www.python.org/downloads/ and tick "Add python.exe to PATH".
echo.
pause
exit /b 1
