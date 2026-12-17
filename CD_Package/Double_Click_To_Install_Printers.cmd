@echo off
setlocal EnableExtensions

title CITS Printer Setup - Starting...
mode con: cols=64 lines=9 >nul 2>&1

set "CITS_PS_SCRIPT=%~dp0_System\Install-Printers.ps1"

if not exist "%CITS_PS_SCRIPT%" (
    echo Required setup files are missing from this DVD. Please contact CITS - chamara@sjp.ac.lk.
    pause
    exit /b 1
)

echo.
echo ==============================================================
echo   CITS Printer Setup - Starting, please wait...
echo ==============================================================
echo.
echo   Please click "Yes" if Windows asks for permission.
echo   Opening the printer setup window...

set "CITS_READY_FLAG=%TEMP%\cits_ready_%RANDOM%%RANDOM%.tmp"
type nul > "%CITS_READY_FLAG%" 2>nul

net session >nul 2>&1
if errorlevel 1 goto :elevate
start "" powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%CITS_PS_SCRIPT%" -ReadySignalFile "%CITS_READY_FLAG%"
goto :start_wait

:elevate
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$q = [char]34; $arg = '-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File ' + $q + $env:CITS_PS_SCRIPT + $q + ' -ReadySignalFile ' + $q + $env:CITS_READY_FLAG + $q; try { Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -Verb RunAs } catch { exit 1 }"
if errorlevel 1 (
    if exist "%CITS_READY_FLAG%" del /f /q "%CITS_READY_FLAG%" >nul 2>&1
    exit /b 1
)

:start_wait

set /a CITS_WAIT_COUNT=0
:wait_gui
if not exist "%CITS_READY_FLAG%" exit /b 0
if %CITS_WAIT_COUNT% geq 15 (
    del /f /q "%CITS_READY_FLAG%" >nul 2>&1
    exit /b 0
)
set /a CITS_WAIT_COUNT+=1
ping -n 2 127.0.0.1 >nul
goto :wait_gui
