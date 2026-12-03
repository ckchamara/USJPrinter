@echo off
setlocal EnableExtensions

set "CITS_PS_SCRIPT=%~dp0_System\Install-Printers.ps1"

if not exist "%CITS_PS_SCRIPT%" (
    echo Required setup files are missing from this CD. Please contact CITS.
    pause
    exit /b 1
)

net session >nul 2>&1
if %errorlevel% neq 0 (
    powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$q = [char]34; $arg = '-NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File ' + $q + $env:CITS_PS_SCRIPT + $q; Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -Verb RunAs"
    exit /b %errorlevel%
)

start "" powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0_System\Install-Printers.ps1"
exit /b 0
