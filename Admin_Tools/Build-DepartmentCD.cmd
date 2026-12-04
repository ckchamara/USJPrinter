@echo off
setlocal EnableExtensions

set "CITS_BUILDER_PS=%~dp0Build-DepartmentCD.ps1"

if not exist "%CITS_BUILDER_PS%" (
    powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -Command "Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.MessageBox]::Show('Required file Build-DepartmentCD.ps1 was not found next to Build-DepartmentCD.cmd.', 'CITS DVD Builder - Error', [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null"
    exit /b 1
)

start "" powershell.exe -NoProfile -STA -WindowStyle Hidden -ExecutionPolicy Bypass -File "%~dp0Build-DepartmentCD.ps1"
exit /b 0
