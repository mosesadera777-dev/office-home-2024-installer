@echo off
title Install Office Home 2024
if exist "%~dp0Install-OfficeHome2024.ps1" goto run
echo.
echo   This file cannot work inside the ZIP. Please unpack the ZIP first:
echo.
echo   1. Close this window.
echo   2. Right-click the ZIP file and choose "Extract All", then "Extract".
echo   3. In the new folder, double-click "START HERE - Install Office" again.
echo.
pause
exit /b 1
:run
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-OfficeHome2024.ps1" %*
if errorlevel 1 pause
