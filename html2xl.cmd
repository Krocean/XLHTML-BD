@echo off
rem XLHTML-BD: drop HTML files (and, if you like, the Excel file they should go into) on this file,
rem or double-click it and pick them. The result opens in Excel.
setlocal
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\start.ps1" %*
echo.
pause
