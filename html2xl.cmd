@echo off
rem XLHTML-BD: drop HTML files (and, if you like, the Excel file they should go into) on this file,
rem or double-click it and pick them. The result opens in Excel.
rem Explorer puts quotes around a dropped path only when the path has a space. A path with an ampersand or a
rem caret and no space arrives here cut off or changed, so the command line this file was started with is
rem handed on as it is, and scripts\start.ps1 reads the dropped paths from it.
setlocal EnableDelayedExpansion
set "XLHTML_CMDLINE=!CMDCMDLINE!"
setlocal DisableDelayedExpansion
set "XLHTML_CMDFILE=%~f0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\start.ps1" %*
set XLHTML_RC=%ERRORLEVEL%
echo.
pause
rem 100 to 109: cmd.exe was started for this file alone. It ends here, so that what followed the ampersand of
rem a dropped path is not run as a command.
rem (set makes ERRORLEVEL 0 in a .cmd file: every other caller gets the exit code of the build back)
if %XLHTML_RC% GEQ 100 if %XLHTML_RC% LSS 110 goto own
exit /b %XLHTML_RC%
:own
set /a XLHTML_RC-=100
exit %XLHTML_RC%
