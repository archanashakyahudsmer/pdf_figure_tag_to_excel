@echo off
setlocal
cd /d "%~dp0"
title PDF Figure Tag to Excel
where py >nul 2>&1
if not errorlevel 1 (
  py -3 launcher.py
  goto :done
)
where python >nul 2>&1
if not errorlevel 1 (
  python launcher.py
  goto :done
)
echo Python 3.10 or newer was not found.
echo Install Python from https://www.python.org/downloads/windows/ and run this file again.
pause
exit /b 1
:done
if errorlevel 1 pause
endlocal
