@echo off
setlocal
cd /d "%~dp0"
title Build PDF Figure Tag to Excel
where py >nul 2>&1
if not errorlevel 1 (set "PY=py -3") else (
  where python >nul 2>&1
  if errorlevel 1 (
    echo Python is required on this build computer.
    pause
    exit /b 1
  )
  set "PY=python"
)
if not exist ".build_venv\Scripts\python.exe" (
  %PY% -m venv .build_venv
  if errorlevel 1 goto :failed
)
".build_venv\Scripts\python.exe" -m pip install --upgrade pip
if errorlevel 1 goto :failed
".build_venv\Scripts\python.exe" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 goto :failed
".build_venv\Scripts\pyinstaller.exe" --noconfirm --clean --onefile --console --name PDFFigureTagToExcel --add-data "frontend;frontend" --collect-all fitz --collect-all openpyxl --collect-all pypdf --collect-all PIL --collect-all uvicorn --collect-all fastapi --collect-all starlette --collect-all pydantic --collect-all multipart --hidden-import uvicorn.logging --hidden-import uvicorn.loops.auto --hidden-import uvicorn.protocols.http.auto --hidden-import uvicorn.lifespan.on --hidden-import python_multipart desktop_entry.py
if errorlevel 1 goto :failed
echo.
echo Build complete: dist\PDFFigureTagToExcel.exe
echo Test the EXE on Windows before sharing it with recipients.
pause
exit /b 0
:failed
echo Build failed. Review the errors above.
pause
exit /b 1
