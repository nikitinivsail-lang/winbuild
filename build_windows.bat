@echo off
setlocal

REM Build script for Windows EXE (run this on Windows)
REM Place this file next to main.py and run it.

set "LOG=build_windows.log"
echo ==== BLS build started ==== > "%LOG%"

set "PY_CMD="
where py >nul 2>nul
if %errorlevel%==0 set "PY_CMD=py"
if not defined PY_CMD (
  where python >nul 2>nul
  if %errorlevel%==0 set "PY_CMD=python"
)

if not defined PY_CMD (
  echo Python launcher not found. Install Python from python.org >> "%LOG%"
  echo [ERROR] Python not found.
  echo Install Python (with PATH enabled), then rerun.
  pause
  exit /b 1
)

echo Using Python command: %PY_CMD% >> "%LOG%"
echo Using Python command: %PY_CMD%

%PY_CMD% -m pip install --upgrade pip >> "%LOG%" 2>&1
if errorlevel 1 goto :fail

%PY_CMD% -m pip install pyinstaller openpyxl >> "%LOG%" 2>&1
if errorlevel 1 goto :fail

%PY_CMD% -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --name BLS-Summary ^
  --collect-all openpyxl ^
  main.py >> "%LOG%" 2>&1
if errorlevel 1 goto :fail

echo.
echo Build complete: dist\BLS-Summary.exe
echo Full log: %LOG%
pause
exit /b 0

:fail
echo.
echo Build failed.
echo Full log: %LOG%
pause
exit /b 1
