@echo off
chcp 65001 > nul
setlocal
cd /d "%~dp0"
del /q version_info.txt 2>nul

if exist build rmdir /s /q build
if exist dist rmdir /s /q dist
for %%F in (*.spec) do del /q "%%~fF"

set "PYTHON_CMD="

if defined PYTHON_EXE (
  if exist "%PYTHON_EXE%" set PYTHON_CMD="%PYTHON_EXE%"
)

if not defined PYTHON_CMD (
  if exist "%~dp0.venv\Scripts\python.exe" set PYTHON_CMD="%~dp0.venv\Scripts\python.exe"
)

if not defined PYTHON_CMD (
  where python > nul 2>&1
  if %errorlevel%==0 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
  where py > nul 2>&1
  if %errorlevel%==0 set "PYTHON_CMD=py -3"
)

if not defined PYTHON_CMD (
  echo Python executable was not found.
  if not "%~1"=="--no-pause" pause
  exit /b 1
)

%PYTHON_CMD% ..\..\tools\generate_version_info.py --app-dir . --out version_info.txt
if errorlevel 1 (
    echo VersionInfo generation failed.
    if not "%~1"=="--no-pause" pause
    exit /b 1
)

%PYTHON_CMD% -m PyInstaller ^
  --noconfirm ^
  --clean ^
  --onefile ^
  --windowed ^
  --noconsole ^
  --name=DakeImage_iPhoneToPC ^
  --paths=..\..\00_core ^
  --icon=..\..\02_assets\dake_icon.ico ^
  --add-data "..\..\02_assets\dake_icon.ico;." ^
  --version-file version_info.txt ^
  --collect-all=qrcode ^
  --collect-submodules=qrcode ^
  --collect-data=qrcode ^
  --collect-all=pillow_heif ^
  main.py

set "BUILD_RESULT=%ERRORLEVEL%"
if not "%BUILD_RESULT%"=="0" (
  echo Build failed.
  if not "%~1"=="--no-pause" pause
  exit /b %BUILD_RESULT%
)

if not exist "dist\DakeImage_iPhoneToPC.exe" (
  echo Expected output dist\DakeImage_iPhoneToPC.exe was not found.
  if not "%~1"=="--no-pause" pause
  exit /b 1
)

echo.
echo Build complete: dist\DakeImage_iPhoneToPC.exe
if not "%~1"=="--no-pause" pause
exit /b 0
