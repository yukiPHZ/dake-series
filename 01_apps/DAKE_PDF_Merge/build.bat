@echo off
chcp 65001 > nul
setlocal
cd /d "%~dp0"
del /q version_info.txt 2>nul

set "APP_NAME=DakePDF_Merge"
set "DIST_DIR=dist"
set "BUILD_DIR=build"
set "SPEC_FILE=%APP_NAME%.spec"
set "OUTPUT_EXE=%DIST_DIR%\%APP_NAME%.exe"
set "PYTHON_CMD=python"
if defined PYTHON_EXE set "PYTHON_CMD=%PYTHON_EXE%"

echo [1/3] Cleaning previous build artifacts...
if exist "%BUILD_DIR%" rmdir /s /q "%BUILD_DIR%"
if exist "%DIST_DIR%" rmdir /s /q "%DIST_DIR%"
if exist "%SPEC_FILE%" del /q "%SPEC_FILE%"
if exist "main.spec" del /q "main.spec"
if exist "DAKE_PDF_Merge.spec" del /q "DAKE_PDF_Merge.spec"

if exist "%BUILD_DIR%" goto :clean_error
if exist "%DIST_DIR%" goto :clean_error

echo [2/3] Building %APP_NAME%.exe...
"%PYTHON_CMD%" ..\..\tools\generate_version_info.py --app-dir . --out version_info.txt
if errorlevel 1 (
    echo VersionInfo generation failed.
    if not "%~1"=="--no-pause" pause
    exit /b 1
)

"%PYTHON_CMD%" -m PyInstaller --clean --noconfirm ^
 main.py ^
 --onefile ^
 --windowed ^
 --noconsole ^
 --name=DakePDF_Merge ^
 --paths=..\..\00_core ^
 --icon=..\..\02_assets\dake_icon.ico ^
 --version-file version_info.txt ^
 --add-data "..\..\02_assets\dake_icon.ico;." ^
 --add-data "THIRD_PARTY_NOTICES.txt;." ^
 --add-data "third_party_licenses;third_party_licenses" ^
 --collect-all=tkinterdnd2 ^
 --exclude-module fitz ^
 --exclude-module pymupdf ^
 --exclude-module PIL ^
 --exclude-module numpy ^
 --exclude-module pandas ^
 --exclude-module matplotlib ^
 --exclude-module scipy ^
 --exclude-module pytest
if errorlevel 1 goto :build_error

echo [3/3] Verifying output...
if exist "%OUTPUT_EXE%" goto :success

echo.
echo Build finished but %OUTPUT_EXE% was not found.
goto :build_error

:clean_error
echo.
echo Cleanup failed. A previous build folder or exe may still be in use.
if not "%~1"=="--no-pause" pause
exit /b 1

:build_error
echo.
echo Build failed.
echo Expected output: %OUTPUT_EXE%
if not "%~1"=="--no-pause" pause
exit /b 1

:success
echo.
echo Build success.
echo Output: %OUTPUT_EXE%
if not "%~1"=="--no-pause" pause
exit /b 0
