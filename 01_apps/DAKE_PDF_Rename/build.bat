@echo off
setlocal
cd /d "%~dp0"

rmdir /s /q build 2>nul
rmdir /s /q dist 2>nul
del /q *.spec 2>nul
del /q version_info.txt 2>nul

set "PYTHON_CMD=python"
if defined PYTHON_EXE set "PYTHON_CMD=%PYTHON_EXE%"

"%PYTHON_CMD%" ..\..\tools\generate_version_info.py --app-dir . --out version_info.txt
if errorlevel 1 (
    echo VersionInfo generation failed.
    if not "%~1"=="--no-pause" pause
    exit /b 1
)

"%PYTHON_CMD%" -m PyInstaller ^
--onefile ^
--windowed ^
--noconsole ^
--clean ^
--noconfirm ^
--paths=..\..\00_core ^
--icon=..\..\02_assets\dake_icon.ico ^
--add-data "..\..\02_assets\dake_icon.ico;." ^
--version-file version_info.txt ^
--collect-all=tkinterdnd2 ^
--exclude-module numpy ^
--exclude-module pandas ^
--exclude-module PIL ^
--exclude-module matplotlib ^
--exclude-module scipy ^
--exclude-module pypdf ^
--exclude-module fitz ^
--exclude-module pymupdf ^
--exclude-module pypdfium2 ^
--exclude-module pytest ^
--name DakePDF_Rename ^
main.py
set "BUILD_RESULT=%ERRORLEVEL%"
if not "%~1"=="--no-pause" pause
exit /b %BUILD_RESULT%
