@echo off
chcp 65001 > nul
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
--name DakeFolder_OverviewRename ^
--paths=..\..\00_core ^
--icon=..\..\02_assets\dake_icon.ico ^
--version-file version_info.txt ^
--add-data "..\..\02_assets\dake_icon.ico;." ^
--add-data "THIRD_PARTY_NOTICES.txt;." ^
--add-data "third_party_licenses;third_party_licenses" ^
--collect-all=tkinterdnd2 ^
--exclude-module numpy ^
--exclude-module pandas ^
--exclude-module matplotlib ^
--exclude-module scipy ^
--exclude-module fitz ^
--exclude-module pymupdf ^
--exclude-module pypdf ^
--exclude-module pytest ^
main.py
set "BUILD_RESULT=%ERRORLEVEL%"
if not "%~1"=="--no-pause" pause
exit /b %BUILD_RESULT%
