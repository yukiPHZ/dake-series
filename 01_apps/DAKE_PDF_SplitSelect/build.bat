@echo off
setlocal
cd /d "%~dp0"

rem Set PYTHON_EXE to use an existing verified interpreter.
set "PYTHON_ARGS="
set "APP_NAME=DakePDF_Split_Select"
set "ENTRY_FILE=main.py"
set "OUTPUT_EXE=dist\%APP_NAME%.exe"

if not defined PYTHON_EXE (
  if exist "%~dp0.venv\Scripts\python.exe" (
    set "PYTHON_EXE=%~dp0.venv\Scripts\python.exe"
  )
)

if not defined PYTHON_EXE (
  where python >nul 2>nul
  if not errorlevel 1 (
    set "PYTHON_EXE=python"
  )
)

if not defined PYTHON_EXE (
  where py >nul 2>nul
  if not errorlevel 1 (
    set "PYTHON_EXE=py"
    set "PYTHON_ARGS=-3"
  )
)

if not defined PYTHON_EXE goto :python_missing
if not exist "%ENTRY_FILE%" goto :entry_missing

call :run "%PYTHON_EXE%" %PYTHON_ARGS% ..\..\tools\generate_version_info.py --app-dir . --out version_info.txt
if errorlevel 1 goto :fail

rem The installed pypdfium2 hook collects the PDFium binary; keep the DnD collect.
call :run "%PYTHON_EXE%" %PYTHON_ARGS% -m PyInstaller --noconfirm --clean --onefile --windowed --noconsole --name=DakePDF_Split_Select --paths=..\..\00_core --icon=..\..\02_assets\dake_icon.ico --add-data "..\..\02_assets\dake_icon.ico;." --add-data "THIRD_PARTY_NOTICES.txt;." --add-data "third_party_licenses;third_party_licenses" --version-file version_info.txt --collect-all=tkinterdnd2 --exclude-module numpy --exclude-module pandas --exclude-module PIL --exclude-module matplotlib --exclude-module scipy --exclude-module fitz --exclude-module pymupdf --exclude-module pytest "%ENTRY_FILE%"
if errorlevel 1 goto :fail

if not exist "%OUTPUT_EXE%" goto :output_missing
rem Keep readable license texts for the distribution ZIP; the EXE also embeds them.
copy /Y THIRD_PARTY_NOTICES.txt "dist\THIRD_PARTY_NOTICES.txt" >nul
if errorlevel 1 goto :fail
xcopy /E /I /Y "third_party_licenses" "dist\third_party_licenses" >nul
if errorlevel 1 goto :fail

echo.
echo Build completed.
echo Output: %OUTPUT_EXE%
if not "%~1"=="--no-pause" pause
exit /b 0

:python_missing
echo.
echo Python 3 was not found.
echo Install Python or create .venv in this folder.
if not "%~1"=="--no-pause" pause
exit /b 1

:entry_missing
echo.
echo Entry file was not found.
echo Expected: %ENTRY_FILE%
if not "%~1"=="--no-pause" pause
exit /b 1

:run
echo.
echo [RUN] %*
%*
exit /b %errorlevel%

:fail
echo.
echo Build failed.
if not "%~1"=="--no-pause" pause
exit /b 1

:output_missing
echo.
echo Build finished but the exe was not found.
echo Expected: %OUTPUT_EXE%
if not "%~1"=="--no-pause" pause
exit /b 1
