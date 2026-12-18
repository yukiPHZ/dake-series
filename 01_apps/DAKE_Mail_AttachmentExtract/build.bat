@echo off
cd /d "%~dp0"
python ..\..\tools\generate_version_info.py --app . --out version_info.txt || exit /b 1
python -m PyInstaller --onefile --noconsole --clean --noconfirm ^
 --icon=..\..\02_assets\dake_icon.ico --add-data "..\..\02_assets\dake_icon.ico;." ^
 --version-file version_info.txt --name DakeMail_AttachmentExtract main.py
