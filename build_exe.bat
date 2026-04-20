@echo off
cd /d "%~dp0"
py -m PyInstaller --noconfirm --clean --onedir --noupx --windowed --name VerhinderungspflegeDesktop --icon assets\app_icon.ico --version-file exe_version_info.txt --add-data "assets\app_icon.ico;assets" --add-data "assets\app_icon.png;assets" app.py
if exist "%~dp0sign_release.ps1" powershell -ExecutionPolicy Bypass -File "%~dp0sign_release.ps1" -Targets ".\\dist\\VerhinderungspflegeDesktop\\VerhinderungspflegeDesktop.exe"
