@echo off
setlocal
cd /d "%~dp0"
set "DIST_DIR=dist"
set "WORK_DIR=build"

if not "%~1"=="" set "DIST_DIR=%~1"
if not "%~2"=="" set "WORK_DIR=%~2"

py -m PyInstaller --noconfirm --clean --onedir --noupx --windowed --distpath "%DIST_DIR%" --workpath "%WORK_DIR%" --name VerhinderungspflegeDesktop --icon assets\app_icon.ico --version-file exe_version_info.txt --add-data "assets\app_icon.ico;assets" --add-data "assets\app_icon.png;assets" app.py
if exist "%~dp0sign_release.ps1" powershell -ExecutionPolicy Bypass -File "%~dp0sign_release.ps1" -Targets ".\%DIST_DIR%\VerhinderungspflegeDesktop\VerhinderungspflegeDesktop.exe"
