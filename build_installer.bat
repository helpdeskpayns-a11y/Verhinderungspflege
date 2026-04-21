@echo off
setlocal
cd /d "%~dp0"
set "SOURCE_DIR=%~dp0dist\VerhinderungspflegeDesktop"

if not "%~1"=="" set "SOURCE_DIR=%~f1"

"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" "/DMyAppSourceDir=%SOURCE_DIR%" installer.iss
if exist "%~dp0sign_release.ps1" powershell -ExecutionPolicy Bypass -File "%~dp0sign_release.ps1" -Targets ".\\installer_output\\VerhinderungspflegeDesktopSetup.exe"
