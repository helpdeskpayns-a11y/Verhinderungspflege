@echo off
cd /d "%~dp0"
"C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer.iss
if exist "%~dp0sign_release.ps1" powershell -ExecutionPolicy Bypass -File "%~dp0sign_release.ps1" -Targets ".\\installer_output\\VerhinderungspflegeDesktopSetup.exe"
