@echo off
cd /d "%~dp0"
powershell -ExecutionPolicy Bypass -File "%~dp0setup_local_signing.ps1"
powershell -ExecutionPolicy Bypass -File "%~dp0sign_release.ps1"
