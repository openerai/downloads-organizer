@echo off
setlocal
if not exist "%~dp0DownloadsOrganizer.ps1" (
    echo Extract the entire ZIP first. Missing DownloadsOrganizer.ps1
    pause
    exit /b 1
)
"%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe" -NoLogo -NoProfile -STA -ExecutionPolicy Bypass -File "%~dp0DownloadsOrganizer.ps1"
if errorlevel 1 (
    pause
    exit /b 1
)
