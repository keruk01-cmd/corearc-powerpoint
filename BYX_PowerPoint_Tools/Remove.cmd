@echo off
setlocal
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install.ps1" -Remove
if errorlevel 1 (
  echo Removal did not finish. Check the message above.
  pause
  exit /b 1
)
pause
