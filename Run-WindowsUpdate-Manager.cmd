@echo off
setlocal

where.exe pwsh.exe >nul 2>&1
if errorlevel 1 (
  set "PS_EXE=powershell.exe"
) else (
  set "PS_EXE=pwsh.exe"
)

"%PS_EXE%" -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%~dp0WindowsUpdate-Manager.ps1" %*
set "exitCode=%ERRORLEVEL%"
if not "%exitCode%"=="0" echo Windows Update Manager exited with code %exitCode%.
echo.
pause
exit /b %exitCode%
