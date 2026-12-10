@echo off
rem ============================================================================
rem  Offline Office Suite - layout engine helper (start on demand)
rem  Listens on 127.0.0.1 only, no outbound network, idle auto-exit.
rem  Keep this window open while using the "Word batch page delete" module.
rem ============================================================================
setlocal
set "DIR=%~dp0"
set "PS1=%DIR%layout-engine-helper.ps1"
if not exist "%PS1%" set "PS1=%DIR%≈≈∞Ê“˝«Ê÷˙ ÷.ps1"
if not exist "%PS1%" for %%f in ("%DIR%*.ps1") do set "PS1=%%~ff"
if not exist "%PS1%" (
  echo helper script not found: %DIR%
  pause
  exit /b 1
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
echo.
echo helper stopped.
pause
