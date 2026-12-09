@echo off
rem Virginia Crash Map installer. Use "Install.bat /uninstall" to remove.
setlocal
set "PS1=%~dp0Install-VACrashMap.ps1"
if /i "%~1"=="/uninstall" (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%" -Uninstall
) else (
  powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
)
endlocal