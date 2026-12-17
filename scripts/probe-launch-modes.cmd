@echo off
rem Times three ways of starting Excel. Usage: scripts\probe-launch-modes.cmd [file]
setlocal
for %%i in ("%~dp0..") do set "REPO=%%~fi"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0probe-launch-modes.ps1" %*
exit /b %ERRORLEVEL%