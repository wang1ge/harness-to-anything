@echo off
rem cmd wrapper for build.ps1: -ExecutionPolicy Bypass suppresses the security prompt.
rem Usage: scripts\build.cmd [-Test]
setlocal
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0build.ps1" %*
exit /b %ERRORLEVEL%
