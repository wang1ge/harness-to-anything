@echo off
chcp 65001 >nul
REM UIA coverage probe. Run in a normal (Medium) PowerShell.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uia-probe.ps1" %*