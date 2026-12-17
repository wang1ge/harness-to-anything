@echo off
rem Watch Excel startup. Arguments are passed through to the ps1, e.g.:
rem   scripts\watch-excel-start.cmd
rem   scripts\watch-excel-start.cmd -Launch artifacts\demo.xlsx
rem   scripts\watch-excel-start.cmd -SelfTest
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0watch-excel-start.ps1" %*
exit /b %ERRORLEVEL%