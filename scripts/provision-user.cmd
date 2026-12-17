@echo off
setlocal
rem Run once from an elevated PowerShell/cmd:
rem   .\scripts\provision-user.cmd
rem Copies the build output to ProgramData (drops the Low integrity label that
rem the sandboxed build left on the repo files) and then runs the
rem user-isolation provisioning step.
rem Uses a fresh directory each run: an earlier hung hta.exe may still hold a
rem previous copy's hta.exe, and robocopy silently skips locked files.
set "ROOT=%~dp0.."
set "SRC=%ROOT%\src\Hta.Cli\bin\Debug\net10.0-windows"
set "DST=%ProgramData%\hta\run%RANDOM%%RANDOM%"
set "APPS=%ROOT%\.tools\hta\apps"

if not exist "%SRC%\hta.exe" (
  echo [provision] missing build output: %SRC%\hta.exe
  exit /b 1
)

echo [provision] copy to %DST% ...
robocopy "%SRC%" "%DST%" /E /NFL /NDL /NJH /NJS /NP >nul
if errorlevel 8 (
  echo [provision] robocopy failed: %ERRORLEVEL%
  exit /b 1
)

echo [provision] running --provision-user clipboard ...
"%DST%\hta.exe" --provision-user clipboard --apps "%APPS%"
set "RC=%ERRORLEVEL%"
echo [provision] restarting scheduled task HTAWorker-clipboard ...
schtasks /End /TN HTAWorker-clipboard >nul 2>&1
schtasks /Run /TN HTAWorker-clipboard >nul 2>&1
echo [provision] exit=%RC%
echo [provision] output dir: %DST%
exit /b %RC%