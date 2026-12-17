@echo off
rem cmd wrapper for hta: same arguments as hta itself.
rem Usage: scripts\hta.cmd run examples\excel-basic.json -w
setlocal
for %%i in ("%~dp0..") do set "REPO=%%~fi"

set "DOTNET_ROOT=%REPO%\.tools\dotnet"
set "DOTNET_CLI_HOME=%REPO%\.tools\dotnet-home"
set "NUGET_PACKAGES=%REPO%\.tools\nuget"
set "MSBUILDDISABLENODEREUSE=1"
rem Do NOT point TMP/TEMP into the repo: child apps (Excel, etc.) inherit them,
rem and Excel is picky about its temp dir (if it cannot write, it shows
rem "not enough memory or disk space" and hangs for a minute).
rem build.ps1 sets its own TMP when it needs the repo one.
if not defined HTA_HOME set "HTA_HOME=%REPO%\.tools\hta"
set "HTA_REPO=%REPO%"

set "BIN=%REPO%\src\Hta.Cli\bin\Debug\net10.0-windows"
if not exist "%BIN%\hta.exe" (
  echo not built yet, run scripts\build.cmd first 1>&2
  exit /b 1
)

rem Windows starts a process at the integrity level of its image FILE label. A
rem binary built inside a restricted (low-integrity) session is labelled Low, and Windows then
rem runs it at Low: Excel gets crippled (60s before a window exists) and writes
rem outside the repo are denied. Copy the app to a per-user folder first: this
rem shell is Medium, so the copy is Medium too. ~200KB per run.
set "RUN=%LOCALAPPDATA%\hta\bin"
if not exist "%RUN%" mkdir "%RUN%" >nul 2>&1
xcopy /Y /Q /I "%BIN%\*" "%RUN%\" >nul 2>&1
rem xcopy under the sandbox can fail and still report success, leaving an OLD
rem copy behind. Only trust the copy when it is byte-identical to this build;
rem otherwise run the fresh repo exe (Low label, but it is the right code).
set "HTA_EXE=%BIN%\hta.exe"
if not exist "%RUN%\hta.exe" goto :hta_ready
fc /b "%BIN%\hta.dll" "%RUN%\hta.dll" >nul 2>&1
if errorlevel 1 goto :hta_ready
set "HTA_EXE=%RUN%\hta.exe"
:hta_ready

rem hta always writes UTF-8. A console at 936 makes PowerShell decode it as GBK,
rem which turned Chinese JSON into mojibake. Switch the console codepage only.
chcp 65001 >nul 2>&1

"%HTA_EXE%" %*
exit /b %ERRORLEVEL%
