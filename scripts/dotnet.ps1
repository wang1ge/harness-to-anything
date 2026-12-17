# 用工作区自带的 .NET SDK 执行命令，避免依赖系统安装、也避免写到用户目录外。
# 用法: pwsh scripts/dotnet.ps1 build hta.sln
$ErrorActionPreference = "Stop"

$root = Split-Path -Parent $PSScriptRoot
$tools = Join-Path $root ".tools"
$sdk = Join-Path $tools "dotnet"

if (-not (Test-Path (Join-Path $sdk "dotnet.exe"))) {
    throw "没找到 .NET SDK：$sdk。先运行 python .tools/install_dotnet.py"
}

$env:DOTNET_ROOT = $sdk
$env:DOTNET_CLI_HOME = Join-Path $tools "dotnet-home"
$env:NUGET_PACKAGES = Join-Path $tools "nuget"
$env:DOTNET_NOLOGO = "1"
$env:DOTNET_CLI_TELEMETRY_OPTOUT = "1"
$env:DOTNET_SKIP_FIRST_TIME_EXPERIENCE = "1"

& (Join-Path $sdk "dotnet.exe") @args
exit $LASTEXITCODE