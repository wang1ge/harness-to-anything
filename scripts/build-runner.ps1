# 构建常驻执行器 HtaRunnerFx.exe（.NET Framework，系统 csc 即可，不依赖 SDK）
#   产物：artifacts\runner\HtaRunnerFx.exe
#   注意：编译产物默认带调用方的完整性标签；从低完整性会话编译时，
#         要在中等完整性控制台里 icacls /setintegritylevel Medium 后才能驱动 Office/PS。
[CmdletBinding()]
param(
    [string]$OutDir = ""
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if (-not $OutDir) { $OutDir = Join-Path $root 'artifacts\runner' }
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$src = Join-Path $root 'src\Hta.Runner.Fx\Program.cs'
if (-not (Test-Path $src)) { throw "缺少源码：$src" }

$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) { $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
if (-not (Test-Path $csc)) { throw '找不到 csc.exe（需要 .NET Framework 4.x）' }

$exe = Join-Path $OutDir 'HtaRunnerFx.exe'
& $csc /nologo /target:exe /platform:anycpu /optimize+ "/out:$exe" $src
if ($LASTEXITCODE -ne 0) { throw "csc 失败：$LASTEXITCODE" }

Write-Host "已生成 $exe"
