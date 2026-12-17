# 只跑测试（可以只跑一组）。分包之后，改一个包通常只影响一个包，
# 不必每次都等全套 238 项。
#
#   .\scripts\test.ps1                   全套
#   .\scripts\test.ps1 excel             只跑名字里带 excel 的组
#   .\scripts\test.ps1 -Filter d1        同上，显式写参数名
#   .\scripts\test.ps1 -List             列出现在有哪些组
#   .\scripts\test.ps1 -NoBuild excel    不重新构建，直接跑（本地反复调时用）
#
# 组名用包含匹配、不分大小写；组 id 见 -List 输出（matrix、engine、browser、mcp ...）。
# 新用例写在 tests\Hta.Tests\Cases\*.cs，用 TestKit.Suite 注册，再在 Program.cs 的
# Suites 表里加一行即可。
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$Filter = "",
    [switch]$List,
    [switch]$NoBuild
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot

# 与 build.ps1 同一套：SDK 在仓库里，dotnet/msbuild 的写入位置都指到工作区内。
$env:DOTNET_ROOT             = Join-Path $repo '.tools\dotnet'
$env:DOTNET_CLI_HOME         = Join-Path $repo '.tools\dotnet-home'
$env:NUGET_PACKAGES          = Join-Path $repo '.tools\nuget'
$env:MSBUILDDISABLENODEREUSE = '1'
$env:TMP                     = Join-Path $repo '.tools\tmps'
$env:TEMP                    = $env:TMP

foreach ($dir in @($env:TMP, $env:DOTNET_CLI_HOME, $env:NUGET_PACKAGES)) {
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
}

# SDK：优先用 .tools\dotnet（scripts\bootstrap.ps1 装好），没有就退回 PATH 上的 dotnet。
if (-not (Test-Path (Join-Path $env:DOTNET_ROOT 'dotnet.exe'))) {
    $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
    if (-not $onPath) { throw "没找到 .NET SDK：装一个 .NET 10 SDK 到 PATH，或跑 python scripts\install_dotnet.py" }
    $env:DOTNET_ROOT = Split-Path -Parent $onPath.Source
}
$dotnet = Join-Path $env:DOTNET_ROOT 'dotnet.exe'


$project = Join-Path $repo 'tests\Hta.Tests\Hta.Tests.csproj'

if (-not $NoBuild) {
    Write-Host '== 构建测试 ==' -ForegroundColor Cyan
    & $dotnet build $project -m:1 -nodeReuse:false -v:q --nologo
    if ($LASTEXITCODE -ne 0) { throw "构建失败（exit=$LASTEXITCODE）" }
}

$dll = Join-Path $repo 'tests\Hta.Tests\bin\Debug\net10.0\Hta.Tests.dll'
if (-not (Test-Path $dll)) {
    throw "没找到 $dll，先不带 -NoBuild 跑一次"
}

$arguments = @()
if ($List) { $arguments += '--list' }
elseif ($Filter) { $arguments += @('--filter', $Filter) }

$watch = [Diagnostics.Stopwatch]::StartNew()
& $dotnet exec $dll @arguments
$code = $LASTEXITCODE
$watch.Stop()

Write-Host ("== 用时 {0:N1} 秒 ==" -f $watch.Elapsed.TotalSeconds) -ForegroundColor Cyan
exit $code
