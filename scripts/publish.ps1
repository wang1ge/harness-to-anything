# 打一个能装到别的机器上的 hta 发布目录。
#
#   .\scripts\publish.ps1                    框架依赖（目标机要有 .NET 10 Desktop Runtime）
#   .\scripts\publish.ps1 -SelfContained     自带运行时（会去 NuGet 拿 runtime pack，离线会失败）
#   .\scripts\publish.ps1 -Out D:\tmp\hta    指定输出目录
#
# 发布目录 = CLI 的 5 个文件 + apps\<id>\ 下的 7 个应用包（不签名，随 CLI 一起分发）。
# 产物是一个目录，不是安装包；装到本机用：
#   .\scripts\hta.cmd install --source artifacts\dist\hta-<版本>-win-x64
[CmdletBinding()]
param(
    [string]$Out = '',
    [switch]$SelfContained
)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot

# 与 scripts\build.ps1 同一套环境变量：SDK 在仓库里，别让 MSBuild 碰工作区外。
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


$running = @(Get-Process hta -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
    throw "还有 hta 进程在跑（pid $($running.Id -join ', ')），它锁着输出目录。先在 serve 窗口按 Ctrl+C，再发布。"
}

$csproj = Join-Path $repo 'src\Hta.Cli\Hta.Cli.csproj'
$version = @(([xml](Get-Content $csproj -Raw -Encoding UTF8)).Project.PropertyGroup.Version |
    Where-Object { $_ }) | Select-Object -First 1
if (-not $version) { $version = '0.0.0' }

if (-not $Out) { $Out = Join-Path $repo "artifacts\dist\hta-$version-win-x64" }
if (Test-Path $Out) { Remove-Item $Out -Recurse -Force }
New-Item -ItemType Directory -Force -Path $Out | Out-Null

Write-Host "== 发布 hta $version（$(if ($SelfContained) { '自带运行时' } else { '框架依赖' })）==" -ForegroundColor Cyan
& $dotnet publish $csproj -c Release -r win-x64 `
    --self-contained $($SelfContained.IsPresent.ToString().ToLower()) `
    -p:PublishSingleFile=false -p:DebugType=none -o $Out -m:1 -nodeReuse:false
if ($LASTEXITCODE -ne 0) { throw "发布失败（exit=$LASTEXITCODE）" }

# 应用包一起带走：发布目录是「CLI + apps\<id>\」，hta install 会把 apps 搬到 %LOCALAPPDATA%\hta\apps。
# 包不签名——它们随发布者自己的 CLI 分发，用户那边不走 hta pack install 的验签路径。
$packScript = Join-Path $PSScriptRoot 'pack.ps1'
Write-Host '== 打应用包（不签名，随发布目录一起分发）==' -ForegroundColor Cyan
& powershell -NoProfile -ExecutionPolicy Bypass -File $packScript -Release -NoSign
if ($LASTEXITCODE -ne 0) { throw "应用包构建失败（exit=$LASTEXITCODE）" }
$appsSrc = Join-Path $repo 'src\Hta.Cli\bin\Release\net10.0-windows\apps'
if (-not (Test-Path $appsSrc)) { throw "没有应用包目录：$appsSrc（scripts\pack.ps1 没成功？）" }
$appsDst = Join-Path $Out 'apps'
if (Test-Path $appsDst) { Remove-Item $appsDst -Recurse -Force }
Copy-Item $appsSrc $appsDst -Recurse -Force

$files = @(Get-ChildItem $Out -Recurse -File)
if (-not (Test-Path (Join-Path $Out 'hta.dll'))) { throw "发布目录里没有 hta.dll：$Out" }
$packs = @(Get-ChildItem $appsDst -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'hta.app.json') })
if ($packs.Count -eq 0) { throw "应用包目录是空的：$appsDst" }
$size = [math]::Round((($files | Measure-Object -Property Length -Sum).Sum / 1MB), 1)

Write-Host "== 好了：$Out（$($files.Count) 个文件 / $($packs.Count) 个应用包，$size MB）==" -ForegroundColor Green
Write-Host "   装到本机：.\scripts\hta.cmd install --source `"$Out`""
Write-Host "   核对安装：.\scripts\hta.cmd install --verify"
if (-not $SelfContained) {
    Write-Host '   目标机需要 .NET 10 Desktop Runtime；要免依赖就用 -SelfContained 重打一次。' -ForegroundColor DarkGray
}
