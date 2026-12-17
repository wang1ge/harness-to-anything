# 一行构建。所有会被写入的位置都指到仓库里，别让 MSBuild 去碰工作区外的目录。
#
#   .\scripts\build.ps1            只构建
#   .\scripts\build.ps1 -Test      构建并跑测试
#
# 为什么不直接 dotnet build：默认设置在两件事上会咬人，脚本替你处理了。
#   1) 构建状态（首次运行哨兵、NuGet 缓存、临时目录）默认写到 %USERPROFILE% 与 %TEMP%，
#      在受限环境里会被拒，MSBuild 还要卡很久才报 "Access to the path ... is denied"。
#      脚本把这些全部指到仓库的 .tools\ 下。
#   2) 默认开 MSBuild 子节点，在受限环境下会出现没有任何错误文本的静默失败，
#      必须 -m:1 -nodeReuse:false。
#
# SDK：优先用 .tools\dotnet（scripts\bootstrap.ps1 装好），没有就退回 PATH 上的 dotnet。
[CmdletBinding()]
param([switch]$Test)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot

$env:DOTNET_ROOT             = Join-Path $repo '.tools\dotnet'
$env:DOTNET_CLI_HOME         = Join-Path $repo '.tools\dotnet-home'
$env:NUGET_PACKAGES          = Join-Path $repo '.tools\nuget'
$env:MSBUILDDISABLENODEREUSE = '1'
$env:TMP                     = Join-Path $repo '.tools\tmps'
$env:TEMP                    = $env:TMP

foreach ($dir in @($env:TMP, $env:DOTNET_CLI_HOME, $env:NUGET_PACKAGES)) {
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
}

$dotnet = Join-Path $env:DOTNET_ROOT 'dotnet.exe'
if (-not (Test-Path $dotnet)) {
    $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
    if ($onPath) {
        $dotnet = $onPath.Source
        $env:DOTNET_ROOT = Split-Path -Parent $dotnet
        Write-Host ("== .tools 里没有 SDK，改用 PATH 上的 {0} ==" -f $dotnet) -ForegroundColor DarkGray
    } else {
        throw "没找到 .NET SDK：$dotnet`n装一个 .NET 10 SDK 到 PATH，或跑：python scripts\install_dotnet.py"
    }
}

$running = @(Get-Process hta -ErrorAction SilentlyContinue)
if ($running.Count -gt 0) {
    throw "还有 hta 进程在跑（pid $($running.Id -join ', ')），它锁着输出目录。先在 serve 窗口按 Ctrl+C，再构建。"
}

Write-Host '== 构建 hta ==' -ForegroundColor Cyan
& $dotnet build (Join-Path $repo 'src\Hta.Cli\Hta.Cli.csproj') -m:1 -nodeReuse:false
if ($LASTEXITCODE -ne 0) { throw "构建失败（exit=$LASTEXITCODE）" }

if ($Test) {
    Write-Host '== 构建测试 ==' -ForegroundColor Cyan
    & $dotnet build (Join-Path $repo 'tests\Hta.Tests\Hta.Tests.csproj') -m:1 -nodeReuse:false
    if ($LASTEXITCODE -ne 0) { throw "测试工程构建失败（exit=$LASTEXITCODE）" }

    Write-Host '== 跑测试 ==' -ForegroundColor Cyan
    & $dotnet (Join-Path $repo 'tests\Hta.Tests\bin\Debug\net10.0\Hta.Tests.dll')
    if ($LASTEXITCODE -ne 0) { throw "测试失败（exit=$LASTEXITCODE）" }
}

# 从 Low 沙箱里编出来的 exe 会带 Low 强制完整性标签，Windows 会把**从这里启动的进程**
# 也压到 Low（实测：Medium 终端里直接跑仓库的 hta.exe，doctor 报 integrity=Low）。
# 这里尽力把 exe 的标签提回 Medium；当前进程是 Low 时会失败，忽略即可——
# scripts\verify-browser.ps1 会自己复制一份干净副本再跑。
$relabeled = 0
# icacls 在 Low 进程中会往 stderr 写 "Access is denied"，而本脚本开头把
# $ErrorActionPreference 设成了 Stop——原生命令的 stderr 会被当成异常终止整条流程。
# 这段是尽力而为，先临时放宽，再恢复。
$prevEap = $ErrorActionPreference
$ErrorActionPreference = 'Continue'
try {
    foreach ($e in @(Get-ChildItem (Join-Path $repo 'src') -Recurse -Filter *.exe -File -ErrorAction SilentlyContinue)) {
        $info = (icacls $e.FullName 2>$null | Out-String)
        if ($info -notmatch 'Low Mandatory') { continue }
        icacls $e.FullName /setintegritylevel M 2>$null 1>$null
        if ($LASTEXITCODE -eq 0) { $relabeled++ }
    }
} catch {
    Write-Host ("== 重打完整性标签时出错（忽略）：{0} ==" -f $_.Exception.Message) -ForegroundColor DarkGray
} finally {
    $ErrorActionPreference = $prevEap
}
if ($relabeled -gt 0) { Write-Host ("== 把 {0} 个 exe 的完整性标签提回 Medium ==" -f $relabeled) -ForegroundColor DarkGray }

Write-Host '== 好了 ==' -ForegroundColor Green