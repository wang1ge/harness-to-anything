# 一次装好开发环境：把 .NET SDK 放进 .tools\（PATH 上已有 10.x 就跳过），然后构建。
#
#   .\scripts\bootstrap.ps1         只构建
#   .\scripts\bootstrap.ps1 -Test   构建并跑测试（第一次上手建议加）
#
# 想强制用系统 SDK：设 HTA_SKIP_SDK=1 再跑。
[CmdletBinding()]
param([switch]$Test)

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$sdk = Join-Path $repo '.tools\dotnet\dotnet.exe'

function Test-Sdk10([string]$exe) {
    if (-not $exe) { return $false }
    try {
        $v = & $exe --version 2>$null
        return ($LASTEXITCODE -eq 0) -and ("$v".Trim() -match '^10\.')
    } catch {
        return $false
    }
}

if ($env:HTA_SKIP_SDK -ne '1') {
    if (Test-Path $sdk) {
        Write-Host "== 用仓库里的 SDK：$sdk ==" -ForegroundColor DarkGray
    } else {
        $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
        if ($onPath -and (Test-Sdk10 $onPath.Source)) {
            Write-Host ("== 用 PATH 上的 .NET SDK {0} ==" -f (& $onPath.Source --version)) -ForegroundColor DarkGray
        } else {
            $python = Get-Command python -ErrorAction SilentlyContinue
            if (-not $python) { $python = Get-Command py -ErrorAction SilentlyContinue }
            if (-not $python) {
                throw "没找到 .NET 10 SDK，也没有 python 可以自动装。请二选一：`n  - 装 .NET 10 SDK（https://dotnet.microsoft.com/download）到 PATH`n  - 装 Python 3.9+ 后重跑本脚本"
            }
            Write-Host '== 下载 .NET 10 SDK 到 .tools\dotnet（约 200 MB，只需一次）==' -ForegroundColor Cyan
            & $python.Source (Join-Path $PSScriptRoot 'install_dotnet.py') 10.0
            if ($LASTEXITCODE -ne 0 -or -not (Test-Path $sdk)) { throw 'SDK 安装失败，看上面的输出' }
        }
    }
}

& (Join-Path $PSScriptRoot 'build.ps1') -Test:$Test