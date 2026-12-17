# hta 的短命令。省得每次都拼那串路径和环境变量。
#
#   .\scripts\hta.ps1 serve
#   .\scripts\hta.ps1 ping
#   .\scripts\hta.ps1 run examples\excel-basic.json -w --via-pipe
#
# 注意这里故意【不写】param 块和 [CmdletBinding()]：一旦变成高级脚本，PowerShell 会把
# -w 当成通用参数（-WarningAction / -WarningVariable）的缩写来解析，直接报
# "参数名称 w 具有二义性"。用 $args 原样透传最省事。

$repo = Split-Path -Parent $PSScriptRoot

# 客户端和服务端必须用同一个 HTA_HOME，否则会出现"找不到 token 文件"
$env:HTA_HOME = Join-Path $repo '.tools\hta'

$exe = Join-Path $repo 'src\Hta.Cli\bin\Debug\net10.0-windows\hta.exe'
if (-not (Test-Path $exe)) {
    throw "还没构建：$exe`n先跑：.\scripts\build.ps1"
}

& $exe @args
exit $LASTEXITCODE