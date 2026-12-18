# Build every app package into apps\<id>\ next to hta.exe and into artifacts\packs\*.htapkg.
# Usage: powershell -ExecutionPolicy Bypass -File scripts\pack.ps1 [-Release] [-NoSign]
#   -NoSign  只打包不签名（照样压出 artifacts\packs\*.htapkg）：CI 与发布走这条路，
#            包随 CLI 一起装，用户那边不验签。
$ErrorActionPreference = 'Stop'

$repo = Split-Path -Parent $PSScriptRoot
$configuration = if ($args -contains '-Release') { 'Release' } else { 'Debug' }
$noSign = $args -contains '-NoSign'
$dotnet = Join-Path $repo '.tools\dotnet\dotnet.exe'

$env:DOTNET_ROOT = Join-Path $repo '.tools\dotnet'
$env:DOTNET_CLI_HOME = Join-Path $repo '.tools\dotnet-home'
$env:NUGET_PACKAGES = Join-Path $repo '.tools\nuget'
$env:TMP = Join-Path $repo '.tools\tmps'
$env:TEMP = $env:TMP
$env:MSBUILDDISABLENODEREUSE = '1'

# SDK：优先用 .tools\dotnet（scripts\bootstrap.ps1 装好），没有就退回 PATH 上的 dotnet。
if (-not (Test-Path (Join-Path $env:DOTNET_ROOT 'dotnet.exe'))) {
    $onPath = Get-Command dotnet -ErrorAction SilentlyContinue
    if (-not $onPath) { throw "没找到 .NET SDK：装一个 .NET 10 SDK 到 PATH，或跑 python scripts\install_dotnet.py" }
    $env:DOTNET_ROOT = Split-Path -Parent $onPath.Source
}
$dotnet = Join-Path $env:DOTNET_ROOT 'dotnet.exe'


$cliOut = Join-Path $repo "src\Hta.Cli\bin\$configuration\net10.0-windows"
$appsOut = Join-Path $cliOut 'apps'
$artifactDir = Join-Path $repo 'artifacts\packs'
New-Item -ItemType Directory -Force -Path $appsOut, $artifactDir | Out-Null

$apps = @(
    @{ id = 'excel';     name = 'Excel';        layer = 'L0'; dir = 'Hta.Excel';         entry = 'Hta.Excel.dll';         version = '0.1.0'; desc = 'Excel COM adapter (25 ops)'; caps = @('com','fs','process') },
    @{ id = 'word';      name = 'Word';         layer = 'L0'; dir = 'Hta.Word';          entry = 'Hta.Word.dll';          version = '0.1.0'; desc = 'Word COM adapter (8 ops)'; caps = @('com','fs','process') },
    @{ id = 'ppt';       name = 'PowerPoint';   layer = 'L0'; dir = 'Hta.Ppt';           entry = 'Hta.Ppt.dll';           version = '0.1.0'; desc = 'PowerPoint COM adapter (8 ops)'; caps = @('com','fs','process') },
    @{ id = 'uia';       name = 'Universal UIA'; layer = 'L1'; dir = 'Hta.Uia';          entry = 'Hta.Uia.dll';           version = '0.1.0'; desc = 'UIA adapter (11 ops)'; caps = @('uia','clipboard','input','process') },
    @{ id = 'clipboard'; name = 'Clipboard';    layer = 'L0'; dir = 'Hta.Clipboard';     entry = 'Hta.Clipboard.dll';     version = '0.1.0'; desc = 'Clipboard adapter (2 ops)'; caps = @('clipboard'); sandbox = 'strict' },
    @{ id = 'browser';   name = 'Browser (CDP)'; layer = 'L0'; dir = 'Hta.Browser';      entry = 'Hta.Browser.dll';       version = '0.1.0'; desc = 'Browser CDP adapter (17 ops)'; caps = @('process','net','fs') },
    @{ id = 'ps';        name = 'Photoshop';    layer = 'L0'; dir = 'Hta.Photoshop';    entry = 'Hta.Photoshop.dll';     version = '0.1.0'; desc = 'Photoshop COM adapter (18 ops)'; caps = @('com','fs','process') }
)

foreach ($app in $apps) {
    $proj = Join-Path $repo "src\$($app.dir)\$($app.dir).csproj"
    Write-Host "[pack] building $($app.id)"
    $build = & $dotnet build $proj -c $configuration -m:1 -v q -nologo -nodeReuse:false 2>&1
    if ($LASTEXITCODE -ne 0) {
        $build | ForEach-Object { $_.ToString() } | Out-Host
        throw "build failed: $($app.id)"
    }
    if ($LASTEXITCODE -ne 0) { throw "build failed: $($app.id)" }

    $binRoot = Join-Path $repo "src\$($app.dir)\bin\$configuration"
    $bin = Get-ChildItem $binRoot -Directory | Select-Object -First 1
    if (-not $bin) { throw "no build output for $($app.id)" }

    $target = Join-Path $appsOut $app.id
    if (Test-Path $target) { Remove-Item $target -Recurse -Force }
    New-Item -ItemType Directory -Force -Path $target | Out-Null

    # Adapter dll + its own deps. Hta.Core stays with the host (shared contract type).
    Get-ChildItem $bin.FullName -Filter *.dll |
        Where-Object { $_.Name -ne 'Hta.Core.dll' } |
        Copy-Item -Destination $target

    # 能力包清单也放进包里：宿主不启动进程就能列出 op
    $packSrc = Join-Path $repo "src\$($app.dir)\pack.json"
    if (Test-Path $packSrc) { Copy-Item $packSrc (Join-Path $target 'pack.json') }

    $manifest = [ordered]@{
        id          = $app.id
        name        = $app.name
        layer       = $app.layer
        version     = $app.version
        entry       = $app.entry
        description = $app.desc
        isolation   = 'process'
        sandbox     = if ($app.ContainsKey('sandbox')) { $app.sandbox } else { 'normal' }
        pack        = 'pack.json'
        capabilities = $app.caps
        assets      = @()
    }
    $manifestJson = $manifest | ConvertTo-Json -Depth 5
    [IO.File]::WriteAllText((Join-Path $target 'hta.app.json'), $manifestJson, (New-Object Text.UTF8Encoding($false)))

    # 签名：开发期用 keys\dev.pk8（没有就生成一次）。信任列表由开发者一次性 `hta pack trust` 建立。
    # 签名要用 Medium 完整性的 hta（仓库构建出的 exe 带 Low 标签，写不了 keys）；优先用 hta.cmd 的副本
    # -NoSign 时整段跳过：发布目录里的包随 CLI 一起装，用户那边不验签，省掉「发布者的开发密钥」这一环。
    if (-not $noSign) {
        $la = $env:LOCALAPPDATA
        if ([string]::IsNullOrWhiteSpace($la)) { $la = Join-Path $env:USERPROFILE 'AppData\Local' }
        $hta = Join-Path $la 'hta\bin\hta.exe'
        if (-not (Test-Path $hta)) { $hta = Join-Path $repo "src\Hta.Cli\bin\$configuration\net10.0-windows\hta.exe" }
        if (-not (Test-Path $hta)) { throw "先构建 CLI（scripts\build.cmd）再打包：$hta" }
        # 私钥目录跟着 HTA_HOME 走（执行器会把 HTA_HOME 指到仓库 .tools\hta，密钥通常还在 %LOCALAPPDATA%\hta\keys）
        $htaHome = $env:HTA_HOME
        if ([string]::IsNullOrWhiteSpace($htaHome)) { $htaHome = Join-Path $la 'hta' }
        $keyDir = Join-Path $htaHome 'keys'
        New-Item -ItemType Directory -Force -Path $keyDir | Out-Null
        if (-not (Test-Path (Join-Path $keyDir 'dev.pk8'))) {
            $donor = Join-Path $la 'hta\keys'
            if (Test-Path (Join-Path $donor 'dev.pk8')) {
                Copy-Item (Join-Path $donor 'dev.pk8') $keyDir -Force
                Copy-Item (Join-Path $donor 'dev.pub') $keyDir -Force
                Write-Host "[pack] 复用 $donor 的开发密钥（$htaHome 里没有）"
            }
        }
        # 在 Low 完整性会话里跑时，hta.exe 会往 stderr 打一行「当前进程是低完整性」警告；
        # PowerShell 把原生命令的 stderr 当错误记录，$ErrorActionPreference='Stop' 会直接终止打包。
        # 这里只放宽这一段：真正的失败仍然靠 $LASTEXITCODE 抛。
        $savedEap = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        try {
            if (-not (Test-Path (Join-Path $keyDir 'dev.pk8'))) { & $hta pack keygen --name dev | Out-Null }
            $devPub = Join-Path $keyDir 'dev.pub'
            if (Test-Path $devPub) { & $hta pack trust $devPub *> $null }
            & $hta pack sign $target | Out-Null
            if ($LASTEXITCODE -ne 0) { throw "sign failed: $($app.id)" }
        }
        finally {
            $ErrorActionPreference = $savedEap
        }
    }
    if ($noSign) {
        Write-Host "[pack] $($app.id) -> $target（未签名）"
    }
    $zip = Join-Path $artifactDir "$($app.id)-$($app.version).htapkg"
    $tmpZip = [IO.Path]::ChangeExtension($zip, '.zip')
    if (Test-Path $zip) { Remove-Item $zip -Force }
    if (Test-Path $tmpZip) { Remove-Item $tmpZip -Force }
    Compress-Archive -Path (Join-Path $target '*') -DestinationPath $tmpZip
    Move-Item $tmpZip $zip
    Write-Host "[pack] $($app.id) -> $target  ($([math]::Round((Get-Item $zip).Length / 1KB)) KB)"
}

Write-Host "done: $appsOut"