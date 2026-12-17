# 全量验收：构建+单测 -> 打八个能力包 -> 每个包验签 -> 安装 -> 执行器自检 -> 工位预检 -> 全量基准 -> 列 op 清单。
# 必须在「普通 PowerShell」（Medium 完整性）里跑；Low 下 Word/PPT/UIA 会被拒。
#
#   .\scripts\verify-all.ps1                 全套（约 25–30 分钟，大头是 138 条基准）
#   .\scripts\verify-all.ps1 -SkipBench      不跑基准（约 4–6 分钟，改完代码先自查用）
#   .\scripts\verify-all.ps1 -SkipPackBuild  用 artifacts\packs 里现成的包，不重新打
#   .\scripts\verify-all.ps1 -AllowUnsigned  包没签名也继续装（开发期；默认要求签名）
#
# 每一关都记进 artifacts\bench\verify-all.log；最后一屏逐关列 exit code，任一关非 0 则整体退出 1。
[CmdletBinding()]
param(
    [switch]$SkipBench,
    [switch]$SkipPackBuild,
    [switch]$AllowUnsigned,
    [int]$BenchTimeoutSec = 360
)

$repo = Split-Path -Parent $PSScriptRoot
$env:HTA_APPS = Join-Path $repo 'artifacts\apps'
$env:TEMP = Join-Path $repo 'artifacts\tmp'
$env:TMP = $env:TEMP
$log = Join-Path $repo 'artifacts\bench\verify-all.log'
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $log) | Out-Null
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$OutputEncoding = [Text.UTF8Encoding]::new($false)
Remove-Item $log -ErrorAction SilentlyContinue

$script:steps = @()
function Say($m) {
  $line = "[{0:O}] {1}" -f (Get-Date), $m
  $line | Out-Host
  $line | Out-File -FilePath $log -Append -Encoding utf8
}
function Step([string]$name, [scriptblock]$body, [string]$hint) {
  Say "== $name"
  & $body 2>&1 | ForEach-Object { $_.ToString() } | Out-File -FilePath $log -Append -Encoding utf8
  $code = $LASTEXITCODE
  Get-Content $log -Tail 12 | Out-Host
  if ($code -ne 0) {
    Say "!! $name 失败 exit=$code"
    if ($hint) { Say "   $hint" }
  }
  $script:steps += [pscustomobject]@{ Name = $name; Exit = $code }
  return $code
}

Say "verify-all start（SkipBench=$SkipBench SkipPackBuild=$SkipPackBuild AllowUnsigned=$AllowUnsigned）"

# 1. 构建 + 零依赖单测。test.ps1 自己会 build，所以不单独再 build 一次。
$null = Step 'build + test' {
  & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'test.ps1')
} '单元测试没过就先别往下走：.\.tools\dotnet\dotnet.exe <tests dll> --filter 组名 单独复查'

# 2. 打八个包。
if (-not $SkipPackBuild) {
  $null = Step 'pack build' {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'pack.ps1')
  } '打包失败看 artifacts\bench\verify-all.log 里 pack build 那一段'
}

$packages = @(Get-ChildItem (Join-Path $repo 'artifacts\packs') -Filter *.htapkg -ErrorAction SilentlyContinue)
if ($packages.Count -eq 0) {
  Say '!! artifacts\packs 里一个 .htapkg 都没有：先不跳过 pack build，或手动跑 scripts\pack.ps1'
  $script:steps += [pscustomobject]@{ Name = 'package found'; Exit = 1 }
}

# 3. 每个包验签（签名 + 逐文件哈希）。开发期可以让没签名的包过，但要显式写 -AllowUnsigned。
$verifyFail = 0
foreach ($pkg in $packages) {
  Say "== verify $($pkg.BaseName)"
  & (Join-Path $PSScriptRoot 'hta.cmd') pack verify $pkg.FullName 2>&1 |
    ForEach-Object { $_.ToString() } | Out-File -FilePath $log -Append -Encoding utf8
  $code = $LASTEXITCODE
  if ($code -ne 0) {
    if ($AllowUnsigned) {
      Say "   （-AllowUnsigned：$($pkg.BaseName) 没有可用签名，继续）"
    }
    else {
      $verifyFail++
      Say "!! $($pkg.BaseName) 验签失败 exit=$code"
    }
  }
}
$script:steps += [pscustomobject]@{ Name = 'pack verify'; Exit = $(if ($verifyFail -eq 0) { 0 } else { 1 }) }

# 4. 装进仓库 artifacts\apps（--force 覆盖同 id 旧包）。
$installFail = 0
foreach ($pkg in $packages) {
  Say "== install $($pkg.BaseName)"
  $packArgs = @('pack', 'install', $pkg.FullName, '--force', '--allow-sandbox-change')
  if ($AllowUnsigned) { $packArgs += '--allow-unsigned' }
  & (Join-Path $PSScriptRoot 'hta.cmd') @packArgs 2>&1 |
    ForEach-Object { $_.ToString() } | Out-File -FilePath $log -Append -Encoding utf8
  if ($LASTEXITCODE -ne 0) {
    $installFail++
    Say "!! install $($pkg.BaseName) exit=$LASTEXITCODE"
  }
}
$script:steps += [pscustomobject]@{ Name = 'pack install'; Exit = $(if ($installFail -eq 0) { 0 } else { 1 }) }

# 5. 执行器自检 + 工位预检（锁屏 / Low 完整性 / 执行器不在都会在这一关暴露）。
#    -SkipBench 时这两关一并跳过：它们本来就是给基准兜底的，不跑基准就别拿它们卡人。
if ($SkipBench) {
  Say '== runner self-check / preflight（跳过：-SkipBench）'
}
else {
  $null = Step 'runner self-check' {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'runner-selfcheck.ps1')
  } '执行器没起：按 docs/runner.md 起好 HtaRunnerFx.exe 再重跑；只验代码可以加 -SkipBench'
  $null = Step 'runner preflight' {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'runner-preflight.ps1')
  } '锁屏 / Low 完整性 / 执行器不在，按上面提示处理后再跑'
}

# 6. 全量基准（5 套任务基准）。
if ($SkipBench) {
  Say '== bench（跳过：-SkipBench）'
}
else {
  $null = Step 'bench' {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'bench.ps1') -TimeoutSec $BenchTimeoutSec
  } '基准挂了先看 artifacts\bench 下最新一份 summary：单条失败会写清是哪个 op、哪条断言'
}

# 7. 列 op 清单（信息性，不计失败）。
Say '== hta apps'
& (Join-Path $PSScriptRoot 'hta.cmd') apps 2>&1 |
  ForEach-Object { $_.ToString() } | Out-File -FilePath $log -Append -Encoding utf8

$failed = @($script:steps | Where-Object { $_.Exit -ne 0 })
Say '== 总结'
foreach ($step in $script:steps) {
  $mark = if ($step.Exit -eq 0) { 'OK  ' } else { 'FAIL' }
  $line = "{0} {1,-22} exit={2}" -f $mark, $step.Name, $step.Exit
  $line | Out-Host
  $line | Out-File -FilePath $log -Append -Encoding utf8
}
Say ("done 通过 {0} / {1} 关；日志：{2}" -f ($script:steps.Count - $failed.Count), $script:steps.Count, $log)
if ($failed.Count -gt 0) { exit 1 }
exit 0
