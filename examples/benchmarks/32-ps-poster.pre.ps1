# 基准 32 的 pre 钩子：保证 Photoshop 已经在跑。
# 让 ps 适配器 attach（而不是自己拉起来），这样任务结束时不会把 PS Quit 掉，
# 后面 33 / 34 两条就能直接复用同一个实例，省掉每次 10–20 秒的冷启动。
$ErrorActionPreference = 'Stop'
$running = @(Get-Process -Name 'Photoshop' -ErrorAction SilentlyContinue).Count -gt 0
if ($running) { Write-Host '  32 pre: Photoshop 已在运行，直接复用'; return }
try {
    $app = New-Object -ComObject Photoshop.Application
    $null = $app.Version
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    Write-Host '  32 pre: 已通过 COM 拉起 Photoshop'
} catch {
    throw "32 pre: 拉不起 Photoshop：$($_.Exception.Message)"
}