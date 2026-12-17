# 基准 109 的后置：关掉本地 HTTP 服务进程
$conn = Get-NetTCPConnection -LocalPort 18761 -State Listen -ErrorAction SilentlyContinue
foreach ($c in $conn) { Stop-Process -Id $c.OwningProcess -Force -ErrorAction SilentlyContinue }
'dl server stopped'
