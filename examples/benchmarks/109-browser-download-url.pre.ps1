# 基准 109 的前置：本地 HTTP 服务（后台进程，60 秒自退）+ 512 KiB 文件
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$dir = Join-Path $repo 'artifacts\tmp\browser-dl'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
$bytes = New-Object byte[] (512 * 1024)
for ($i = 0; $i -lt $bytes.Length; $i++) { $bytes[$i] = [byte](65 + ($i % 26)) }
[IO.File]::WriteAllBytes((Join-Path $dir 'blob.bin'), $bytes)

$server = Join-Path $repo 'artifacts\tmp\dl-server-109.ps1'
$script = @'
param([string]$File)
$listener = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 18761)
$listener.Start()
$deadline = (Get-Date).AddSeconds(60)
while ((Get-Date) -lt $deadline) {
    if ($listener.Pending()) {
        $client = $listener.AcceptTcpClient()
        $stream = $client.GetStream()
        $buf = New-Object byte[] 4096
        $null = $stream.Read($buf, 0, $buf.Length)
        $body = [IO.File]::ReadAllBytes($File)
        $head = "HTTP/1.1 200 OK`r`nContent-Type: application/octet-stream`r`nContent-Length: $($body.Length)`r`nContent-Disposition: attachment; filename=blob.bin`r`nConnection: close`r`n`r`n"
        $hb = [Text.Encoding]::ASCII.GetBytes($head)
        $stream.Write($hb, 0, $hb.Length)
        $stream.Write($body, 0, $body.Length)
        $stream.Flush()
        $client.Close()
    } else { Start-Sleep -Milliseconds 50 }
}
$listener.Stop()
'@
[IO.File]::WriteAllText($server, $script, (New-Object Text.UTF8Encoding($true)))
Start-Process -FilePath 'powershell.exe' -ArgumentList @('-NoProfile','-ExecutionPolicy','Bypass','-File', $server, '-File', (Join-Path $dir 'blob.bin')) -WindowStyle Hidden

$ready = $false
for ($i = 0; $i -lt 60; $i++) {
    if (Get-NetTCPConnection -LocalPort 18761 -State Listen -ErrorAction SilentlyContinue) { $ready = $true; break }
    Start-Sleep -Milliseconds 100
}
if (-not $ready) { throw '本地 HTTP 服务没起来' }
'dl server ready'
