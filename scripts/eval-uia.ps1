# Bare-UIA baseline driver (v2): each scenario launches its own app; only uia.* ops.
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
$repo = Split-Path -Parent $PSScriptRoot
Set-Location $repo
$env:HTA_APPS = (Resolve-Path 'src\Hta.Cli\bin\Debug\net10.0-windows\apps').Path
$hta = Join-Path $env:LOCALAPPDATA 'hta\bin\hta.exe'
if (-not (Test-Path $hta)) { $hta = Join-Path $repo 'src\Hta.Cli\bin\Debug\net10.0-windows\hta.exe' }

Get-Process notepad, msedge -ErrorAction SilentlyContinue | Where-Object { $_.Path -like 'C:\Windows\system32\notepad.exe' } | Stop-Process -Force -ErrorAction SilentlyContinue

function Invoke-Ops([string]$name, [string]$json) {
    $file = Join-Path $repo "artifacts\tmp\eval-$name.json"
    [IO.File]::WriteAllText($file, $json, (New-Object Text.UTF8Encoding($true)))
    $out = Join-Path $repo "artifacts\tmp\eval-$name.out.txt"
    & $hta run $file --json --allow-write --allow-destructive 2>&1 | Out-File -FilePath $out -Encoding utf8
    $raw = [IO.File]::ReadAllText($out)
    $i = $raw.IndexOf('{'); $j = $raw.LastIndexOf('}')
    if ($i -lt 0 -or $j -le $i) { throw "scenario $name produced no JSON" }
    $parsed = $raw.Substring($i, $j - $i + 1) | ConvertFrom-Json
    $tok = 0; $failed = 0; $steps = 0
    foreach ($r in $parsed.results) {
        $steps++
        $c = (ConvertTo-Json $r.data -Depth 12 -Compress).Length
        $tok += [int]($c / 2.5)
        if ($r.status -ne 'ok') { $failed++; Write-Host ("  FAIL {0}: {1}" -f $r.op, $r.error) }
    }
    $obj = [pscustomobject]@{ name = $name; steps = $steps; tokens = $tok; failed = $failed; ok = ($failed -eq 0) }
    Write-Host ("{0}: steps={1} tok={2} ok={3}" -f $obj.name, $obj.steps, $obj.tokens, $obj.ok)
    return $obj
}

$fx = Join-Path $repo 'artifacts\eval\fixtures'
New-Item -ItemType Directory -Force -Path $fx | Out-Null
$html = @'
<!doctype html><meta charset="utf-8"><title>HTA Eval Form</title>
<h1>Signup</h1>
<label>Name <input id="name" aria-label="Name"></label>
<label>Email <input id="email" aria-label="Email"></label>
<button id="go" onclick="document.getElementById('out').textContent='Thanks '+document.getElementById('name').value">Submit</button>
<p id="out">-</p>
'@
$htmlPath = Join-Path $fx 'form.html'
[IO.File]::WriteAllText($htmlPath, $html, (New-Object Text.UTF8Encoding($false)))
$htmlUrl = 'file:///' + ($htmlPath -replace '\\', '/')
$profileDir = Join-Path $fx 'edge-profile'

$results = New-Object System.Collections.ArrayList

$s1 = @'
[
 { "op": "uia.launch", "args": { "exe": "notepad.exe", "process": "notepad", "wait": 2500 } },
 { "op": "uia.tree", "args": { "process": "notepad", "depth": 2 } },
 { "op": "uia.find", "args": { "process": "notepad", "type": "Document" } },
 { "op": "uia.type", "args": { "process": "notepad", "type": "Document", "text": "eval uia baseline line one", "verify": "visible", "verify_timeout": 3000 } },
 { "op": "uia.wait", "args": { "process": "notepad", "type": "Document", "for": "text", "text": "baseline", "timeout": 3000 } },
 { "op": "uia.read", "args": { "process": "notepad", "type": "Document" } }
]
'@
[void]$results.Add((Invoke-Ops 's1-notepad' $s1))

$s2 = @'
[
 { "op": "uia.launch", "args": { "exe": "notepad.exe", "process": "notepad", "wait": 2500 } },
 { "op": "uia.type", "args": { "process": "notepad", "type": "Document", "text": "first version should be replaced", "verify": "visible", "verify_timeout": 3000 } },
 { "op": "uia.keys", "args": { "process": "notepad", "keys": "ctrl+a" } },
 { "op": "uia.type", "args": { "process": "notepad", "type": "Document", "text": "second version replaced whole text", "verify": "visible", "verify_timeout": 3000 } },
 { "op": "uia.wait", "args": { "process": "notepad", "type": "Document", "for": "text", "text": "second version", "timeout": 3000 } },
 { "op": "uia.read", "args": { "process": "notepad", "type": "Document" } }
]
'@
[void]$results.Add((Invoke-Ops 's2-replace' $s2))

$s3 = @'
[
 { "op": "uia.launch", "args": { "exe": "notepad.exe", "process": "notepad", "wait": 2500 } },
 { "op": "uia.type", "args": { "process": "notepad", "type": "Document", "text": "clipboard payload 42", "verify": "visible", "verify_timeout": 3000 } },
 { "op": "uia.keys", "args": { "process": "notepad", "keys": "ctrl+a" } },
 { "op": "uia.copy", "args": { "process": "notepad", "type": "Document" } },
 { "op": "uia.launch", "args": { "exe": "notepad.exe", "process": "notepad", "wait": 2500 } },
 { "op": "uia.keys", "args": { "process": "notepad", "keys": "ctrl+v" } },
 { "op": "uia.wait", "args": { "process": "notepad", "type": "Document", "for": "text", "text": "clipboard payload 42", "timeout": 4000 } },
 { "op": "uia.read", "args": { "process": "notepad", "type": "Document" } }
]
'@
[void]$results.Add((Invoke-Ops 's3-clipboard' $s3))

$s4 = @"
[
 { "op": "uia.launch", "args": { "exe": "msedge.exe", "args": "\"--user-data-dir=$($profileDir -replace '\\','\\') --no-first-run --app=$htmlUrl\"", "process": "msedge", "wait": 7000 } },
 { "op": "uia.tree", "args": { "process": "msedge", "title": "HTA Eval Form", "depth": 6 } },
 { "op": "uia.find", "args": { "process": "msedge", "title": "HTA Eval Form", "name": "Name", "type": "Edit" } },
 { "op": "uia.type", "args": { "process": "msedge", "title": "HTA Eval Form", "name": "Name", "type": "Edit", "text": "Alice", "verify": "text", "verify_timeout": 3000 } },
 { "op": "uia.click", "args": { "process": "msedge", "title": "HTA Eval Form", "name": "Submit", "type": "Button", "wait": 1500 } },
 { "op": "uia.wait", "args": { "process": "msedge", "title": "HTA Eval Form", "for": "text", "text": "Thanks Alice", "timeout": 5000 } }
]
"@
[void]$results.Add((Invoke-Ops 's4-browser' $s4))

Get-Process notepad -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Get-Process msedge -ErrorAction SilentlyContinue | Where-Object { $_.Path -like '*msedge.exe' } | Stop-Process -Force -ErrorAction SilentlyContinue

$summary = Join-Path $repo 'artifacts\eval\uia-baseline.json'
$results | ConvertTo-Json -Depth 4 | Set-Content -Path $summary -Encoding UTF8
Write-Host ("WROTE {0}" -f $summary)
