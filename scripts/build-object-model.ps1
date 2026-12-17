# Build the embedded Excel object-model catalog from the TypeLibProbe dump.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\build-object-model.ps1
#
# Input : .tools\TypeLibProbe\object-model.json   (full dump, ~4.5 MB)
# Output: src\Hta.Excel\object-model.json         (pruned, ~0.9 MB, embedded resource)
#
# Pruning rules
#   1. Drop IUnknown / IDispatch plumbing members (QueryInterface, AddRef, ...).
#   2. Merge a property's get and put into one entry (`k`: get / put / get/put).
#   3. Keep enum constants as `k: const` with their numeric value in `r`
#      (XlChartType.xlColumnClustered = 51), so "柱状图" can resolve to a value.
#   4. Drop types that end up with no members.
#   5. Fold `_Name` / `IName` onto `Name` (Excel's typelib carries the same
#      members three times; keep the richest copy under the plain name).
#   6. Short keys (n/k/p/r) and compact JSON keep the assembly small.

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$source = Join-Path $repo '.tools\TypeLibProbe\object-model.json'
$target = Join-Path $repo 'src\Hta.Excel\object-model.json'

if (-not (Test-Path $source)) { throw "missing dump: $source (run the TypeLibProbe first)" }

$boiler = @(
    'QueryInterface', 'AddRef', 'Release', 'GetTypeInfoCount', 'GetTypeInfo',
    'GetIDsOfNames', 'Invoke', '_NewEnum'
)

# dispinterface 的 `[out, retval] VARIANT* RHS`：参数名没有信息量，返回值恒为 HRESULT。
# 折叠成「返回 variant」，比在签名里留一个 RHS 更有用。
function CleanParams($params) {
    $out = @()
    foreach ($p in $params) {
        if ([string]::IsNullOrWhiteSpace($p)) { continue }
        if ($p -eq 'RHS') { continue }
        $out += $p
    }
    return $out
}

function CleanReturn($returns) {
    switch ($returns) {
        '' { return '' }
        'VT_HRESULT' { return 'variant' }
        'VT_UI4' { return 'uint' }
        'VT_INT' { return 'int' }
        default { return $returns }
    }
}

$raw = Get-Content $source -Raw -Encoding UTF8 | ConvertFrom-Json

# name -> index of the best raw type for that normalized name
$best = @{}
$order = @()
foreach ($t in $raw.Types) {
    $n = $t.Name
    if ($n.StartsWith('_')) { $n = $n.Substring(1) }
    elseif ($n.StartsWith('I')) {
        $rest = $n.Substring(1)
        $counterpart = $false
        foreach ($o in $raw.Types) {
            if ($o.Name -eq $rest -or $o.Name -eq ('_' + $rest)) { $counterpart = $true; break }
        }
        if (-not $counterpart) { $n = $n } else { $n = $rest }
    }
    $t | Add-Member -NotePropertyName '__norm' -NotePropertyValue $n -Force
    $count = @($t.Members | Where-Object { $boiler -notcontains $_.Name }).Count
    if (-not $best.ContainsKey($n) -or $best[$n].Count -lt $count) {
        $best[$n] = @{ Type = $t; Count = $count }
    }
}

$typesOut = @()
foreach ($key in ($best.Keys | Sort-Object)) {
    $t = $best[$key].Type
    $members = @()
    $groups = $t.Members |
        Where-Object { $boiler -notcontains $_.Name } |
        Where-Object { $_.Name -notmatch '^_?Dummy[0-9]*$' } |
        Group-Object { $_.Name.TrimStart('_') } |
        Sort-Object Name
    foreach ($g in $groups) {
        if ([string]::IsNullOrWhiteSpace($g.Name)) { continue }

        # 同一个成员常常同时有 `_SaveAs` 和 `SaveAs`：优先用不带下划线的那个。
        $named = @($g.Group | Where-Object { $_.Name -eq $g.Name })
        $samples = if ($named.Count -gt 0) { $named } else { @($g.Group) }

        $methods = @($samples | Where-Object { $_.Kind -eq 'method' })
        if ($methods.Count -gt 0) {
            $m = $methods[0]
            $members += [ordered]@{ n = $g.Name; k = 'm'; p = (CleanParams $m.Params); r = (CleanReturn $m.Returns) }
            continue
        }

        # 枚举常量：没有参数，值放在 r 里（XlChartType.xlColumnClustered = 51）
        $consts = @($samples | Where-Object { $_.Kind -eq 'const' })
        if ($consts.Count -gt 0) {
            $members += [ordered]@{ n = $g.Name; k = 'const'; p = @(); r = [string]$consts[0].Returns }
            continue
        }
        $get = @($samples | Where-Object { $_.Kind -eq 'get' })
        $put = @($samples | Where-Object { $_.Kind -eq 'put' })
        $kind = if ($get.Count -gt 0 -and $put.Count -gt 0) { 'get/put' }
                elseif ($get.Count -gt 0) { 'get' }
                else { 'put' }
        $sample = if ($get.Count -gt 0) { $get[0] } else { $put[0] }
        $members += [ordered]@{ n = $g.Name; k = $kind; p = (CleanParams $sample.Params); r = (CleanReturn $sample.Returns) }
    }
    if ($members.Count -eq 0) { continue }
    $typesOut += [ordered]@{
        name    = $key
        kind    = $t.Kind
        members = $members
    }
}

$sorted = @($typesOut | Sort-Object { $_['name'] })
$out = [ordered]@{
    lib   = $raw.LibName
    path  = $raw.Path
    types = $sorted
}

$json = $out | ConvertTo-Json -Depth 8 -Compress
[System.IO.File]::WriteAllText($target, $json, (New-Object System.Text.UTF8Encoding($false)))

$memberCount = 0
foreach ($t in $sorted) { $memberCount += $t['members'].Count }
"types={0} members={1} bytes={2}" -f $sorted.Count, $memberCount, (Get-Item $target).Length