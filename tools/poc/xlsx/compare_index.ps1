# PoC: 2 つの本文インデックスの置き場（content_index.*.tsv の木）を、ファイルごとにバイト単位で比べる
#   .\tools\poc\xlsx\compare_index.ps1 -Expected <製品の store\content\<名前>> -Actual <ingest_poc.ps1 の -Out>
param ([Parameter(Mandatory)] [string]$Expected, [Parameter(Mandatory)] [string]$Actual)

$ErrorActionPreference = "Stop"
function listIndex([string]$dir) {
    $map = @{}
    foreach ($f in [IO.Directory]::EnumerateFiles($dir, "content_index.*.tsv", [IO.SearchOption]::AllDirectories)) { $map[$f.Substring($dir.Length).TrimStart('\')] = $f }
    return $map
}
$e = listIndex (Resolve-Path $Expected).Path
$a = listIndex (Resolve-Path $Actual).Path
$same = 0; $diff = New-Object System.Collections.Generic.List[string]
foreach ($k in ($e.Keys + $a.Keys | Sort-Object -Unique)) {
    if (-not $e.ContainsKey($k)) { $diff.Add("自前だけ: $k"); continue }
    if (-not $a.ContainsKey($k)) { $diff.Add("製品だけ: $k"); continue }
    $x = [IO.File]::ReadAllBytes($e[$k]); $y = [IO.File]::ReadAllBytes($a[$k])
    if ($x.Length -eq $y.Length -and [Linq.Enumerable]::SequenceEqual($x, $y)) { $same++; continue }
    # 最初に違う行を探す
    $tx = [Text.Encoding]::Unicode.GetString($x).Split("`n"); $ty = [Text.Encoding]::Unicode.GetString($y).Split("`n")
    $line = 0
    while ($line -lt [math]::Min($tx.Count, $ty.Count) -and $tx[$line] -ceq $ty[$line]) { $line++ }
    $ex = if ($line -lt $tx.Count) { $tx[$line] } else { "(無い)" }; $ac = if ($line -lt $ty.Count) { $ty[$line] } else { "(無い)" }
    $diff.Add("違う: $k（$($line + 1) 行目）`n    製品=[$($ex.Substring(0, [math]::Min(120, $ex.Length)))]`n    自前=[$($ac.Substring(0, [math]::Min(120, $ac.Length)))]")
}
Write-Output "同じ $same / 違い $($diff.Count)"
$diff | Select-Object -First 20
