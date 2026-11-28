# PoC: 図形・コメント・ヘッダー/フッターの読み手を、製品（readXlsxObjectUnits）と C# 版（XlsxObjects.cs）で比べる。場所と行が全部同じかを見る
#   .\tools\poc\xlsx\compare_objects.ps1 -Path <ブックかフォルダ>
param ([Parameter(Mandatory)] [string[]]$Path)

$ErrorActionPreference = "Stop"
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").Path
. "$repo\scripts\tebunko\indexer\indexer_lib.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ("PocXlsx.Objects" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs", "$PSScriptRoot\XlsxIngest.cs", "$PSScriptRoot\XlsxObjects.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
$files = foreach ($p in $Path) {
    $item = Get-Item -LiteralPath $p
    if ($item.PSIsContainer) { Get-ChildItem -LiteralPath $item.FullName -Recurse -File | Where-Object { $_.Extension -match '^\.(xlsx|xlsm)$' } | ForEach-Object { $_.FullName } } else { $item.FullName }
}
$same = 0; $diff = 0; $skip = 0; $withUnits = 0; $psMs = 0.0; $csMs = 0.0
foreach ($f in $files) {
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew(); $ps = readXlsxObjectUnits $f; $psMs += $sw.Elapsed.TotalMilliseconds
    } catch { $skip++; continue }
    $sw = [Diagnostics.Stopwatch]::StartNew(); $cs = [PocXlsx.Objects]::ReadUnits($f); $csMs += $sw.Elapsed.TotalMilliseconds
    $a = @(foreach ($k in $ps.Keys) { "<$k>"; @($ps[$k]) }) -join "`n"
    $b = @(foreach ($u in $cs) { "<$($u.Place)>"; @($u.Lines) }) -join "`n"
    if ($ps.Count -gt 0) { $withUnits++ }
    if ($a -ceq $b) { $same++; continue }
    $diff++
    Write-Output "違う: $f"
    $la = $a -split "`n"; $lb = $b -split "`n"
    for ($i = 0; $i -lt [math]::Max($la.Count, $lb.Count); $i++) {
        if ($la[$i] -cne $lb[$i]) { Write-Output "   $($i + 1) 行目`n     製品=[$($la[$i])]`n     C#  =[$($lb[$i])]"; break }
    }
}
Write-Output ("同じ {0} / 違う {1} / 読めずに飛ばした {2}（場所があったブック {3}）/ 製品 {4:N0} ms・C# {5:N0} ms" -f $same, $diff, $skip, $withUnits, $psMs, $csMs)
