# PoC: Excel を外した後の 1 冊あたりの時間の内訳を測る。
#   Cells   … C# 版でセルの本文を作る時間（XlsxFast.cs）
#   Objects … 製品の readXlsxObjectUnits（PowerShell。図形・コメント・ヘッダー/フッター）の時間
# 各ブックを -Repeat 回読み、中央値を出す。最後に、全部のブックを並列（-Threads 本）で読んだときの合計の時間も出す。
#   .\tools\poc\xlsx\measure_book.ps1 -Path tests\testdata\office\Excel
param (
    [Parameter(Mandatory)] [string]$Path,
    [int]$Repeat = 5,
    [int]$Threads = [Environment]::ProcessorCount,
    [int]$Rounds = 20
)

$ErrorActionPreference = "Stop"
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").Path
. "$repo\scripts\tebunko\indexer\indexer_lib.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ("PocXlsx.Reader" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
$item = Get-Item -LiteralPath $Path
$files = if ($item.PSIsContainer) { @(Get-ChildItem -LiteralPath $item.FullName -Recurse -File | Where-Object { $_.Extension -match '^\.(xlsx|xlsm)$' -and $_.Name -notlike '~$*' } | ForEach-Object { $_.FullName }) } else { @($item.FullName) }

function median([double[]]$values) { $s = @($values | Sort-Object); return $s[[int][math]::Floor($s.Count / 2)] }

$ok = New-Object System.Collections.Generic.List[string]
$totalCells = 0.0; $totalObjects = 0.0; $totalNeeded = 0.0; $needCount = 0
foreach ($f in $files) {
    $cells = @(); $objects = @(); $need = $false
    try {
        for ($i = 0; $i -lt $Repeat; $i++) {
            $sw = [Diagnostics.Stopwatch]::StartNew(); $book = [PocXlsx.Reader]::Export($f); $cells += $sw.Elapsed.TotalMilliseconds
            $need = $book.NeedsObjectReader
            $sw = [Diagnostics.Stopwatch]::StartNew(); $null = readXlsxObjectUnits $f; $objects += $sw.Elapsed.TotalMilliseconds
        }
    } catch { continue }
    $ok.Add($f)
    $c = median $cells; $o = median $objects
    $totalCells += $c; $totalObjects += $o
    if ($need) { $totalNeeded += $o; $needCount++ }
    Write-Output ("{0,-40} セル {1,8:N1} ms / 図形など {2,8:N1} ms / 図形などの読み手が要る {3}" -f [IO.Path]::GetFileName($f), $c, $o, $need)
}
Write-Output ("合計（中央値の和）: セル {0:N1} ms / 図形など いつも読むと {1:N1} ms・要るブックだけ読むと {2:N1} ms（{3} 冊）/ {4} 冊" -f $totalCells, $totalObjects, $totalNeeded, $needCount, $ok.Count)

# 並列: 全部のブックを $Rounds 回分、$Threads 本で読む（セルだけ）
$list = New-Object System.Collections.Generic.List[string]
for ($r = 0; $r -lt $Rounds; $r++) { $list.AddRange($ok) }
$arr = $list.ToArray()
foreach ($n in @(1, $Threads)) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    [PocXlsx.Bench]::Run($arr, $n)
    Write-Output ("セルだけ {0} 冊を {1} 本で: {2:N0} ms（1 冊 {3:N2} ms）" -f $arr.Count, $n, $sw.ElapsedMilliseconds, ($sw.ElapsedMilliseconds / $arr.Count))
}
