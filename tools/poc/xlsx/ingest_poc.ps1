# PoC: .xlsx・.xlsm のフォルダを、C# の取り込み（XlsxIngest.cs）で本文インデックスのファイルにする。時間を段階ごとに出す。
# 図形などの読み手が要るブックだけ、製品の readXlsxObjectUnits（PowerShell）を呼ぶ。
#   .\tools\poc\xlsx\ingest_poc.ps1 -Source <対象のフォルダ> -Out <置き場>\<インデックス名> [-Threads 4]
# 結果は、今の製品が作った store\content\<インデックス名> と compare_index.ps1 で比べる。
param (
    [Parameter(Mandatory)] [string]$Source,
    [Parameter(Mandatory)] [string]$Out,
    [int]$Threads = [Environment]::ProcessorCount,
    [switch]$ObjectsInPowerShell
)

$ErrorActionPreference = "Stop"
$total = [Diagnostics.Stopwatch]::StartNew()
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").Path
$sw = [Diagnostics.Stopwatch]::StartNew()
# 製品の図形などの読み手（PowerShell）を使うときだけ、製品のスクリプトを読み込む
if ($ObjectsInPowerShell) { . "$repo\scripts\tebunko\indexer\indexer_lib.ps1" }
$tLoad = $sw.ElapsedMilliseconds
$sw.Restart()
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ("PocXlsx.Ingest" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs", "$PSScriptRoot\XlsxIngest.cs", "$PSScriptRoot\XlsxObjects.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
$tCompile = $sw.ElapsedMilliseconds

$sw.Restart()
$root = (Resolve-Path -LiteralPath $Source).Path
$files = [string[]]@([IO.Directory]::EnumerateFiles($root, "*", [IO.SearchOption]::AllDirectories) | Where-Object { $_ -match '\.(xlsx|xlsm)$' -and [IO.Path]::GetFileName($_) -notlike '~$*' } | Sort-Object)
$tCrawl = $sw.ElapsedMilliseconds

$sw.Restart()
[PocXlsx.Ingest]::ObjectsInCSharp = -not $ObjectsInPowerShell
$books = [PocXlsx.Ingest]::ReadBooks($root, $files, $Threads)
$tRead = $sw.ElapsedMilliseconds

$sw.Restart()
$objectBooks = 0
foreach ($book in $books) {
    if (-not $book.NeedsObjectReader -or $book.Error) { continue }
    $objectBooks++
    $units = readXlsxObjectUnits $book.Path
    foreach ($key in $units.Keys) { [PocXlsx.Ingest]::AddObjectPlace($book, [string]$key, [string[]]@($units[$key])) }
}
$tObjects = $sw.ElapsedMilliseconds

$sw.Restart()
if (Test-Path -LiteralPath $Out) { Remove-Item -LiteralPath $Out -Recurse -Force }
$written = [PocXlsx.Ingest]::WriteIndex($books, $Out, $Threads)
$tWrite = $sw.ElapsedMilliseconds

$errors = @($books | Where-Object { $_.Error })
Write-Output ("{0} 冊（図形などを読んだもの {1}・失敗 {2}）/ 本文インデックスのファイル {3}" -f $files.Count, $objectBooks, $errors.Count, $written)
Write-Output ("時間（ms）: 読み込み口 {0} / コンパイル {1} / 列挙 {2} / セルを読む {3} / 図形など {4} / 書く {5} / 全体 {6}" -f $tLoad, $tCompile, $tCrawl, $tRead, $tObjects, $tWrite, $total.ElapsedMilliseconds)
foreach ($e in $errors | Select-Object -First 5) { Write-Output "  失敗: $($e.Path): $($e.Error)" }
