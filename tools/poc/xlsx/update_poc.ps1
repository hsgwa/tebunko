# PoC: 既にある本文インデックス（-Out）を、変わった・足した元のファイル（-Files）と無くなった元のファイル（-Removed。対象のフォルダからの相対パス）で更新する。
# 元のファイルの見つけ方（取り込み一覧との突き合わせ）は製品のまま使う前提で、ここでは一覧を受け取る。
#   .\tools\poc\xlsx\update_poc.ps1 -Source <対象のフォルダ> -Out <置き場>\<インデックス名> -Files a.xlsx,b.xlsx -Removed "フォルダ002\資料0060.xlsx"
param (
    [Parameter(Mandatory)] [string]$Source,
    [Parameter(Mandatory)] [string]$Out,
    [string[]]$Files = @(),
    [string[]]$Removed = @(),
    [int]$Threads = [Environment]::ProcessorCount
)

$ErrorActionPreference = "Stop"
# powershell -File から渡すと「a,b」が 1 つの文字列になるため、ここで分ける
$Files = @($Files | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
$Removed = @($Removed | ForEach-Object { $_ -split ',' } | Where-Object { $_ })
$total = [Diagnostics.Stopwatch]::StartNew()
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ("PocXlsx.Ingest" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs", "$PSScriptRoot\XlsxIngest.cs", "$PSScriptRoot\XlsxObjects.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
$tCompile = $total.ElapsedMilliseconds
$root = (Resolve-Path -LiteralPath $Source).Path
$sw = [Diagnostics.Stopwatch]::StartNew()
$books = [PocXlsx.Ingest]::ReadBooks($root, [string[]]@($Files | ForEach-Object { (Resolve-Path -LiteralPath $_).Path }), $Threads)
$tRead = $sw.ElapsedMilliseconds
$removedMap = New-Object 'System.Collections.Generic.Dictionary[string,string[]]' ([StringComparer]::OrdinalIgnoreCase)
foreach ($group in ($Removed | Group-Object { [IO.Path]::GetDirectoryName($_) })) { $removedMap[[string]$group.Name] = [string[]]@($group.Group | ForEach-Object { [IO.Path]::GetFileName($_) }) }
$sw.Restart()
$written = [PocXlsx.Ingest]::UpdateIndex($books, $removedMap, (Resolve-Path -LiteralPath $Out).Path, $Threads)
$tWrite = $sw.ElapsedMilliseconds
$errors = @($books | Where-Object { $_.Error })
Write-Output ("{0} 冊を入れ替え・足し、{1} 冊を外した（失敗 {2}）/ 書き直した・消した本文インデックスのファイル {3}" -f $Files.Count, $Removed.Count, $errors.Count, $written)
Write-Output ("時間（ms）: コンパイル {0} / 読む {1} / まぜて書く {2} / 全体 {3}" -f $tCompile, $tRead, $tWrite, $total.ElapsedMilliseconds)
foreach ($e in $errors) { Write-Output "  失敗: $($e.Path): $($e.Error)" }
