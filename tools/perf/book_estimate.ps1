# 取り込みの標本（tools\perf\new_book_sample.ps1 で作り、measure_perf.ps1 -Office で 1 回ずつ取り込んだもの）から、
# 1 件あたりの値を全体の件数に伸ばし、標本の件数を変えたときの揺れを出す（perf.yml の入力 books）。
#
#   .\tools\perf\book_estimate.ps1 -Runs <標本の sample.json>=<measure_ingest.ps1 の JSON>,... -Out <結果のフォルダ>
#   -Runs       … 標本ごとに「sample.json のパス=取り込みの JSON（measure_perf.ps1 の -Work の raw\ingest-1.json）のパス」。標本の冊数の順に並べる
#   -Population … 伸ばす先の件数（既定 54000）
#   -Defender   … perf.yml の入力 defender（"1" なら Defender ありで測った。books.md の断り書きを変える。既定 "0"）
#
# 書くもの: <Out>\books.md（Summary の節）・<Out>\books.json（標本ごとの値と揺れ）
param (
    [Parameter(Mandatory = $true)][string[]]$Runs,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Population = 54000,
    [ValidateSet("0", "1")][string]$Defender = "0"
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\ingest_common.ps1".Replace('`', '``')))

function readJson([string]$path) { [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }

$estimates = New-Object System.Collections.Generic.List[object]
foreach ($pair in $Runs) {
    $parts = $pair.Split([char[]]"=", 2)
    if ($parts.Count -ne 2) { throw "-Runs は「sample.json のパス=取り込みの JSON のパス」で渡してください: $pair" }
    $estimates.Add((newBookSampleEstimate (readJson $parts[0]) (readJson $parts[1]) $Population))
}
$spread = getBookSampleSpread $estimates.ToArray()
[void][System.IO.Directory]::CreateDirectory($Out)
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "books.md"), (formatBookEstimateMarkdown $estimates.ToArray() $spread ($Defender -eq "1")), $utf8)
[System.IO.File]::WriteAllText((Join-Path $Out "books.json"), ([ordered]@{ Population = $Population; Samples = $estimates.ToArray(); Spread = $spread } | ConvertTo-Json -Depth 5), $utf8)
