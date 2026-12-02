# 取り込みを測る標本を、tebunko-perfdata のデータ（場所ごとの TSV）から、本物の Excel ブック（.xlsx）と同じ中身の Word 文書（.docx）で作る。
# tools\measure_perf.ps1 の -Office に、<Dest>\xlsx・<Dest>\docx を別々に渡して測る（perf.yml の入力 books）。
#
#   .\tools\perf\new_book_sample.ps1 -Index <new_index.ps1 で作った TSV のフォルダ> -NewBooks <perfdata の tools\new_books.ps1> -Dest <置き場> -Books 2000
#   -Index    … tebunko-perfdata の new_index.ps1 で作った TSV（<Index>\部署0\年度0\資料1.xlsx\シート1.tsv の形）。読むだけ
#   -NewBooks … tebunko-perfdata の new_books.ps1（-Format docx を持つ版）
#   -Books    … 標本のおよその冊数。フォルダ（ブックのフォルダの親。perfdata では 部署 × 年度）をまるごと取り、
#               冊数の合計が -Books 以上になる最小の数のフォルダを、名前の順の中から等間隔に選ぶ（ingest_common.ps1 の selectBookSampleFolders）
#   -Formats  … 作る形式（既定 xlsx・docx）。xlsx は <Dest>\xlsx、docx は <Dest>\docx に、フォルダの形のまま作る
#   -Exclude  … 標本に入れないフォルダ（既定 大きい。perfdata の大きいブック 1 冊（TSV で 10MB）のフォルダ。5.4 万冊の中の 1 冊なので、1 冊あたりの値から外す）
#
# 選んだフォルダと冊数・シートの数・TSV のバイト数は <Dest>\sample.json に書く（全体の値も並べる。1 冊あたりの値を全体に伸ばすときに使う）。
# ブックはフォルダに入っていること（データのフォルダの直下のブックは止める）。
# 置き場は空か、まだ無いフォルダにする。
param (
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$NewBooks,
    [Parameter(Mandatory = $true)][string]$Dest,
    [Parameter(Mandatory = $true)][int]$Books,
    [string[]]$Formats = @("xlsx", "docx"),
    [string[]]$Exclude = @("大きい")
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\ingest_common.ps1".Replace('`', '``')))

$Index = (Resolve-Path -LiteralPath $Index).ProviderPath.TrimEnd("\")
$NewBooks = (Resolve-Path -LiteralPath $NewBooks).ProviderPath
foreach ($f in $Formats) { if (@("xlsx", "docx") -notcontains $f) { throw "知らない形式です: $f（xlsx か docx）" } }
if ([System.IO.Directory]::Exists($Dest) -and @([System.IO.Directory]::GetFileSystemEntries($Dest)).Count -gt 0) {
    throw "置き場所が空ではありません。空のフォルダか、まだ無いフォルダを指定してください: $Dest"
}
[void][System.IO.Directory]::CreateDirectory($Dest)
$Dest = (Resolve-Path -LiteralPath $Dest).ProviderPath.TrimEnd("\")

# ブックのフォルダ（<名前>.xlsx。中に TSV がある）を、親のフォルダごとに数える
# フォルダごとに、冊数・シート（TSV）の数・TSV のバイト数を数える（標本が全体の中でどれだけの大きさかを sample.json に書くため）
$counts = New-Object 'System.Collections.Generic.SortedDictionary[string,object]' ([System.StringComparer]::Ordinal)
$excluded = 0
foreach ($book in [System.IO.Directory]::GetDirectories($Index, "*.xlsx", "AllDirectories")) {
    $parent = [System.IO.Path]::GetDirectoryName($book)
    # フォルダをまるごと取るので、データのフォルダの直下にあるブック（親のフォルダが無い）は扱えない
    if ($parent.Length -le $Index.Length) { throw "データのフォルダの直下にブックがあります（フォルダに入れてください）: $([System.IO.Path]::GetFileName($book))" }
    $rel = $parent.Substring($Index.Length + 1)
    if ($Exclude -contains ($rel.Split("\")[0])) { $excluded++; continue }
    if (!$counts.ContainsKey($rel)) { $counts[$rel] = @{ Books = 0; Sheets = 0; Bytes = [long]0 } }
    $c = $counts[$rel]
    $c.Books++
    foreach ($tsv in [System.IO.Directory]::GetFiles($book, "*.tsv")) { $c.Sheets++; $c.Bytes += (New-Object System.IO.FileInfo($tsv)).Length }
}
$folders = @($counts.Keys | ForEach-Object { @{ Name = $_; Count = $counts[$_].Books } })
$picked = selectBookSampleFolders $folders $Books

# 選んだフォルダの TSV を写し、そこから形式ごとに作る（new_books.ps1 は -Source の下を全部作るため）
$source = Join-Path $Dest "index"
foreach ($name in $picked) {
    $to = Join-Path $source $name
    [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($to))
    Copy-Item -LiteralPath (Join-Path $Index $name) -Destination $to -Recurse
}
function sumOf([string[]]$names, [string]$key) { $sum = 0; foreach ($n in $names) { $sum += $counts[$n][$key] }; return $sum }
$allNames = [string[]]@($counts.Keys)
$total = sumOf $picked "Books"
Write-Information -InformationAction Continue ("標本: {0} フォルダ・{1:N0} 冊（全体 {2} フォルダ・{3:N0} 冊。外した {4} 冊）" -f $picked.Count, $total, $folders.Count, (sumOf $allNames "Books"), $excluded)
$seconds = [ordered]@{}
foreach ($format in $Formats) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $formatArgs = if ($format -eq "xlsx") { @() } else { @("-Format", $format) }
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $NewBooks -Source $source -Dest (Join-Path $Dest $format) @formatArgs
    if ($LASTEXITCODE) { throw "new_books.ps1（$format）が終了コード $LASTEXITCODE で終わりました。" }
    $made = @([System.IO.Directory]::GetFiles((Join-Path $Dest $format), "*.$format", "AllDirectories")).Count
    if ($made -ne $total) { throw "$format が $made 個しかできませんでした（標本は $total 冊）。" }
    $seconds[$format] = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
}

$sample = [ordered]@{
    Books = $total; Sheets = (sumOf $picked "Sheets"); TsvBytes = (sumOf $picked "Bytes")
    Folders = @($picked | ForEach-Object { [ordered]@{ Name = $_; Books = $counts[$_].Books; Sheets = $counts[$_].Sheets; TsvBytes = $counts[$_].Bytes } })
    AllBooks = (sumOf $allNames "Books"); AllSheets = (sumOf $allNames "Sheets"); AllTsvBytes = (sumOf $allNames "Bytes"); AllFolders = $folders.Count; ExcludedBooks = $excluded
    Target = $Books; Formats = $Formats; Seconds = $seconds
}
[System.IO.File]::WriteAllText((Join-Path $Dest "sample.json"), ($sample | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))
