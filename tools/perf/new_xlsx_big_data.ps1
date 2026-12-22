# 取り込みのメモリのピークを測るための、大きい .xlsx の置き場を作る（perf.yml の入力 xlsx_big が 1 のとき。手元でも使える。Office は使わない）。
# C# の部品のブックの読み手に渡す上限（getXlsxNativeReadLimits。部品 1 つと 1 冊の合計の展開後の大きさ。1 冊の読んだ字の量の上限 TextMaxChars を持つ版はそれも）の
# Ratio 倍に近いブックを、形ごとに Books 冊作る。
#
#   .\tools\perf\new_xlsx_big_data.ps1 -Dest <フォルダ> [-Tool <測る tebunko>] [-Books 6] [-Ratio 0.9] [-Words 1000] [-PartMaxBytes <n> -TotalMaxBytes <n> [-TextMaxChars <n>]]
#   -Dest   … <Dest>\numbers\・<Dest>\strings\ に 大きいブックNN.xlsx を作り、作りを <Dest>\xlsx_big.json と <Dest>\xlsx_big.md に書く
#   -Tool   … 上限を借りる tebunko（取り込みの読み込み口 indexer\indexer_lib.ps1 を読む）。既定はこのスクリプトのリポジトリ
#   -Books  … 形ごとの冊数。読み取りのスレッドが全部同時に大きいブックを読むよう、スレッドの数より多くする（既定 6。製品の既定のスレッドは 4 コアで 3）
#   -Ratio  … 上限に対する大きさの割合（0 より大きく 1 以下。既定 0.9）
#   -Words  … strings の共有文字列の種類の数（既定 1000。共有文字列の部品は 1 種類 約 90 バイト）
#   -PartMaxBytes・-TotalMaxBytes・-TextMaxChars … 上限を tebunko から借りずに、この値を使う（部品と合計は両方そろえて渡す。字の量は 0 で上限なし。テスト用）
# シートの数は 合計の上限 ÷ 部品の上限 の切り捨て（最低 1）。どのシートの部品も 部品の上限 × Ratio を超えない所まで行を足すので、
# シートの部品の合計は 合計の上限 × Ratio 以下になり、残りの小さな部品を足しても合計の上限を超えない（超えたら止める）。
# 字の量の上限があれば、1 冊の読んだ字の量の見積もりも 字の量の上限 × Ratio を超えない所までにする（共有文字列を繰り返し指す形は、XML より先にこちらで決まる）。
# 形は xlsx_data.ps1 の newXlsxBigBook（numbers … どのセルも数値・strings … どのセルも共有文字列を繰り返し指す）。1 冊目を作り、残りはその写し。
# 書くのは -Dest の下だけで、ワークスペース・設定には触らない。-Dest に numbers・strings のフォルダがあれば、前に作った置き場（xlsx_big.json がある）のときだけ作り直す。
param (
    [Parameter(Mandatory = $true)][string]$Dest,
    [string]$Tool,
    [int]$Books = 6,
    [double]$Ratio = 0.9,
    [int]$Words = 1000,
    [long]$PartMaxBytes = 0,
    [long]$TotalMaxBytes = 0,
    [long]$TextMaxChars = 0
)

$ErrorActionPreference = "Stop"
if ($Books -lt 1) { throw "-Books は 1 以上にしてください。" }
if ($Ratio -le 0 -or $Ratio -gt 1) { throw "-Ratio は 0 より大きく 1 以下にしてください。" }
if (($PartMaxBytes -gt 0) -ne ($TotalMaxBytes -gt 0)) { throw "-PartMaxBytes と -TotalMaxBytes は両方そろえて渡してください。" }
# Windows PowerShell 5.1 は -File で起動すると param の既定値の $PSScriptRoot が空になるため、既定のフォルダはここで決める
if (!$Tool) { $Tool = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent }
. ([WildcardPattern]::Escape("$PSScriptRoot\xlsx_data.ps1".Replace('`', '``')))
if ($PartMaxBytes -le 0) {
    . ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
    # 上限は、取り込みの読み込み口（indexer\indexer_lib.ps1。lib.ps1 も読み込む）が読み込む extract_office.ps1 にある
    $indexerLib = Join-Path (Split-Path -Parent (resolveTebunkoLib $Tool)) "indexer\indexer_lib.ps1"
    if (!(Test-Path -LiteralPath $indexerLib)) { throw "測る tebunko に indexer\indexer_lib.ps1 がありません。" }
    . ([WildcardPattern]::Escape($indexerLib.Replace('`', '``')))
    assertTebunkoFunctions @("getXlsxNativeReadLimits")
    $limits = getXlsxNativeReadLimits
    $PartMaxBytes = [long]$limits.PartMaxBytes
    $TotalMaxBytes = [long]$limits.TotalMaxBytes
    if ($limits.ContainsKey("TextMaxChars")) { $TextMaxChars = [long]$limits.TextMaxChars }
}

$sheets = [int][Math]::Max(1, [Math]::Floor($TotalMaxBytes / $PartMaxBytes))
$partBytes = [long][Math]::Floor($PartMaxBytes * $Ratio)
$textChars = [long][Math]::Floor([Math]::Max(0, $TextMaxChars) * $Ratio)
# 相対パスは PowerShell の今の場所から決める（.NET の今のフォルダとは違うことがある）
$Dest = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Dest).TrimEnd("\")
$digits = [Math]::Max(2, "$Books".Length)
$labels = [ordered]@{ numbers = "数値だけ"; strings = "共有文字列を繰り返し指す" }
$kinds = New-Object System.Collections.Generic.List[object]
# 前に作った置き場（xlsx_big.json がある）だけを作り直す。ほかのフォルダの同じ名前のフォルダは消さない
$previous = [System.IO.File]::Exists((Join-Path $Dest "xlsx_big.json"))
foreach ($kind in $labels.Keys) {
    $dir = Join-Path $Dest $kind
    if ([System.IO.Directory]::Exists($dir)) {
        if (!$previous) { throw "$dir は大きい .xlsx の置き場ではありません（$Dest に xlsx_big.json がありません）。空のフォルダか、前に作った置き場を -Dest に指定してください。" }
        [System.IO.Directory]::Delete($dir, $true)
    }
    [void][System.IO.Directory]::CreateDirectory($dir)
    $first = Join-Path $dir ("大きいブック{0}.xlsx" -f (1).ToString("D$digits"))
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $book = newXlsxBigBook $first $kind $sheets $partBytes $Words $textChars
    $seconds = $watch.Elapsed.TotalSeconds
    if ($book.PartBytes -gt $PartMaxBytes -or $book.TotalBytes -gt $TotalMaxBytes) {
        throw "作った $kind のブックが上限を超えました（シートの部品 $($book.PartBytes)・合計 $($book.TotalBytes) バイト。上限 $PartMaxBytes・$TotalMaxBytes）。"
    }
    for ($i = 2; $i -le $Books; $i++) {
        [System.IO.File]::Copy($first, (Join-Path $dir ("大きいブック{0}.xlsx" -f $i.ToString("D$digits"))))
    }
    $fileBytes = (New-Object System.IO.FileInfo($first)).Length
    $kinds.Add([ordered]@{
        Kind = $kind; Label = $labels[$kind]; Books = $Books; Sheets = $sheets; RowsPerSheet = $book.Rows; CellsPerBook = $book.Cells
        SheetPartBytes = $book.PartBytes; TotalBytes = $book.TotalBytes; FileBytes = $fileBytes; Seconds = [Math]::Round($seconds, 1)
    })
    Write-Information ("{0}: {1} シート × {2:N0} 行・展開後 {3:N1} MB・ファイル {4:N1} MB（{5:N1} 秒）× {6} 冊" -f $kind, $sheets, $book.Rows, ($book.TotalBytes / 1MB), ($fileBytes / 1MB), $seconds, $Books) -InformationAction Continue
}

$info = [ordered]@{ PartMaxBytes = $PartMaxBytes; TotalMaxBytes = $TotalMaxBytes; TextMaxChars = $TextMaxChars; Ratio = $Ratio; Kinds = $kinds.ToArray() }
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Dest "xlsx_big.json"), ($info | ConvertTo-Json -Depth 4), $utf8)
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 大きい .xlsx の取り込み")
$md.Add("")
$limitText = "部品 1 つ {0:N1} MB・1 冊の合計 {1:N1} MB。展開後" -f ($PartMaxBytes / 1MB), ($TotalMaxBytes / 1MB)
if ($TextMaxChars -gt 0) { $limitText += "。1 冊の読んだ字 {0:N0} 字" -f $TextMaxChars }
$md.Add(("C# の部品のブックの読み手の上限（{0}）の {1:P0} に近いブックを、形ごとに {2} 冊（1 冊目の写し）取り込んだ。メモリのピークと時間は、形ごとの節（xlsx-big-numbers・xlsx-big-strings）の「取り込みのリソース」にある。" -f $limitText, $Ratio, $Books))
$md.Add("")
$md.Add("| 形 | シート | 1 枚の行 | 1 冊のセル | シートの部品 1 つ | 1 冊の合計 | ファイル |")
$md.Add("|---|---:|---:|---:|---:|---:|---:|")
foreach ($k in $kinds) {
    $md.Add(("| {0}（{1}） | {2} | {3:N0} | {4:N0} | {5:N1} MB | {6:N1} MB | {7:N1} MB |" -f $k.Kind, $k.Label, $k.Sheets, $k.RowsPerSheet, $k.CellsPerBook, ($k.SheetPartBytes / 1MB), ($k.TotalBytes / 1MB), ($k.FileBytes / 1MB)))
}
[System.IO.File]::WriteAllText((Join-Path $Dest "xlsx_big.md"), (($md -join "`n") + "`n"), $utf8)
