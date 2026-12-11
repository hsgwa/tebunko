# 試作: 本文インデックスから、比べる形の 2-gram 索引を作り、大きさ・作成の時間・メモリのピークを JSON に書く。
# 1 回の起動で、同じ単位（行の番号か文字の位置）の形をまとめて作る（本文を読んで並べる所は共通。形ごとの書き出しの時間は別に測る）。
#
#   .\tools\poc\gram-unit\build.ps1 -Dll <GramUnit.dll> -Tool <tebunko> -ContentRoot <W>\store\content\perfdata -Dest <置き場> -Unit records -Forms "A=doc;B0=0,0,0" -Out build.json
#   -Unit  … records（行の番号）か positions（文字の位置）
#   -Forms … 名前=印 を ; で並べる。印は doc（文書まで）か「よく出る 2-gram の上位 %,範囲（0/1）,Deflate（0/1）」
#   -Tool  … 検索の順（製品の getContentIndexFiles の順）を借りる tebunko のフォルダ
param (
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$ContentRoot,
    [Parameter(Mandatory = $true)][string]$Dest,
    [Parameter(Mandatory = $true)][ValidateSet("records", "positions")][string]$Unit,
    [Parameter(Mandatory = $true)][string]$Forms,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Threads = 4
)

$ErrorActionPreference = "Stop"
$InformationPreference = "Continue"
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
. ([WildcardPattern]::Escape((Join-Path $Tool "scripts\tebunko\lib.ps1").Replace('`', '``')))
[void][System.Reflection.Assembly]::LoadFrom($Dll)

$ContentRoot = (Resolve-Path -LiteralPath $ContentRoot).ProviderPath.TrimEnd("\")
$files = @((getContentIndexFiles @($ContentRoot)).ContentIndexFiles)
# 製品のパスは長いパスの形（\?\）のことがあるので外す
$paths = [string[]]@($files | ForEach-Object { $p = [string]$_.Path; if ($p.StartsWith("\\?\")) { $p = $p.Substring(4) }; $p })
foreach ($p in $paths) { if (!$p.StartsWith($ContentRoot + "\", [System.StringComparison]::OrdinalIgnoreCase) -or ![System.IO.File]::Exists($p)) { throw "置き場の外か、無いファイル: $p" } }
$rel = [string[]]@($paths | ForEach-Object { $_.Substring($ContentRoot.Length + 1) })
Write-Information ("本文インデックスのファイル {0:N0} 件から作ります（{1}）。" -f $paths.Count, $Unit)

$specs = foreach ($item in $Forms.Split(";", [System.StringSplitOptions]::RemoveEmptyEntries)) {
    $name, $mark = $item.Split("=")
    if ($mark -eq "doc") {
        New-Object TebunkoPoc.FormSpec($name, $true, 0.0, $false, $false)
    } else {
        $p = $mark.Split(",")
        New-Object TebunkoPoc.FormSpec($name, $false, [double]::Parse($p[0], $invariant), ($p[1] -eq "1"), ($p[2] -eq "1"))
    }
}
[void][System.IO.Directory]::CreateDirectory($Dest)
$watch = [System.Diagnostics.Stopwatch]::StartNew()
$stats = [TebunkoPoc.Builder]::Build($paths, $rel, ($Unit -eq "positions"), [TebunkoPoc.FormSpec[]]@($specs), $Dest, $Threads)
$seconds = $watch.Elapsed.TotalSeconds
$peak = [System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64

$encodeSum = 0.0
foreach ($f in $stats.Forms) { $encodeSum += $f.EncodeSeconds }
$shared = $stats.ScanSeconds + ($stats.MergeSeconds - $encodeSum)
$formRows = foreach ($f in $stats.Forms) {
    $spec = @($specs | Where-Object { $_.Name -eq $f.Name })[0]
    [ordered]@{
        Name = $f.Name; Unit = $Unit; DocOnly = $spec.DocOnly; FrequentPercent = $spec.FrequentPercent; FrequentThreshold = $(if ($spec.FrequentThreshold -eq [long]::MaxValue) { $null } else { $spec.FrequentThreshold })
        Ranges = $spec.Ranges; Deflate = $spec.Deflate; Path = $f.Path
        # 作成の時間の見積もり = 共通（本文を読んで並べる・まとめる）+ この形の書き出し
        Seconds = [Math]::Round($shared + $f.EncodeSeconds + $f.WriteSeconds, 2); EncodeSeconds = [Math]::Round($f.EncodeSeconds, 2); WriteSeconds = [Math]::Round($f.WriteSeconds, 2)
        TotalBytes = $f.TotalBytes; DictBytes = $f.DictBytes; DocListBytes = $f.DocListBytes; RecListBytes = $f.RecListBytes
        RecordTableBytes = $f.RecordTableBytes; PlaceTableBytes = $f.PlaceTableBytes; DocTableBytes = $f.DocTableBytes; SparseBytes = $f.SparseBytes
        DocOnlyGrams = $f.DocOnlyGrams; DeflatedGrams = $f.DeflatedGrams
        BodyRatio = [Math]::Round($f.TotalBytes / [double]$stats.BodyBytes, 4)
    }
}
$result = [ordered]@{
    Unit = $Unit; Docs = $stats.Docs; BodyBytes = $stats.BodyBytes; Records = $stats.Records; Chars = $stats.Chars; Grams = $stats.Grams; DocPairs = $stats.DocPairs; Postings = $stats.Postings
    ScanSeconds = [Math]::Round($stats.ScanSeconds, 2); MergeSeconds = [Math]::Round($stats.MergeSeconds, 2); SharedSeconds = [Math]::Round($shared, 2); WallSeconds = [Math]::Round($seconds, 2)
    RunBytes = $stats.RunBytes; PeakWorkingSetMB = [Math]::Round($peak / 1MB, 1); Threads = $Threads; Forms = @($formRows)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
foreach ($f in $formRows) { Write-Information ("  {0}: {1:N1} MB（本文の {2:P1}）・{3:N1} 秒" -f $f.Name, ($f.TotalBytes / 1MB), $f.BodyRatio, $f.Seconds) }
Write-Information ("  共通 {0:N1} 秒・全体 {1:N1} 秒・メモリのピーク {2:N0} MB" -f $shared, $seconds, ($peak / 1MB))
