# 全件の出力の PoC を測る（温まった状態）。1 つのプロセスで次を行い、結果を -Out のフォルダに result.json と summary.md で書く。
#   1. 今の製品の内訳（標本）: 本文インデックスのファイルの作業（16MB ごと）を -SampleRatio の割合だけ選び、1 つのスレッドで
#      読む・.NET の正規表現だけ・今の照合（searchContentIndexFiles。読みを含む）・CSV の行の組み立て（toResultCsvLine）・書き込み・見出しを付けて写す・
#      今の書き込みのループ（writeSearchExportHitList。CSV・TSV・.xlsx）・.xlsx のセルの組み立て（toResultCells）・XML の組み立て（writeXlsxRowXml を捨てる先へ）を測り、割合で全体に伸ばす。
#   2. C# の形（ExportNative.cs）: 表の分（照合の先頭 -Limit 件）を書いた後、全部を照合し直して先頭 -Limit 件を飛ばして書く（今の出力と同じ中身）。
#      形式（csv・tsv・xlsx・xlsx を縮めない xlsx-store）× 照合の流し方（seq: 司令のスレッドで順に／pool: 今の WorkerPool で並べる）を、組ごとに順を回して -Rounds 組測る。
#   3. -Verify のとき: 今の製品の出力（invokeSearchExport。検索の司令のスレッドを通す）と C# の出力を比べる（CSV・TSV はバイト単位、.xlsx は ZIP を開いた後の部品ごと）。
#      -ProductFormats に挙げた形式は、今の製品の出力の時間も測る（-Verify でなくても）。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$Words,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$WordName = "多い（行の 5%）",
    [int]$Rounds = 5,
    [int]$Limit = 10000,
    [double]$SampleRatio = 0.1,
    [string]$Formats = "csv,tsv,xlsx,xlsx-store",
    [string]$Shapes = "seq,pool,pool-build,pool-build+lit",
    [string]$ProductFormats = "",
    [switch]$Verify,
    [string]$RunId = "",
    [string]$Ref = ""
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "..\..\perf\perf_common.ps1").Replace('`', '``')))
$lib = resolveTebunkoLib $Tool
. ([WildcardPattern]::Escape($lib.Replace('`', '``')))
. ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "export_native.ps1").Replace('`', '``')))
$addTypeMs = importPocExportNative

[void][System.IO.Directory]::CreateDirectory($Out)
$dir = Join-Path $Work "poc_export"
[void][System.IO.Directory]::CreateDirectory($dir)
$utf8 = New-Object System.Text.UTF8Encoding($false)

# 語
$wordRow = @([System.IO.File]::ReadAllLines($Words, [System.Text.Encoding]::UTF8) | Select-Object -Skip 1 | ForEach-Object { $c = $_.Split("`t"); @{ Name = $c[0]; Word = $c[1]; Regex = ($c[2] -eq "true") } } | Where-Object { $_.Name -eq $WordName })[0]
if (!$wordRow) { throw "語の表に $WordName がありません" }
$word = $wordRow.Word
$simple = !$wordRow.Regex

# 実行機
$run = [ordered]@{ RunId = $RunId; Ref = $Ref; Word = $word; WordName = $WordName; Cores = [Environment]::ProcessorCount; PowerShell = $PSVersionTable.PSVersion.ToString() }
try { $run.Cpu = (@(Get-CimInstance Win32_Processor)[0].Name).Trim() } catch { $run.Cpu = "不明" }
try { $run.DefenderRealtime = [string](Get-MpComputerStatus -ErrorAction Stop).RealTimeProtectionEnabled } catch { $run.DefenderRealtime = "不明" }
$run.AddTypeMs = [Math]::Round($addTypeMs, 1)
Write-Information ("CPU: {0}（{1} コア）・Defender のリアルタイム保護: {2}・Add-Type {3:N0} ms" -f $run.Cpu, $run.Cores, $run.DefenderRealtime, $addTypeMs) -InformationAction Continue

# 本文インデックスのファイル・作業
$files = (getContentIndexFiles @($Index)).ContentIndexFiles
$arrays = newPocFileArrays $files
$tasks = splitContentIndexTasks $files
$totalBytes = 0L
foreach ($f in $files) { $totalBytes += [long]$f.Size }
$run.Files = $files.Count; $run.Tasks = $tasks.Count; $run.IndexMB = [Math]::Round($totalBytes / 1MB, 1)
$made = newPocMatchSpec $word $simple
$spec = $made.Spec
# 序数の IndexOf で探す形（+lit）の条件（Literal 以外は同じ）
$litSpec = $null
if ($made.Literal) {
    $litSpec = (newPocMatchSpec $word $simple).Spec
    $litSpec.Literal = $made.Literal
}
$run.Literal = [string]$made.Literal
$rules = newPocRules
Write-Information ("本文インデックス: {0:N0} ファイル・{1:N0} MB・作業 {2}・照合のしかた {3}" -f $files.Count, ($totalBytes / 1MB), $tasks.Count, $spec.ScanMode) -InformationAction Continue

# 温める（全部を 1 回読む）
$watch = [System.Diagnostics.Stopwatch]::StartNew()
foreach ($f in $files) { [void][System.IO.File]::ReadAllBytes($f.Path) }
$run.WarmReadMs = [Math]::Round($watch.Elapsed.TotalMilliseconds, 1)

# 表の分（検索の先頭 Limit 件）
$head = [TebunkoPoc.Matcher]::Run((newPocMatchRequest $arrays 0 $files.Count $spec $rules $Limit $null))
$shown = [TebunkoPoc.Hit[]]@($head.Hits | Select-Object -First $Limit)
Write-Information ("表の分: {0} 件" -f $shown.Count) -InformationAction Continue

$result = [ordered]@{ Schema = 1; Run = $run; Breakdown = $null; Native = @(); Product = @(); Verify = @() }

function newProductSource {
    # 今の製品の検索を 1 回流し（表の分と、照合した本文インデックスのファイルの一覧ができる）、司令のスレッドと検索の要求を返す
    $service = newSearchService (newTsvTextCache)
    $source = newSearchRequest $word $simple @($Index) $Limit
    $source = $service.Request($source)
    while (!$source.Finished) { if (!$service.IsRunning()) { throw "検索のスレッドが止まりました: $($service.GetFailure())" }; [System.Threading.Thread]::Sleep(5) }
    if ($source.Error) { throw "検索に失敗しました: $($source.Error)" }
    $items = New-Object System.Collections.Generic.List[object]
    $item = $null
    while ($source.Queue.TryDequeue([ref]$item)) { $items.Add($item) }
    $list = $items.ToArray()
    $shownHits = $(if ($list.Count -gt 0 -and $null -ne $list[0].PSObject.Properties["Lines"]) { , @(@{ Runs = $list; Order = $null }) } else { , $list })
    return @{ Service = $service; Source = $source; Shown = $shownHits }
}

function invokeProductExport($product, [string]$format, [string]$path) {
    $request = newExportRequest $product.Source $path $product.Shown "" $word $format
    $w = [System.Diagnostics.Stopwatch]::StartNew()
    [void]$product.Service.Export($request)
    while (!$request.Finished) { [System.Threading.Thread]::Sleep(5) }
    if ($request.Outcome -ne "Done") { throw "今の製品の出力が終わりませんでした（$format）: $($request.Outcome) $($request.Error)" }
    return [ordered]@{ Format = $format; Ms = [Math]::Round($w.Elapsed.TotalMilliseconds, 1); Written = [int]$request.Written; Scope = [string]$request.Scope }
}

function readPocEntryHash($entry) {
    $s = $entry.Open()
    try { return [Convert]::ToBase64String(([System.Security.Cryptography.SHA256CryptoServiceProvider]::new()).ComputeHash($s)) } finally { $s.Dispose() }
}

function compareZipEntries([string]$a, [string]$b) {
    # 2 つの .xlsx の ZIP を開き、部品ごとに中身を比べる。違う部品の名前を返す（同じなら空）
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $za = [System.IO.Compression.ZipFile]::OpenRead($a)
    $zb = [System.IO.Compression.ZipFile]::OpenRead($b)
    try {
        $diff = New-Object System.Collections.Generic.List[string]
        $names = @($za.Entries | ForEach-Object { $_.FullName })
        if (($names -join "|") -ne (@($zb.Entries | ForEach-Object { $_.FullName }) -join "|")) { $diff.Add("部品の並び") }
        foreach ($name in $names) {
            $ea = $za.GetEntry($name); $eb = $zb.GetEntry($name)
            if (!$eb) { $diff.Add($name); continue }
            $ha = readPocEntryHash $ea; $hb = readPocEntryHash $eb
            if ($ha -ne $hb) { $diff.Add($name) }
        }
        return $diff.ToArray()
    } finally { $za.Dispose(); $zb.Dispose() }
}

function getFileHash([string]$path) {
    $s = [System.IO.File]::OpenRead($path)
    try { return [Convert]::ToBase64String(([System.Security.Cryptography.SHA256CryptoServiceProvider]::new()).ComputeHash($s)) } finally { $s.Dispose() }
}

function invokeNative([string]$format, [string]$shape, [string]$path, $pool) {
    $realFormat = $(if ($format -eq "xlsx-store") { "xlsx" } else { $format })
    $compression = $(if ($format -eq "xlsx-store") { 2 } else { 1 })
    $body = $(if ($realFormat -ne "xlsx") { Join-Path $dir "body.tmp" } else { "" })
    $usePool = $(if ($shape -like "pool*") { $pool } else { $null })
    $useSpec = $spec
    if ($shape -like "*+lit") {
        if (!$litSpec) { throw "この語は序数の IndexOf で探せません: $word" }
        $useSpec = $litSpec
    }
    $r = invokePocExport $arrays $tasks $useSpec $rules $shown $Limit $realFormat $path $body $usePool $compression -buildInWorkers:($shape -like "pool-build*")
    $r.Insert(0, "Shape", $shape)
    $r.Insert(0, "Format", $format)
    $r.SizeMB = [Math]::Round(([System.IO.FileInfo]$path).Length / 1MB, 1)
    return $r
}

# ---- 3. 確かめ（今の製品と同じ中身か）と今の製品の時間 ----
$productList = @($ProductFormats.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if ($Verify -or $productList.Count -gt 0) {
    $product = newProductSource
    try {
        $checkFormats = $(if ($Verify) { @("csv", "tsv", "xlsx") } else { $productList })
        $pool = newPocMatcherPool
        try {
            foreach ($format in $checkFormats) {
                $productPath = Join-Path $dir "product.$format"
                $p = invokeProductExport $product $format $productPath
                Write-Information ("今の製品 {0}: {1:N0} ms（{2:N0} 件）" -f $format, $p.Ms, $p.Written) -InformationAction Continue
                $result.Product += $p
                if ($Verify) {
                    foreach ($shape in @("seq", "pool", "pool-build", "pool-build+lit")) {
                        $nativePath = Join-Path $dir "native.$format"
                        $n = invokeNative $format $shape $nativePath $pool
                        $same = $(if ($format -eq "xlsx") { (@(compareZipEntries $productPath $nativePath) -join ",") } else { $(if ((getFileHash $productPath) -eq (getFileHash $nativePath)) { "" } else { "ファイル" }) })
                        $result.Verify += [ordered]@{ Format = $format; Shape = $shape; ProductWritten = $p.Written; NativeWritten = $n.Written; Differences = $same; Same = ($same -eq "" -and $p.Written -eq $n.Written) }
                        Write-Information ("  確かめ {0}/{1}: {2}" -f $format, $shape, $(if ($same -eq "" -and $p.Written -eq $n.Written) { "同じ" } else { "違う（$same・件数 $($p.Written)/$($n.Written)）" })) -InformationAction Continue
                        [System.IO.File]::Delete($nativePath)
                    }
                }
                [System.IO.File]::Delete($productPath)
            }
        } finally { $pool.Close() }
    } finally { $product.Service.Close() }
}

# ---- 2. C# の形 ----
$formatList = @($Formats.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$shapeList = @($Shapes.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$combos = New-Object System.Collections.Generic.List[object]
foreach ($format in $formatList) { foreach ($shape in $shapeList) { $combos.Add(@($format, $shape)) } }
$pool = newPocMatcherPool
$run.Workers = $pool.Size
try {
    # 捨ての 1 回（JIT と書き手の用意）
    $warm = invokeNative "csv" "seq" (Join-Path $dir "warm.csv") $pool
    [System.IO.File]::Delete((Join-Path $dir "warm.csv"))
    Write-Information ("捨ての 1 回: {0:N0} ms" -f $warm.Ms) -InformationAction Continue
    for ($round = 1; $round -le $Rounds; $round++) {
        # 組ごとに順を 1 つずつ回す（同じ形がいつも同じ位置に来ないように）
        $shift = ($round - 1) % $combos.Count
        for ($k = 0; $k -lt $combos.Count; $k++) {
            $combo = $combos[($k + $shift) % $combos.Count]
            $ext = $(if ($combo[0] -like "xlsx*") { "xlsx" } else { $combo[0] })
            $path = Join-Path $dir "native.$ext"
            [GC]::Collect()
            $r = invokeNative $combo[0] $combo[1] $path $pool
            $r.Insert(0, "Round", $round)
            $result.Native += $r
            Write-Information ("組 {0} {1}/{2}: {3:N0} ms（{4:N0} 件・{5} MB）照合 {6:N0}（読む {7:N0}・場所 {8:N0}・正規表現 {9:N0}・ヒット {10:N0}）組み立て {11:N0}・書き込み {12:N0}・閉じる {13:N0}・待ち {14:N0}" -f $round, $combo[0], $combo[1], $r.Ms, $r.Written, $r.SizeMB, $r.MatchTotalMs, $r.MatchReadMs, $r.MatchPlacesMs, $r.MatchRegexMs, $r.MatchHitMs, $r.BuildMs, $r.WriteMs, $r.CloseMs, $r.WaitMs) -InformationAction Continue
            [System.IO.File]::Delete($path)
        }
    }
} finally { $pool.Close() }

# ---- 1. 今の製品の内訳（標本） ----
if ($SampleRatio -gt 0) {
    $step = [Math]::Max(1, [int][Math]::Round(1 / $SampleRatio))
    $picked = @(for ($t = 0; $t -lt $tasks.Count; $t += $step) { $tasks[$t] })
    $sampleBytes = 0L
    foreach ($task in $picked) { for ($i = $task.Start; $i -lt $task.Start + $task.Count; $i++) { $sampleBytes += [long]$files[$i].Size } }
    $scaleUp = $totalBytes / [double]$sampleBytes
    $search = $made.Search
    $t = [ordered]@{ ReadMs = 0.0; NetRegexMs = 0.0; NetRegexMatches = 0; ProductMatchMs = 0.0; Hits = 0; CsvBuildMs = 0.0; CsvWriteMs = 0.0; CsvCopyMs = 0.0
        LoopCsvMs = 0.0; LoopTsvMs = 0.0; LoopXlsxMs = 0.0; XlsxCloseMs = 0.0; XlsxCellsMs = 0.0; XlsxXmlMs = 0.0 }
    $sw = New-Object System.Diagnostics.Stopwatch
    foreach ($task in $picked) {
        # 読む
        $texts = New-Object System.Collections.Generic.List[string]
        $sw.Restart()
        for ($i = $task.Start; $i -lt $task.Start + $task.Count; $i++) {
            $stream = [System.IO.FileStream]::new($files[$i].Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
            $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::Unicode, $true)
            try { $texts.Add($reader.ReadToEnd()) } finally { $reader.Dispose() }
        }
        $t.ReadMs += $sw.Elapsed.TotalMilliseconds
        # .NET の正規表現だけ（全文への照合の数）
        $sw.Restart()
        foreach ($text in $texts) { $t.NetRegexMatches += $search.TextRegex.Matches($text).get_Count() }
        $t.NetRegexMs += $sw.Elapsed.TotalMilliseconds
        $texts = $null
        # 今の照合（読みを含む。1 つのスレッド・合図なし・上限なし）
        $sw.Restart()
        $found = searchContentIndexFiles $files $task.Start $task.Count $search.Regex -1 $search.TextRegex $search.ScanMode $null $made.Filter.Include $made.Filter.Exclude $made.ExcludePlace
        $t.ProductMatchMs += $sw.Elapsed.TotalMilliseconds
        $hits = $found.Hits
        $t.Hits += $hits.Count
        # CSV の行の組み立て（toResultCsvLine）と書き込み・見出しを付けて写す
        $lines = New-Object System.Collections.Generic.List[string] ($hits.Count)
        $cellsCount = 0
        $sw.Restart()
        foreach ($hit in $hits) { $lines.Add((toResultCsvLine $hit.RelDir $hit.Book $hit.Location ([int]$hit.LineNumber) $hit.Line "," ([ref]$cellsCount))) }
        $t.CsvBuildMs += $sw.Elapsed.TotalMilliseconds
        $bodyPath = Join-Path $dir "sample_body.tmp"
        $sw.Restart()
        $body = [System.IO.StreamWriter]::new($bodyPath, $false, $utf8, 65536)
        $body.NewLine = "`r`n"
        foreach ($line in $lines) { $body.WriteLine($line) }
        $body.Dispose()
        $t.CsvWriteMs += $sw.Elapsed.TotalMilliseconds
        $sw.Restart()
        writeCsvFile $bodyPath (Join-Path $dir "sample.csv") @("ファイル名", "場所", "種別", "行", "A") ","
        $t.CsvCopyMs += $sw.Elapsed.TotalMilliseconds
        $lines = $null
        # 今の書き込みのループ（writeSearchExportHitList。1 件ごとの組み立てと書き込み）
        foreach ($format in @("csv", "tsv", "xlsx")) {
            $request = @{ Stop = $false; Written = 0; FilterText = "" }
            $newPath = Join-Path $dir "sample_loop.$format"
            $state = newSearchExportSink $format $bodyPath $newPath
            $sw.Restart()
            [void](writeSearchExportHitList $request $state @{ Skip = 0 } $hits)
            $ms = $sw.Elapsed.TotalMilliseconds
            if ($format -eq "csv") { $t.LoopCsvMs += $ms } elseif ($format -eq "tsv") { $t.LoopTsvMs += $ms } else { $t.LoopXlsxMs += $ms }
            $sw.Restart()
            [void](closeSearchExportSink $state $bodyPath $newPath)
            if ($format -eq "xlsx") { $t.XlsxCloseMs += $sw.Elapsed.TotalMilliseconds }
            foreach ($p in @($bodyPath, $newPath)) { if ([System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } }
        }
        # .xlsx の内訳: セルの組み立て（toResultCells）と XML の組み立て（writeXlsxRowXml。縮めずに捨てる先へ書く）
        $cellRows = New-Object System.Collections.Generic.List[object] ($hits.Count)
        $sw.Restart()
        foreach ($hit in $hits) { $cellRows.Add((toResultCells $hit.RelDir $hit.Book $hit.Location ([int]$hit.LineNumber) $hit.Line "xlsx")) }
        $t.XlsxCellsMs += $sw.Elapsed.TotalMilliseconds
        $nullWriter = @{ Sheet = [System.IO.StreamWriter]::new([System.IO.Stream]::Null, $utf8); Headers = ${searchExportXlsxHeaders}; Columns = @("A", "B", "C", "D", "E"); TruncatedCells = 0 }
        $row = 1
        $sw.Restart()
        foreach ($cells in $cellRows) { $row++; writeXlsxRowXml $nullWriter $cells $row $false }
        $t.XlsxXmlMs += $sw.Elapsed.TotalMilliseconds
        $nullWriter.Sheet.Dispose()
        $cellRows = $null
        $hits = $null
        $found = $null
        [GC]::Collect()
    }
    if ([System.IO.File]::Exists((Join-Path $dir "sample.csv"))) { [System.IO.File]::Delete((Join-Path $dir "sample.csv")) }
    $est = [ordered]@{}
    foreach ($key in @($t.Keys)) { if ($key -like "*Ms") { $est[$key] = [Math]::Round($t[$key] * $scaleUp / 1000, 1) } }
    $result.Breakdown = [ordered]@{ SampleRatio = $SampleRatio; SampleTasks = $picked.Count; SampleMB = [Math]::Round($sampleBytes / 1MB, 1); ScaleUp = [Math]::Round($scaleUp, 3)
        SampleMs = $t; EstimatedSeconds = $est; EstimatedHits = [int]($t.Hits * $scaleUp); NetRegexMatches = $t.NetRegexMatches }
    Write-Information ("今の製品の内訳（標本 {0} 作業・{1:N0} MB・×{2:N2}）: {3}" -f $picked.Count, ($sampleBytes / 1MB), $scaleUp, (($est.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)s" }) -join " ")) -InformationAction Continue
}

[System.IO.File]::WriteAllText((Join-Path $Out "result.json"), ($result | ConvertTo-Json -Depth 6), $utf8)

# ---- 要約（中央値） ----
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 全件の出力の PoC（C# の照合と出力）")
$md.Add("")
$md.Add("CPU: $($run.Cpu)（$($run.Cores) コア・照合のスレッド $($run.Workers)）・Defender のリアルタイム保護: $($run.DefenderRealtime)・語: $word・本文インデックス $($run.IndexMB) MB（$($run.Files) ファイル・作業 $($run.Tasks)）・Add-Type $($run.AddTypeMs) ms")
$md.Add("")
$md.Add("| 形式 | 照合 | 中央値（秒） | 最小 | 最大 | 件数 | 大きさ（MB） | 照合の合計（読む・場所・正規表現・ヒット） | 行の組み立て | 書き込み | 閉じる | 照合の待ち |")
$md.Add("|---|---|---|---|---|---|---|---|---|---|---|---|")
foreach ($combo in $combos) {
    $rows = @($result.Native | Where-Object { $_.Format -eq $combo[0] -and $_.Shape -eq $combo[1] })
    if ($rows.Count -eq 0) { continue }
    $ms = @($rows | ForEach-Object { $_.Ms } | Sort-Object)
    $med = { param ($name) $v = @($rows | ForEach-Object { $_.$name } | Sort-Object); $v[[int][Math]::Floor($v.Count / 2)] / 1000 }
    $md.Add(("| {0} | {1} | **{2:N2}** | {3:N2} | {4:N2} | {5:N0} | {6} | {7:N2}（{8:N2}・{9:N2}・{10:N2}・{11:N2}） | {12:N2} | {13:N2} | {14:N2} | {15:N2} |" -f $combo[0], $combo[1], ($ms[[int][Math]::Floor($ms.Count / 2)] / 1000), ($ms[0] / 1000), ($ms[-1] / 1000), $rows[0].Written, $rows[0].SizeMB,
        (& $med "MatchTotalMs"), (& $med "MatchReadMs"), (& $med "MatchPlacesMs"), (& $med "MatchRegexMs"), (& $med "MatchHitMs"), (& $med "BuildMs"), (& $med "WriteMs"), (& $med "CloseMs"), (& $med "WaitMs")))
}
if ($result.Product.Count -gt 0) {
    $md.Add("")
    $md.Add("今の製品（同じ run）: " + (($result.Product | ForEach-Object { "$($_.Format) {0:N1} 秒（{1:N0} 件）" -f ($_.Ms / 1000), $_.Written }) -join "・"))
}
if ($result.Verify.Count -gt 0) {
    $md.Add("")
    $md.Add("確かめ（今の製品と同じ中身か）: " + (($result.Verify | ForEach-Object { "$($_.Format)/$($_.Shape) $(if ($_.Same) { '同じ' } else { "違う（$($_.Differences)）" })" }) -join "・"))
}
if ($result.Breakdown) {
    $e = $result.Breakdown.EstimatedSeconds
    $md.Add("")
    $md.Add("今の製品の内訳（1 つのスレッド・標本 $($result.Breakdown.SampleTasks) 作業 $($result.Breakdown.SampleMB) MB を ×$($result.Breakdown.ScaleUp) に伸ばした秒。ヒットの見込み $($result.Breakdown.EstimatedHits) 件）:")
    $md.Add("")
    $md.Add("| 読む | .NET の正規表現だけ | 今の照合（読みを含む） | CSV の行の組み立て | CSV の書き込み | 見出しを付けて写す | 書き込みのループ CSV | TSV | .xlsx | .xlsx を閉じる | .xlsx のセル | .xlsx の XML |")
    $md.Add("|---|---|---|---|---|---|---|---|---|---|---|---|")
    $md.Add(("| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} |" -f $e.ReadMs, $e.NetRegexMs, $e.ProductMatchMs, $e.CsvBuildMs, $e.CsvWriteMs, $e.CsvCopyMs, $e.LoopCsvMs, $e.LoopTsvMs, $e.LoopXlsxMs, $e.XlsxCloseMs, $e.XlsxCellsMs, $e.XlsxXmlMs))
}
[System.IO.File]::WriteAllText((Join-Path $Out "summary.md"), ($md -join "`n") + "`n", $utf8)
Write-Information ($md -join "`n") -InformationAction Continue
