# 試作: 比べる形を、語ごとに冷えた 1 回目で交互に測り、結果（searches.json）と表（summary.md）を書く。
# 1 回の計測は別のプロセス（search.ps1。今の製品は tools\perf\measure_search.ps1）で行う。組ごとに形の順を入れ替える（奇数の組は前から、偶数の組は後ろから）。
#
#   .\tools\poc\gram-unit\run.ps1 -Tool <tebunko> -Dll <GramUnit.dll> -IndexDir <.pgu の置き場> -ContentRoot <W>\store\content\perfdata
#       -Words <words.tsv> -WordNames "まれ,散らばる組" -Forms "今の製品=product;A=A:A.pgu;B=B:B0.pgu" -Rounds 5 -Out <結果のフォルダ> [-ColdCache]
#       [-Builds build_b.json,build_c.json（, で並べる）] [-ProductIndex index.json] [-Label <見出し>]
#   -Forms … 名前=経路 を ; で並べる。経路は product（今の製品の検索。measure_search.ps1）か「A・B・C:索引のファイル名」
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$IndexDir,
    [Parameter(Mandatory = $true)][string]$ContentRoot,
    [Parameter(Mandatory = $true)][string]$Words,
    [string]$WordNames = "",
    [string]$WordNamesFile = "",
    [Parameter(Mandatory = $true)][string]$Forms,
    [int]$Rounds = 5,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$Builds = "",
    [string]$ProductIndex = "",
    [string]$Label = "",
    [double]$GoalMs = 3000,
    [switch]$ColdCache
)

$ErrorActionPreference = "Stop"
$InformationPreference = "Continue"
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
. ([WildcardPattern]::Escape((Join-Path $Tool "tools\perf\perf_common.ps1").Replace('`', '``')))
. ([WildcardPattern]::Escape((Join-Path $Tool "tools\perf\defender.ps1").Replace('`', '``')))
. ([WildcardPattern]::Escape((Join-Path $Tool "scripts\tebunko\lib.ps1").Replace('`', '``')))
[void][System.IO.Directory]::CreateDirectory($Out)
$raw = Join-Path $Out "raw"
[void][System.IO.Directory]::CreateDirectory($raw)
$utf8 = New-Object System.Text.UTF8Encoding($false)
function readJson([string]$path) { [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }
function median($values) {
    $v = @($values | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ } | Sort-Object)
    if ($v.Count -eq 0) { return $null }
    if ($v.Count % 2) { return $v[($v.Count - 1) / 2] }
    return ($v[$v.Count / 2 - 1] + $v[$v.Count / 2]) / 2
}

# 語（words.tsv の名前で選ぶ）。2-gram を作る文字列は製品の getGramSearchText で作る
if ($WordNamesFile) { $WordNames = [System.IO.File]::ReadAllText($WordNamesFile, [System.Text.Encoding]::UTF8) }
$selected = @($WordNames.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$wordList = New-Object System.Collections.Generic.List[object]
$lines = [System.IO.File]::ReadAllLines($Words, [System.Text.Encoding]::UTF8)
for ($i = 1; $i -lt $lines.Count; $i++) {
    $c = $lines[$i].Split("`t")
    if ($c.Count -lt 4) { continue }
    if ($selected.Count -and $selected -notcontains $c[0]) { continue }
    $isRegex = $c[2] -eq "true"
    $spec = [ordered]@{ Name = $c[0]; Word = $c[1]; Regex = $isRegex; GramText = (getGramSearchText $c[1] (!$isRegex)); Expected = $c[3] }
    $file = Join-Path $raw ("word{0:D2}.json" -f $i)
    [System.IO.File]::WriteAllText($file, ($spec | ConvertTo-Json), $utf8)
    $spec.File = $file
    $wordList.Add($spec)
}
if ($wordList.Count -eq 0) { throw "測る語がありません: $WordNames" }

$formList = foreach ($item in $Forms.Split(";", [System.StringSplitOptions]::RemoveEmptyEntries)) {
    $name, $route = $item.Split("=")
    if ($route -eq "product") { [ordered]@{ Name = $name; Kind = "product" } }
    else { $k, $f = $route.Split(":"); [ordered]@{ Name = $name; Kind = $k; Index = (Join-Path $IndexDir $f) } }
}
$formList = @($formList)

$rows = New-Object System.Collections.Generic.List[object]
$scriptDir = $PSScriptRoot
for ($r = 1; $r -le $Rounds; $r++) {
    $order = if ($r % 2) { $formList } else { [object[]]@($formList)[($formList.Count - 1)..0] }
    foreach ($w in $wordList) {
        foreach ($f in $order) {
            $outFile = Join-Path $raw ("r{0}-{1}-{2}.json" -f $r, [System.IO.Path]::GetFileNameWithoutExtension($w.File), $f.Name)
            if ($f.Kind -eq "product") {
                $a = @("-Tool", $Tool, "-Index", $ContentRoot, "-WordFile", $w.File, "-Count", "3", "-Out", $outFile)
                if ($ColdCache) { $a += "-ColdCache" }
                invokeChildScript (Join-Path $Tool "tools\perf\measure_search.ps1") $a
                $j = readJson $outFile
                $s = @($j.Searches)
                $row = [ordered]@{
                    Round = $r; Word = $w.Name; Form = $f.Name; Kind = "product"
                    FirstSearchMs = $s[0].ShownMs; TableMs = $s[0].ShownMs; LoadMs = $null; EnumMs = $s[0].ListMs; BodyMs = $s[0].MatchMs; FirstHitMs = $s[0].FirstHitMs; PageMs = $s[0].PageMs
                    CandidateDocs = $s[0].PacksAfterNarrow; CandidateRecords = $null; Hits = $s[0].Hits; Truncated = $s[0].Truncated
                    ProcessReadBytes = $s[0].ProcessReadBytes; VolumeReadBytes = $s[0].VolumeReadBytes; ColdRatio = $s[0].ColdRatio
                    WarmMs = $s[$s.Count - 1].ShownMs; HitSample = $null
                }
            } else {
                $a = @("-Dll", $Dll, "-Index", $f.Index, "-Form", $f.Kind, "-ContentRoot", $ContentRoot, "-WordFile", $w.File, "-Out", $outFile, "-Warm", "2")
                if ($ColdCache) { $a += "-ColdCache" }
                invokeChildScript (Join-Path $scriptDir "search.ps1") $a
                $j = readJson $outFile
                $c = $j.Cold
                $row = [ordered]@{
                    Round = $r; Word = $w.Name; Form = $f.Name; Kind = $f.Kind
                    FirstSearchMs = $c.FirstSearchMs; TableMs = $c.TableMs; LoadMs = $c.LoadMs; EnumMs = $c.EnumMs; OpenMs = $c.OpenMs; DictMs = $c.DictMs; DocListMs = $c.DocListMs; RecListMs = $c.RecListMs; BodyMs = $c.BodyMs
                    FirstHitMs = $c.FirstHitMs; PageMs = $c.PageMs; IndexBytes = $c.IndexBytes; BodyBytes = $c.BodyBytes
                    CandidateDocs = $c.CandidateDocs; CandidateRecords = $c.CandidateRecords; ReadRecords = $c.ReadRecords; Hits = $c.Hits; HitDocs = $c.HitDocs; Truncated = $c.Truncated; StaleDocs = $c.StaleDocs
                    ProcessReadBytes = $c.ProcessReadBytes; VolumeReadBytes = $c.VolumeReadBytes; ColdRatio = $c.ColdRatio
                    WarmMs = @($j.Warm)[-1].TableMs; HitSample = ($c.HitSample -join "`n")
                }
            }
            $rows.Add($row)
        }
    }
}

# 実行の情報
$run = [ordered]@{ Label = $Label; Rounds = $Rounds; ColdCache = [bool]$ColdCache; GoalMs = $GoalMs; Date = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ", $invariant) }
try { $run.Cpu = (@(Get-CimInstance Win32_Processor)[0].Name).Trim() } catch { $run.Cpu = "不明" }
$run.Cores = [Environment]::ProcessorCount
try { $run.MemoryGB = [Math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB, 1) } catch { $run.MemoryGB = $null }
try { $run.DefenderRealtime = [string](Get-MpComputerStatus -ErrorAction Stop).RealTimeProtectionEnabled } catch { $run.DefenderRealtime = "不明" }
if ($env:GITHUB_RUN_ID) { $run.RunId = $env:GITHUB_RUN_ID }

$buildList = @($Builds.Split(",") | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | ForEach-Object { readJson $_ })
$productInfo = if ($ProductIndex -and (Test-Path -LiteralPath $ProductIndex)) { readJson $ProductIndex } else { $null }
[System.IO.File]::WriteAllText((Join-Path $Out "searches.json"), ([ordered]@{ Run = $run; Words = @($wordList | ForEach-Object { [ordered]@{ Name = $_.Name; Word = $_.Word; GramText = $_.GramText; Expected = $_.Expected } }); Builds = $buildList; ProductIndex = $productInfo; Rows = $rows.ToArray() } | ConvertTo-Json -Depth 6), $utf8)

# 表
$md = New-Object System.Collections.Generic.List[string]
function add([string]$s) { $md.Add($s) }
function ms($v) { if ($null -eq $v) { return "–" }; return ([double]$v).ToString("N0", $invariant) }
function mb($v) { if ($null -eq $v) { return "–" }; return ([double]$v / 1MB).ToString("N1", $invariant) }
add "## 索引の単位の試作（$Label）"
add ""
add "CPU: $($run.Cpu)・コア $($run.Cores)・メモリ $($run.MemoryGB) GB・Defender のリアルタイム保護: $($run.DefenderRealtime)・冷えた 1 回目: $([bool]$ColdCache)・組: $Rounds（形の順を組ごとに入れ替え）"
add ""
if ($productInfo -and $productInfo.Pack) {
    add ("本文インデックス: {0:N0} ファイル・{1:N1} MB。今の製品の gram 索引: {2:N1} MB・作成 {3:N1} 秒" -f $productInfo.Pack.Packs, $productInfo.Pack.PackMB, $productInfo.Gram.MB, $productInfo.Gram.Seconds)
    add ""
}
if ($buildList.Count) {
    add "### 索引の大きさと作成"
    add ""
    add "| 形 | 単位 | よく出る 2-gram を文書まで | 範囲 | Deflate | 大きさ (MB) | 本文との比 | 記録の一覧 (MB) | 記録の表 (MB) | 場所の表 (MB) | 辞書 (MB) | 文書の一覧 (MB) | 作成 (秒) | メモリのピーク (MB) |"
    add "|---|---|---|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|"
    foreach ($b in $buildList) {
        foreach ($f in @($b.Forms)) {
            $freq = if ($f.DocOnly) { "全部" } elseif ($f.FrequentPercent -gt 0) { "上位 $($f.FrequentPercent)%（$($f.DocOnlyGrams) 個）" } else { "–" }
            add ("| {0} | {1} | {2} | {3} | {4} | {5} | {6:P1} | {7} | {8} | {9} | {10} | {11} | {12:N1} | {13:N0} |" -f $f.Name, $b.Unit, $freq, $(if ($f.Ranges) { "○" } else { "–" }), $(if ($f.Deflate) { "○" } else { "–" }), (mb $f.TotalBytes), $f.BodyRatio, (mb $f.RecListBytes), (mb $f.RecordTableBytes), (mb $f.PlaceTableBytes), (mb $f.DictBytes), (mb $f.DocListBytes), $f.Seconds, $b.PeakWorkingSetMB)
        }
        add ""
        add ("{0}: 本文 {1:N1} MB・文書 {2:N0}・記録（行）{3:N0}・2-gram {4:N0} 種・(2-gram, 文書) {5:N0} 組・(2-gram, 記録か位置) {6:N0} 件。共通の時間 {7:N1} 秒（読んで並べる {8:N1} 秒）・全体 {9:N1} 秒・スレッド {10}" -f $b.Unit, ($b.BodyBytes / 1MB), $b.Docs, $b.Records, $b.Grams, $b.DocPairs, $b.Postings, $b.SharedSeconds, $b.ScanSeconds, $b.WallSeconds, $b.Threads)
        add ""
    }
}

add "### 開いた直後の 1 回目（冷えた状態・$Rounds 組の中央値）"
add ""
add "開いた直後の 1 回目 = DLL の読み込み + 列挙 + 索引 + 本文（表がそろうまで。上限 1 万件の 1 件先まで）。今の製品は司令の用意（lib.ps1 の読み込み）を含む。1 万行の作成と画面の表示は含まない。"
add ""
add "| 語 | 形 | 1 回目 (ms) | 判定 | 最初の 1 画面分 (ms) | DLL (ms) | 列挙 (ms) | 索引 (ms) | 本文 (ms) | 候補の文書 | 候補の行 | 読んだ行 | 索引から読んだ (KB) | 本文から読んだ (MB) | 件数 | 冷えの指標（最小） | 温まった (ms) |"
add "|---|---|---:|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|"
$summary = New-Object System.Collections.Generic.List[object]
foreach ($w in $wordList) {
    foreach ($f in $formList) {
        $set = @($rows | Where-Object { $_.Word -eq $w.Name -and $_.Form -eq $f.Name })
        if ($set.Count -eq 0) { continue }
        $first = median @($set | ForEach-Object { $_.FirstSearchMs })
        $indexMs = median @($set | ForEach-Object { if ($null -ne $_.OpenMs) { $_.OpenMs + $_.DictMs + $_.DocListMs + $_.RecListMs } })
        $ratios = @($set | ForEach-Object { $_.ColdRatio } | Where-Object { $null -ne $_ })
        $minRatio = if ($ratios.Count) { ($ratios | Measure-Object -Minimum).Minimum } else { $null }
        $hits = @($set | ForEach-Object { "$($_.Hits)$(if ($_.Truncated) { '+' })" } | Select-Object -Unique) -join "/"
        $verdict = if ($null -eq $first) { "–" } elseif ($first -le $GoalMs) { "届く" } else { "届かない" }
        $s = [ordered]@{ Word = $w.Name; Form = $f.Name; FirstSearchMs = $first; Verdict = $verdict; PageMs = (median @($set | ForEach-Object { $_.PageMs })); LoadMs = (median @($set | ForEach-Object { $_.LoadMs }))
            EnumMs = (median @($set | ForEach-Object { $_.EnumMs })); IndexMs = $indexMs; BodyMs = (median @($set | ForEach-Object { $_.BodyMs }))
            CandidateDocs = (median @($set | ForEach-Object { $_.CandidateDocs })); CandidateRecords = (median @($set | ForEach-Object { $_.CandidateRecords })); ReadRecords = (median @($set | ForEach-Object { $_.ReadRecords }))
            IndexBytes = (median @($set | ForEach-Object { $_.IndexBytes })); BodyBytes = (median @($set | ForEach-Object { if ($null -ne $_.BodyBytes) { $_.BodyBytes } else { $_.ProcessReadBytes } }))
            Hits = $hits; MinColdRatio = $minRatio; WarmMs = (median @($set | ForEach-Object { $_.WarmMs })); Rounds = @($set | ForEach-Object { $_.FirstSearchMs }) }
        $summary.Add($s)
        add ("| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} | {12} | {13} | {14} | {15} | {16} |" -f $w.Name, $f.Name, (ms $s.FirstSearchMs), $s.Verdict, (ms $s.PageMs), (ms $s.LoadMs), (ms $s.EnumMs), (ms $s.IndexMs), (ms $s.BodyMs), (ms $s.CandidateDocs), (ms $s.CandidateRecords), (ms $s.ReadRecords), $(if ($null -ne $s.IndexBytes) { ([double]$s.IndexBytes / 1KB).ToString("N0", $invariant) } else { "–" }), (mb $s.BodyBytes), $hits, $(if ($null -ne $minRatio) { ([double]$minRatio).ToString("0.00", $invariant) } else { "–" }), (ms $s.WarmMs))
    }
}
add ""
add "「本文から読んだ」は、試作の形は本文インデックスから読んだバイト、今の製品はプロセスが読んだ量（索引を含む）。冷えの指標は、ボリュームが物理的に読んだ量 ÷ プロセスが読んだ量（1 MB 未満の読みでは見分けられない）。"
add ""
add "### 組ごとの 1 回目 (ms)"
add ""
add "| 語 | 形 | $((1..$Rounds | ForEach-Object { "組 $_" }) -join ' | ') |"
add "|---|---|$((1..$Rounds | ForEach-Object { '---:' }) -join '|')|"
foreach ($s in $summary) { add ("| {0} | {1} | {2} |" -f $s.Word, $s.Form, (($s.Rounds | ForEach-Object { ms $_ }) -join " | ")) }
add ""
# 同じ結果か（試作の形どうしで、ヒットの先頭・末尾の印が同じか）
$mismatch = New-Object System.Collections.Generic.List[string]
foreach ($w in $wordList) {
    $sigs = @($rows | Where-Object { $_.Word -eq $w.Name -and $_.Kind -ne "product" } | ForEach-Object { "$($_.Hits)|$($_.HitSample)" } | Select-Object -Unique)
    if ($sigs.Count -gt 1) { $mismatch.Add($w.Name) }
}
add $(if ($mismatch.Count) { "**試作の形どうしで結果が違う語: $($mismatch -join '、')**" } else { "試作の形どうしで、どの語も結果（件数・先頭と末尾の 3 件の行）が同じだった。" })
[System.IO.File]::WriteAllText((Join-Path $Out "summary.md"), ($md -join "`n") + "`n", $utf8)
[System.IO.File]::WriteAllText((Join-Path $Out "summary.json"), ([ordered]@{ Run = $run; Summary = $summary.ToArray() } | ConvertTo-Json -Depth 5), $utf8)
Write-Information ($md -join "`n")
