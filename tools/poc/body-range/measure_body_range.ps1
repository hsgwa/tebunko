# 本文インデックスの読み方を比べる PoC（製品には入れない）。poc-body-range.yml が、作った本文インデックスに対して 1 回起動する。
# 本文インデックスの形は変えずに、1 回目（冷えた状態）に本文から読む量と時間を、次の形で比べる。
#   whole-cs … 候補のファイルを頭から全部読み、全文に正規表現をかける（今の読み方を C# で）
#   range-cs … 候補の行の手前の点（-Every 行ごと。記録の表の代わり）へ Seek し、候補の行まで読み進めて、その行だけを照合する（C#）
#   whole-ps … 候補のファイルを、今の製品の searchContentIndexFiles で読む（1 スレッド。DLL の無い環境の今の読み方）
#   range-ps … range-cs と同じ読み方を PowerShell だけで（DLL の無い環境で途中から読むとき）
#   head-cs  … 索引で絞れない語: 全部のファイルを検索の順に頭から読む（C#・1 スレッド）。最初の 1 件・1 画面分・-PageHits 件までの時間
#   head-cs4・whole-cs4 … head-cs・whole-cs と同じだが、照合の前のファイルを 4 本のスレッドで先に読む（照合は検索の順に 1 本）
# 候補の行は、語の 2 文字の組を全部含む行（行まで絞る索引が返す行の仮の作り方。BodyRange.cs の Plan）。計測の前に、温まった状態で作る。
# 1 組（round）ごとに、形を測る前に毎回 OS のファイルキャッシュを空にする（-ColdCache。CI の実行機の上だけ）。組 0 は捨てる（Defender が初めてファイルを開く検査を受ける組）。
# 奇数の組は形を並べた順、偶数の組は逆の順に測る。冷えた 1 回の直後に、同じ形をもう 1 回（温まった状態）測る。
# whole-ps は、newTsvTextCache に載せた 2 回目（本文のキャッシュに載る場合）も測る。
# 結果は -Out の body_range.json と body_range.md。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$Words,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Rounds = 5,
    [int]$Every = 64,
    [int]$Limit = 10000,
    [int]$ScreenHits = 13,
    [int]$PageHits = 50,
    [int]$BufferChars = 4096,
    [string]$Names = "",
    [string]$Label = "",
    [switch]$ColdCache
)

$ErrorActionPreference = "Stop"
$perf = Join-Path $PSScriptRoot "..\..\perf"
. ([WildcardPattern]::Escape("$perf\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$perf\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$perf\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$perf\cold_cache.ps1".Replace('`', '``')))
if ($ColdCache -and !(isCiRunner)) { throw "-ColdCache は、GitHub のホストのランナーの上だけで使えます。" }
. ([WildcardPattern]::Escape((resolveTebunkoLib $Tool).Replace('`', '``')))
Add-Type -Path (Join-Path $PSScriptRoot "BodyRange.cs")
[void][System.IO.Directory]::CreateDirectory($Out)

# 測る語。Grams は行まで絞る索引が使う語の 2 文字の組（空は索引で絞れない語）。Stop: table は表がそろうまで（上限か終わり）、page は -PageHits 件まで。
# WholePs = $false の語は、今の製品の読み方（whole-ps）を測らない（全部のファイルを 1 スレッドで読むので遅い。今の製品の数字は measure_search.ps1 の run で見る）
$wordSpecs = @(
    @{ Name = "0 件"; Grams = @("該当", "当無", "無し"); Stop = "table"; WholePs = $true }
    @{ Name = "まれ"; Grams = @("見積", "積書"); Stop = "table"; WholePs = $true }
    @{ Name = "正規表現（文字あり）"; Grams = @("見積"); Stop = "table"; WholePs = $true }
    @{ Name = "散らばる組"; Grams = @("契約", "約書"); Stop = "table"; WholePs = $true }
    @{ Name = "散らばる組（4 文字）"; Grams = @("請求", "求明", "明細"); Stop = "table"; WholePs = $true }
    @{ Name = "多い（行の 5%）"; Grams = @("注文"); Stop = "table"; WholePs = $true }
    @{ Name = "上限近くに散らばる"; Grams = @("納品"); Stop = "table"; WholePs = $false }
    @{ Name = "散らばる語"; Grams = @("散在", "在計", "計測", "測語"); Stop = "table"; WholePs = $true }
    @{ Name = "大量"; Grams = @(); Stop = "page"; WholePs = $false }
    @{ Name = "正規表現"; Grams = @(); Stop = "page"; WholePs = $false }
    @{ Name = "1 文字（頭に近い）"; Grams = @(); Stop = "page"; WholePs = $false }
    @{ Name = "1 文字（後ろだけ）"; Grams = @(); Stop = "page"; WholePs = $false }
)
$table = @{}
$lines = [System.IO.File]::ReadAllLines($Words, [System.Text.Encoding]::UTF8)
foreach ($row in ($lines | Select-Object -Skip 1)) {
    $cols = $row.Split("`t")
    if ($cols.Count -ge 3) { $table[$cols[0]] = @{ Word = $cols[1]; Regex = ($cols[2] -eq "true") } }
}
$selected = @($Names.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$wordSpecs = @($wordSpecs | Where-Object { $table.ContainsKey($_.Name) -and ($selected.Count -eq 0 -or $selected -contains $_.Name) })
foreach ($spec in $wordSpecs) {
    $spec.Word = $table[$spec.Name].Word
    $spec.Search = newSearchRegex $spec.Word (!$table[$spec.Name].Regex) $false
}

# 検索の順の本文インデックスのファイル（今の製品の列挙と同じ順）
$entries = @(getTebunkoProperty (getContentIndexFiles @($Index)) @("ContentIndexFiles"))
$volume = getVolumeName $Index
[void](getReadCounters $volume)
if ($ColdCache) { initFileCacheClearer }

# 用意（計測の外）: 点・場所の表・語ごとの候補の行
$gramArgs = [string[][]]@($wordSpecs | ForEach-Object { , [string[]]@($_.Grams) })
$watch = [System.Diagnostics.Stopwatch]::StartNew()
$plans = [TebunkoPoc.BrFilePlan[]]@(foreach ($e in $entries) { [TebunkoPoc.BodyRange]::Plan($e.Path, [long]$e.Size, $gramArgs, $Every) })
$planSeconds = $watch.Elapsed.TotalSeconds
$totalBytes = 0L; $totalLines = 0L; $totalPoints = 0L
foreach ($p in $plans) { $totalBytes += $p.Size; $totalLines += $p.TotalLines; $totalPoints += $p.Points.Length }
Write-Information ("用意: ファイル {0:N0}・{1:N0} MB・行 {2:N0}・点 {3:N0}（{4:N1} 秒）" -f $plans.Count, ($totalBytes / 1MB), $totalLines, $totalPoints, $planSeconds) -InformationAction Continue

$placeKeys = @("シート", "ページ", "スライド", "部分")
function invokeRangeReadPs($files, [int]$word, [regex]$regex, [int]$max) {
    # range-cs と同じ読み方を PowerShell だけで。@{ Hits; FilesOpened; Seeks; Truncated } を返す
    $hits = [System.Collections.Generic.List[psobject]]::new()
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $encoding = [System.Text.UnicodeEncoding]::new($false, $false)
    $mark = [char]0x1E
    $opened = 0; $seeks = 0; $truncated = $false
    foreach ($f in $files) {
        $plan = $plans[$f]
        $targets = $plan.Lines[$word]
        if ($targets.Length -eq 0) { continue }
        $points = $plan.Points
        $places = $plan.Places
        $entry = $entries[$f]
        $stream = [System.IO.FileStream]::new($plan.Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share, 4096)
        $reader = [System.IO.StreamReader]::new($stream, $encoding, $false, 16384)
        $opened++
        try {
            $cur = -1; $place = -1; $nextPlace = 0; $number = 0
            foreach ($target in $targets) {
                $lo = 0; $hi = $points.Length - 1
                while ($lo -lt $hi) {
                    $mid = ($lo + $hi + 1) -shr 1
                    if ($points[$mid].Line -le $target) { $lo = $mid } else { $hi = $mid - 1 }
                }
                $p = $points[$lo]
                if ($cur -lt 0 -or $p.Line -gt $cur) {
                    [void]$stream.Seek(2L + 2L * $p.Char, [System.IO.SeekOrigin]::Begin)
                    $reader.DiscardBufferedData()
                    $seeks++
                    $cur = $p.Line; $place = $p.Place; $nextPlace = $p.NextPlace; $number = $p.Number
                }
                while ($cur -le $target) {
                    $line = $reader.ReadLine()
                    if ($null -eq $line) { $cur = [int]::MaxValue; break }
                    $n = -1
                    if ($line.Length -gt 0 -and $line[0] -eq $mark) {
                        $eq = $line.IndexOf("=")
                        if ($eq -gt 2) {
                            $key = $line.Substring(2, $eq - 2)
                            if ($key -eq "ファイル名") { $place = -1 }
                            elseif ($placeKeys -contains $key) { $place = $nextPlace; $nextPlace++; $number = $places[$place].FirstLine }
                            elseif ($place -ge 0) { $number = $places[$place].FirstLine }
                        }
                    } elseif ($place -ge 0) {
                        $n = $number; $number++
                    }
                    if ($cur -eq $target -and $n -ge 0 -and $regex.IsMatch($line)) {
                        $hits.Add([pscustomobject]@{
                            Root = $entry.Root; RelPath = $entry.RelPath; RelDir = $entry.RelDir; FileName = $places[$place].Book
                            Book = $places[$place].Book; Location = $places[$place].Meta; LineNumber = $n; Line = $line
                        })
                    }
                    $cur++
                }
                if ($max -ge 0 -and $hits.Count -gt $max) { $truncated = $true; break }
            }
        } finally {
            $reader.Dispose()
        }
        if ($truncated) { break }
    }
    return @{ Hits = $hits; FilesOpened = $opened; Seeks = $seeks; Truncated = $truncated }
}

function getHitKeys($hits) {
    # 当たりの比べ（行番号と行の文字列。並びによらない）
    $keys = [System.Collections.Generic.List[string]]::new()
    foreach ($h in $hits) { $keys.Add("$($h.LineNumber)`t$($h.Line)") }
    $keys.Sort([System.StringComparer]::Ordinal)
    return ($keys -join "`n")
}

function invokeForm([string]$form, $spec, [int]$w, [int[]]$files, [int]$stopAt, $cache) {
    # 1 回測る。@{ Ms; FirstHitMs; ScreenMs; PageMs; Hits; Keys; ... } を返す
    $search = $spec.Search
    $r = [ordered]@{ Form = $form }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    switch ($form) {
        "whole-cs" { $run = [TebunkoPoc.BodyRange]::ReadWhole($plans, $files, $search.TextRegex, $Limit, $ScreenHits, $PageHits, $stopAt) }
        "head-cs" { $run = [TebunkoPoc.BodyRange]::ReadWhole($plans, $files, $search.TextRegex, $Limit, $ScreenHits, $PageHits, $stopAt) }
        "head-cs4" { $run = [TebunkoPoc.BodyRange]::ReadWhole($plans, $files, $search.TextRegex, $Limit, $ScreenHits, $PageHits, $stopAt, 4) }
        "whole-cs4" { $run = [TebunkoPoc.BodyRange]::ReadWhole($plans, $files, $search.TextRegex, $Limit, $ScreenHits, $PageHits, $stopAt, 4) }
        "range-cs" { $run = [TebunkoPoc.BodyRange]::ReadRange($plans, $files, $w, $search.Regex, $Limit, $ScreenHits, $PageHits, $stopAt, $BufferChars) }
        "whole-ps" {
            $subset = [hashtable[]]@(foreach ($f in $files) { $entries[$f] })
            $found = searchContentIndexFiles $subset 0 $subset.Count $search.Regex $Limit $search.TextRegex $search.ScanMode $cache $null $null (newPlaceExclude $true $true)
            $run = @{ Hits = $found.Hits; FilesOpened = $subset.Count; Truncated = ($found.Hits.Count -gt $Limit) }
        }
        "range-ps" { $run = invokeRangeReadPs $files $w $search.Regex $Limit }
    }
    $r.Ms = [Math]::Round($watch.Elapsed.TotalMilliseconds, 1)
    $r.Hits = $run.Hits.Count
    $r.Truncated = [bool]$run.Truncated
    $r.FilesOpened = $run.FilesOpened
    if ($form -like "*-cs*") {
        foreach ($k in @("FirstHitMs", "ScreenMs", "PageMs")) { $r[$k] = $(if ($run.$k -ge 0) { [Math]::Round($run.$k, 1) } else { $null }) }
        $r.OpenMs = [Math]::Round($run.OpenMs, 1); $r.ReadMs = [Math]::Round($run.ReadMs, 1)
        $r.BytesRequested = $run.BytesRequested; $r.Seeks = $run.Seeks; $r.LinesParsed = $run.LinesParsed
    } elseif ($form -eq "range-ps") {
        $r.Seeks = $run.Seeks
    }
    $r.Keys = getHitKeys $run.Hits
    return $r
}

function measureOnce([string]$form, $spec, [int]$w, [int[]]$files, [int]$stopAt, [bool]$cold, $cache) {
    # 冷えた（cold なら空にした直後の）1 回を、読んだ量の数えつきで測る
    $clear = $null
    if ($cold) { $clear = clearFileCache }
    $before = getReadCounters $volume
    $r = invokeForm $form $spec $w $files $stopAt $cache
    $io = getColdRatio $before (getReadCounters $volume)
    $r.ClearSeconds = $clear
    $r.VolumeReadBytes = $io.VolumeReadBytes; $r.ProcessReadBytes = $io.ProcessReadBytes; $r.ColdRatio = $io.ColdRatio
    return $r
}

$results = New-Object System.Collections.Generic.List[object]
for ($w = 0; $w -lt $wordSpecs.Count; $w++) {
    $spec = $wordSpecs[$w]
    $head = ($spec.Grams.Count -eq 0)
    $all = [int[]](0..($plans.Count - 1))
    [int[]]$files = if ($head) { $all } else { [int[]]@(for ($i = 0; $i -lt $plans.Count; $i++) { if ($plans[$i].Lines[$w].Length -gt 0) { $i } }) }
    if ($null -eq $files) { [int[]]$files = @() }
    $candidateLines = 0L; $docFiles = 0; $candidateBytes = 0L
    if (!$head) {
        foreach ($i in $files) { $candidateLines += $plans[$i].Lines[$w].Length; $candidateBytes += $plans[$i].Size }
        foreach ($p in $plans) { if ($p.DocHas[$w]) { $docFiles++ } }
    }
    $forms = if ($head) { @("head-cs", "head-cs4") } elseif ($spec.WholePs) { @("whole-cs", "range-cs", "whole-ps", "range-ps") } else { @("whole-cs", "whole-cs4", "range-cs", "range-ps") }
    $stopAt = if ($spec.Stop -eq "page") { $PageHits } else { 0 }
    Write-Information ("{0}: 候補のファイル {1:N0}（{2:N0} MB）・候補の行 {3:N0}・文書まで絞ったファイル {4:N0}" -f $spec.Name, $files.Count, ($candidateBytes / 1MB), $candidateLines, $docFiles) -InformationAction Continue
    $runs = New-Object System.Collections.Generic.List[object]
    $reference = $null
    for ($round = 0; $round -le $Rounds; $round++) {
        $order = [string[]]@($forms)
        if ($round % 2 -eq 0) { [array]::Reverse($order) }
        foreach ($form in $order) {
            $r = measureOnce $form $spec $w $files $stopAt ([bool]$ColdCache) $null
            $warm = measureOnce $form $spec $w $files $stopAt $false $null
            $r.WarmMs = $warm.Ms
            $r.WarmColdRatio = $warm.ColdRatio
            if ($form -eq "whole-ps") {
                # 本文のキャッシュ（newTsvTextCache）に載る場合: 1 回読んで載せ、2 回目を測る
                $cache = newTsvTextCache
                [void](invokeForm $form $spec $w $files $stopAt $cache)
                $r.WarmCachedMs = (invokeForm $form $spec $w $files $stopAt $cache).Ms
            }
            $r.Round = $round
            if ($round -eq 1 -and $form -eq $forms[0]) { $reference = $r.Keys }
            $r.SameHits = $(if ($null -ne $reference -and $spec.Stop -eq "table") { $r.Keys -ceq $reference } else { $null })
            $r.Remove("Keys")
            $runs.Add($r)
            Write-Information ("  組 {0} {1}: {2:N0} ms（{3} 件・{4} ファイル）割合 {5}・温まった {6:N0} ms" -f $round, $form, $r.Ms, $r.Hits, $r.FilesOpened, $r.ColdRatio, $r.WarmMs) -InformationAction Continue
        }
    }
    $results.Add([ordered]@{
        Name = $spec.Name; Word = $spec.Word; Grams = $spec.Grams; Stop = $spec.Stop; Head = $head
        CandidateFiles = $files.Count; CandidateMB = [Math]::Round($candidateBytes / 1MB, 1); CandidateLines = $candidateLines; DocFiles = $docFiles
        Runs = $runs.ToArray()
    })
}

$cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1)
$defender = $null
try { $defender = getDefenderState } catch { $defender = $null }
$result = [ordered]@{
    Label = $Label; Cpu = $cpu.Name.Trim(); Cores = [Environment]::ProcessorCount; ColdCache = [bool]$ColdCache; Defender = $defender
    Rounds = $Rounds; Every = $Every; Limit = $Limit; ScreenHits = $ScreenHits; PageHits = $PageHits; BufferChars = $BufferChars
    Files = $plans.Count; TotalMB = [Math]::Round($totalBytes / 1MB, 1); TotalLines = $totalLines; Points = $totalPoints; PlanSeconds = [Math]::Round($planSeconds, 1)
    Words = $results.ToArray()
}
[System.IO.File]::WriteAllText((Join-Path $Out "body_range.json"), ($result | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))

# 表: 語・形ごとに、組 1 以降の中央値
function med($runs, [string]$key) {
    $s = getStats ([double[]]@($runs | ForEach-Object { $_.$key } | Where-Object { $null -ne $_ }))
    if ($null -eq $s) { return "–" }
    return ("{0:N0}" -f $s.Median)
}
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 本文の読み方の比べ（$Label）")
$md.Add("")
$md.Add("CPU: $($result.Cpu)（$($result.Cores) コア）・冷えた 1 回目: $([bool]$ColdCache)・ファイル $($result.Files)・$($result.TotalMB) MB・点は $Every 行ごと・組 $Rounds（組 0 は捨てる）・1 画面 $ScreenHits 件・$PageHits 件")
$md.Add("")
$md.Add("| 語 | 候補のファイル | 候補の行 | 文書まで | 形 | 冷えた ms | 最初の 1 件 | 1 画面 | $PageHits 件 | 開く ms | 読む ms | 頼んだ MB | ボリューム MB | 割合 | 温まった ms | キャッシュ ms | 件数 | 同じ当たり |")
$md.Add("|---|---:|---:|---:|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|")
foreach ($word in $results) {
    $forms = @($word.Runs | ForEach-Object { $_.Form } | Select-Object -Unique)
    foreach ($form in $forms) {
        $rs = @($word.Runs | Where-Object { $_.Form -eq $form -and $_.Round -ge 1 })
        $mb = getStats ([double[]]@($rs | ForEach-Object { $_.BytesRequested } | Where-Object { $null -ne $_ }))
        $vol = getStats ([double[]]@($rs | ForEach-Object { $_.VolumeReadBytes } | Where-Object { $null -ne $_ }))
        $ratio = getStats ([double[]]@($rs | ForEach-Object { $_.ColdRatio } | Where-Object { $null -ne $_ }))
        $same = @($rs | ForEach-Object { $_.SameHits } | Where-Object { $null -ne $_ })
        $sameText = if ($same.Count -eq 0) { "–" } elseif (@($same | Where-Object { !$_ }).Count -eq 0) { "はい" } else { "**いいえ**" }
        $md.Add(("| {0} | {1:N0} | {2:N0} | {3:N0} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} | {12} | {13} | {14} | {15} | {16} | {17} |" -f $word.Name, $word.CandidateFiles, $word.CandidateLines, $word.DocFiles, $form,
            (med $rs "Ms"), (med $rs "FirstHitMs"), (med $rs "ScreenMs"), (med $rs "PageMs"), (med $rs "OpenMs"), (med $rs "ReadMs"),
            $(if ($mb) { "{0:N1}" -f ($mb.Median / 1MB) } else { "–" }), $(if ($vol) { "{0:N1}" -f ($vol.Median / 1MB) } else { "–" }), $(if ($ratio) { "{0:N2}" -f $ratio.Median } else { "–" }),
            (med $rs "WarmMs"), (med $rs "WarmCachedMs"), $rs[0].Hits, $sameText))
    }
}
$md.Add("")
$md.Add("組 0（Defender が初めて開くファイルの検査を含む）の冷えた ms:")
$md.Add("")
foreach ($word in $results) {
    $r0 = @($word.Runs | Where-Object { $_.Round -eq 0 } | ForEach-Object { "$($_.Form) $([Math]::Round($_.Ms))" })
    $md.Add("- $($word.Name): $($r0 -join '・')")
}
[System.IO.File]::WriteAllText((Join-Path $Out "body_range.md"), ($md -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
