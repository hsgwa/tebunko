# 索引と本文インデックスの大きさ・メモリのピークを上限と比べる部品。tools\measure_perf.ps1 が結果（result.json の Limits）と Summary に使う。
# 上限を超えたら、measure_perf.ps1 が結果を書いた後に失敗にする。上限が 0 以下の項目と、値が測れなかった項目は判定しない（理由を Notes に書く）。
#   索引の大きさ … gram 索引の合計 ÷ 本文インデックスの合計（設計の前提『索引は本文インデックスより大きくしない』）。上限は -MaxGramRatio（既定 1.0）。判定はバイトで行い、丸めた比は表示だけに使う
#   メモリのピーク … インデックス作成のプロセス（pack と gram 索引の作成）と、検索のプロセス（語ごと。そのうち最大）のワーキングセットのピーク

function getPerfLimitResult {
    # 大きさとメモリのピークを上限と比べた結果。Problems が空でなければ失敗
    param (
        $indexResult,
        $search,
        [double]$maxGramRatio,
        [double]$maxIndexPeakMB,
        [double]$maxSearchPeakMB
    )

    $problems = New-Object System.Collections.Generic.List[string]
    $notes = New-Object System.Collections.Generic.List[string]
    $contentMB = $null
    $gramMB = $null
    $gramRatio = $null
    $indexPeak = $null
    $contentBytes = $null
    $gramBytes = $null
    if ($null -ne $indexResult) {
        $contentMB = $indexResult.ContentMB
        $contentBytes = $indexResult.ContentBytes
        if ($indexResult.Gram -and !$indexResult.Gram.Skipped) { $gramMB = $indexResult.Gram.MB; $gramBytes = $indexResult.Gram.Bytes }
        $indexPeak = $indexResult.PeakWorkingSetMB
    }
    # 比はバイトで求める（MB は 0.1 で丸めているので、小さな置き場では 0 になる）。丸めた比（GramRatio）は表示だけに使い、判定は丸めないバイトで行う
    if ($null -ne $gramBytes -and $null -ne $contentBytes -and [double]$contentBytes -gt 0) { $gramRatio = [Math]::Round([double]$gramBytes / [double]$contentBytes, 3) }
    $searchPeaks = @(@($search) | Where-Object { $null -ne $_ -and $null -ne $_.PeakWorkingSetMB } | ForEach-Object { [double]$_.PeakWorkingSetMB })
    $searchPeak = $(if ($searchPeaks.Count) { ($searchPeaks | Measure-Object -Maximum).Maximum } else { $null })
    $searchPeakWord = $(if ($searchPeaks.Count) { [string](@($search | Where-Object { $null -ne $_ -and [double]$_.PeakWorkingSetMB -eq $searchPeak })[0].Name) } else { $null })

    # 索引の大きさの合否（判定しなかったときは $null）。Summary の表もこれを見る（丸めた比では比べない）
    $gramOver = $null
    if ($maxGramRatio -le 0) { $notes.Add("索引の大きさは判定しない（上限を指定していない）") }
    elseif ($null -eq $gramRatio) { $notes.Add("索引の大きさは判定しない（$(if ($null -eq $gramBytes) { 'gram 索引を作っていない' } else { '本文インデックスの大きさが測れない' })）") }
    else { $gramOver = ([double]$gramBytes -gt [double]$contentBytes * $maxGramRatio) }
    if ($gramOver) { $problems.Add(("索引の大きさ: gram 索引 {0:N1} MB が本文インデックス {1:N1} MB の {2:N3} 倍で、上限 {3} 倍を超える" -f [double]$gramMB, [double]$contentMB, $gramRatio, $maxGramRatio)) }

    foreach ($item in @(
            @{ Name = "インデックス作成のメモリのピーク"; Value = $indexPeak; Max = $maxIndexPeakMB; Suffix = " " },
            @{ Name = "検索のメモリのピーク"; Value = $searchPeak; Max = $maxSearchPeakMB; Suffix = $(if ($searchPeakWord) { "（語 $searchPeakWord）" } else { " " }) })) {
        if ($item.Max -le 0) { $notes.Add("$($item.Name)は判定しない（上限を指定していない）"); continue }
        if ($null -eq $item.Value) { $notes.Add("$($item.Name)は判定しない（測っていない）"); continue }
        if ([double]$item.Value -gt $item.Max) { $problems.Add(("{0}: {1:N1} MB{2}が上限 {3:N0} MB を超える" -f $item.Name, [double]$item.Value, $item.Suffix, $item.Max)) }
    }

    return [ordered]@{
        ContentMB = $contentMB; ContentBytes = $contentBytes; GramMB = $gramMB; GramBytes = $gramBytes; GramRatio = $gramRatio; MaxGramRatio = $maxGramRatio; GramOver = $gramOver
        IndexPeakWorkingSetMB = $indexPeak; MaxIndexPeakMB = $maxIndexPeakMB
        SearchPeakWorkingSetMB = $searchPeak; SearchPeakWord = $searchPeakWord; MaxSearchPeakMB = $maxSearchPeakMB
        Problems = $problems.ToArray(); Notes = $notes.ToArray()
    }
}

function getPerfLimitLines {
    # Summary の「大きさとメモリの上限」の節の行
    param (
        $limits
    )

    function cell($value, [string]$format) { if ($null -eq $value) { return "–" }; return ($format -f [double]$value) }
    function maxCell([double]$max, [string]$format) { if ($max -le 0) { return "判定しない" }; return ($format -f $max) }
    function judge($value, [double]$max) { if ($max -le 0 -or $null -eq $value) { return "–" }; if ([double]$value -gt $max) { return "**超える**" }; return "内" }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("## 大きさとメモリの上限")
    $lines.Add("")
    $lines.Add("上限を超えた項目があれば、結果を書いた後に失敗にする。索引の大きさは gram 索引の合計 ÷ 本文インデックスの合計（設計の前提『索引は本文インデックスより大きくしない』）。メモリはプロセスのワーキングセットのピーク（検索は語ごとのプロセスのうち最大）。")
    $lines.Add("")
    $lines.Add("| 項目 | 値 | 上限 | 判定 |")
    $lines.Add("|---|---|---|---|")
    $lines.Add(("| 本文インデックスの合計 | {0} | – | – |" -f (cell $limits.ContentMB "{0:N1} MB")))
    $lines.Add(("| gram 索引の合計 | {0} | – | – |" -f (cell $limits.GramMB "{0:N1} MB")))
    $lines.Add(("| 索引 ÷ 本文 | {0} | {1} | {2} |" -f (cell $limits.GramRatio "{0:N3} 倍"), (maxCell $limits.MaxGramRatio "{0} 倍"), $(if ($null -eq $limits.GramOver) { "–" } elseif ($limits.GramOver) { "**超える**" } else { "内" })))
    $lines.Add(("| インデックス作成のメモリのピーク | {0} | {1} | {2} |" -f (cell $limits.IndexPeakWorkingSetMB "{0:N0} MB"), (maxCell $limits.MaxIndexPeakMB "{0:N0} MB"), (judge $limits.IndexPeakWorkingSetMB $limits.MaxIndexPeakMB)))
    $lines.Add(("| 検索のメモリのピーク{0} | {1} | {2} | {3} |" -f $(if ($limits.SearchPeakWord) { "（$($limits.SearchPeakWord)）" } else { "" }), (cell $limits.SearchPeakWorkingSetMB "{0:N0} MB"), (maxCell $limits.MaxSearchPeakMB "{0:N0} MB"), (judge $limits.SearchPeakWorkingSetMB $limits.MaxSearchPeakMB)))
    $items = @(@(@($limits.Problems) | Where-Object { $_ } | ForEach-Object { "- **$_**" }) + @(@($limits.Notes) | Where-Object { $_ } | ForEach-Object { "- $_" }))
    if ($items.Count) { $lines.Add(""); foreach ($i in $items) { $lines.Add($i) } }
    return , $lines.ToArray()
}
