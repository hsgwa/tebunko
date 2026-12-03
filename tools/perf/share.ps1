# 共有フォルダの条件（perf.yml の入力 share。measure_perf.ps1 -ShareIndex）の結果を作る部品。
# 同じ本文インデックスを、ローカルのパスと共有のパス（\\<ホスト名>\<共有>\…）の両方で、同じ run の中で測り、共有 ÷ ローカルの比を出す。
# 比べるのは、検索（語ごとの新しいプロセスの 1 回目と 2 回目。表がそろうまで（ShownMs）と数え終わるまで（TotalMs））と、全件の出力（形式ごとの中央値と 1 回目）。
# 呼ぶ前に perf_common.ps1（getStats）と cold_cache.ps1（newColdResult・getColdProblems・formatReadBytes・formatColdStatus）を読み込んでおく。

function getShareRatio($local, $share) {
    # 共有 ÷ ローカルの比（小数 2 桁）。どちらかが無い・ローカルが 0 以下なら $null
    if ($null -eq $local -or $null -eq $share -or [double]$local -le 0) { return $null }
    return [Math]::Round([double]$share / [double]$local, 2)
}

function newSharePair($local, $share) {
    # ローカルと共有の値と、その比
    return [ordered]@{ Local = $local; Share = $share; Ratio = (getShareRatio $local $share) }
}

function getShareHitTotal($rows) {
    # 比べに使う検索の総数（HitTotal）。1 回目から順に、数え終えた（0 以上の）最初の回の値。どの回も時間切れなら -1、数えない版（どの回も $null）なら $null
    $timedOut = $false
    foreach ($r in @($rows)) {
        if ($null -eq $r -or $null -eq $r.HitTotal) { continue }
        if ([double]$r.HitTotal -ge 0) { return $r.HitTotal }
        $timedOut = $true
    }
    if ($timedOut) { return -1 }
    return $null
}

function newShareSearchResult {
    # 1 つの語の、ローカルと共有の検索の生の結果（measure_search.ps1 の JSON）から、1 回目と 2 回目の比べを作る。
    # coldCache なら、共有の側の冷えた 1 回目（ShareCold）も、ローカルと同じ線で作る（2 回目は、1 回目に読まなかった部分がまだ冷えていることがあるが、そのまま出す）
    param (
        $localRaw,
        $shareRaw,
        [bool]$coldCache,
        [double]$coldMinRatio
    )

    $l = @($localRaw.Searches)
    $s = @($shareRaw.Searches)
    function rowValue($rows, [int]$index, [string]$key) { if ($rows.Count -le $index) { return $null }; return $rows[$index].$key }
    return [ordered]@{
        Name = [string]$localRaw.Name; Hits = $l[0].Hits; ShareHits = $s[0].Hits; Truncated = [bool]$l[0].Truncated; ShareTruncated = [bool]$s[0].Truncated
        HitTotal = (getShareHitTotal $l); ShareHitTotal = (getShareHitTotal $s)
        Route = [string]$l[0].Route; ShareRoute = [string]$s[0].Route
        FirstShownMs = newSharePair (rowValue $l 0 "ShownMs") (rowValue $s 0 "ShownMs")
        SecondShownMs = newSharePair (rowValue $l 1 "ShownMs") (rowValue $s 1 "ShownMs")
        FirstTotalMs = newSharePair (rowValue $l 0 "TotalMs") (rowValue $s 0 "TotalMs")
        SecondTotalMs = newSharePair (rowValue $l 1 "TotalMs") (rowValue $s 1 "TotalMs")
        ShareFirstProcessReadBytes = $s[0].ProcessReadBytes
        ShareCold = $(if ($coldCache) { newColdResult $s[0] @($s | Select-Object -Skip 2) $coldMinRatio } else { $null })
        PeakWorkingSetMB = newSharePair $localRaw.PeakWorkingSetMB $shareRaw.PeakWorkingSetMB
    }
}

function newShareFullExportResult {
    # 全件の出力の、ローカルと共有の集計（newFullExportResult の結果）から、形式ごとの比べを作る。どちらかが無ければ $null
    param (
        $local,
        $share
    )

    if ($null -eq $local -or $null -eq $share) { return $null }
    $formats = New-Object System.Collections.Generic.List[object]
    foreach ($f in @($local.Formats)) {
        $sf = @($share.Formats | Where-Object { $_.Format -eq $f.Format }) | Select-Object -First 1
        $formats.Add([ordered]@{
            Format = [string]$f.Format
            Ms = newSharePair $(if ($f.Ms) { $f.Ms.Median } else { $null }) $(if ($sf -and $sf.Ms) { $sf.Ms.Median } else { $null })
            FirstMs = newSharePair $f.FirstMs $(if ($sf) { $sf.FirstMs } else { $null })
            Written = $f.Written; ShareWritten = $(if ($sf) { $sf.Written } else { $null })
            ShareFailures = $(if ($sf) { $sf.Failures } else { $null })
        })
    }
    return [ordered]@{ Name = [string]$local.Name; HitTotal = $local.HitTotal; ShareHitTotal = $share.HitTotal; SearchMs = newSharePair $local.SearchMs $share.SearchMs; Formats = $formats.ToArray() }
}

function getShareProblems {
    # 共有の側の結果が、ローカルと同じ答えを出したかを確かめる（速さは合否にしない）。外れた理由の文の一覧（空なら合格）。
    #   検索のヒット件数がローカルと違う・検索の総数（HitTotal。上限で打ち切った語でもヒット件数は上限で合うので、総数で比べる。どちらかが数えていない（$null）・時間切れ（-1）の回は比べない）がローカルと違う・全件の出力の総数がローカルと違う・共有の側の全件の出力が全件を書けなかった（getFullExportProblems の理由）
    param (
        $words,
        $fullExport,
        [string[]]$shareFullExportProblems = @()
    )

    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($w in @($words)) {
        if ($null -eq $w) { continue }
        if ([string]$w.Hits -ne [string]$w.ShareHits) { $problems.Add("共有の検索 $($w.Name): ヒット件数 $($w.ShareHits) が、ローカルの $($w.Hits) と合わない") }
        if ($null -ne $w.HitTotal -and $null -ne $w.ShareHitTotal -and [double]$w.HitTotal -ge 0 -and [double]$w.ShareHitTotal -ge 0 -and [double]$w.HitTotal -ne [double]$w.ShareHitTotal) {
            $problems.Add("共有の検索 $($w.Name): 総数 $($w.ShareHitTotal) が、ローカルの $($w.HitTotal) と合わない")
        }
    }
    if ($null -ne $fullExport -and [string]$fullExport.HitTotal -ne [string]$fullExport.ShareHitTotal) {
        $problems.Add("共有の全件の出力: 総数 $($fullExport.ShareHitTotal) が、ローカルの $($fullExport.HitTotal) と合わない")
    }
    foreach ($p in @($shareFullExportProblems)) { if ($p) { $problems.Add("共有の全件の出力: $p") } }
    return $problems.ToArray()
}

function getShareColdProblems($words) {
    # 共有の側の検索で、冷えていなかった語（getColdProblems と同じ判定。名前に「共有」を付ける）
    $search = @(@($words) | Where-Object { $null -ne $_ } | ForEach-Object { [pscustomobject]@{ Name = "共有 $($_.Name)"; Cold = $_.ShareCold } })
    return @(getColdProblems $search)
}

function formatSharePair($pair, [string]$unit = " ms") {
    # 「ローカル／共有（比）」の形。値が無ければ「–」
    if ($null -eq $pair) { return "–" }
    $local = $(if ($null -ne $pair.Local) { "{0:N0}" -f [double]$pair.Local } else { "–" })
    $share = $(if ($null -ne $pair.Share) { "{0:N0}" -f [double]$pair.Share } else { "–" })
    $ratio = $(if ($null -ne $pair.Ratio) { "{0:N2} 倍" -f [double]$pair.Ratio } else { "–" })
    return "$local／$share$unit（$ratio）"
}

function formatShareCount($value) {
    # 総数の表示。数えていない（$null）は「–」、時間切れ（-1）は「時間切れ」
    if ($null -eq $value) { return "–" }
    if ([double]$value -lt 0) { return "時間切れ" }
    return ("{0:N0}" -f [double]$value)
}

function getShareLines {
    # Summary の「共有フォルダ」の節の行
    param (
        $share,
        [bool]$coldCache
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $firstNote = $(if ($coldCache) { "。OS のファイルキャッシュを空にした冷えた 1 回目" } else { "" })
    $lines.Add("## 共有フォルダ")
    $lines.Add("")
    $lines.Add("同じ本文インデックス（gram 索引の置き場を含むワークスペース）を、ネットワークの共有のパス（ホスト名の UNC）で指して、ローカルのパスと同じ引数で測った（共有の側はローカルの後に測った）。値は「ローカル／共有（共有 ÷ ローカル）」。検索は語ごとの新しいプロセスの 1 回目（画面を開いた直後に当たる$firstNote）と 2 回目。全件の出力の結果のファイルは、どちらもローカルに書いた。速さは合否にしない。答え（ヒット件数・検索の総数・全件の出力の総数と書いた件数）がローカルと違えば、結果を書いた後に計測を失敗にする。")
    $lines.Add("")
    $lines.Add("| 語 | ヒット件数（ローカル／共有） | 総数（ローカル／共有） | 経路（ローカル／共有） | 表がそろうまで 1 回目 | 表がそろうまで 2 回目 | 数え終わるまで 1 回目 | 数え終わるまで 2 回目 |")
    $lines.Add("|---|---|---|---|---|---|---|---|")
    foreach ($w in @($share.Words)) {
        $lines.Add(("| {0} | {1}{3}／{2}{10} | {11}／{12} | {4}／{5} | {6} | {7} | {8} | {9} |" -f $w.Name, $w.Hits, $w.ShareHits, $(if ($w.Truncated) { "+" } else { "" }),
            $(if ($w.Route) { $w.Route } else { "–" }), $(if ($w.ShareRoute) { $w.ShareRoute } else { "–" }),
            (formatSharePair $w.FirstShownMs), (formatSharePair $w.SecondShownMs), (formatSharePair $w.FirstTotalMs), (formatSharePair $w.SecondTotalMs),
            $(if ($w.ShareTruncated) { "+" } else { "" }), (formatShareCount $w.HitTotal), (formatShareCount $w.ShareHitTotal)))
    }
    if ($coldCache) {
        $lines.Add("")
        $lines.Add("共有の側の冷えた 1 回目（割合は、共有の元のフォルダのボリュームが物理的に読んだ量 ÷ プロセスが読んだ量。線はローカルと同じ）:")
        $lines.Add("")
        $lines.Add("| 語 | ボリュームが読んだ量 | プロセスが読んだ量 | 割合 | 冷えていたか |")
        $lines.Add("|---|---|---|---|---|")
        foreach ($w in @($share.Words)) {
            $c = $w.ShareCold
            if ($null -eq $c) { continue }
            $lines.Add(("| {0} | {1} | {2} | {3} | {4} |" -f $w.Name, (formatReadBytes $c.VolumeReadBytes), (formatReadBytes $c.ProcessReadBytes),
                $(if ($null -ne $c.ColdRatio) { "{0:N2}" -f $c.ColdRatio } else { "–" }), (formatColdStatus $c)))
        }
    }
    $fe = $share.FullExport
    if ($fe) {
        $lines.Add("")
        $lines.Add(("全件の出力（語「{0}」。総数 ローカル {1:N0}／共有 {2:N0}。前の検索 {3}）:" -f $fe.Name, [double]$fe.HitTotal, [double]$fe.ShareHitTotal, (formatSharePair $fe.SearchMs)))
        $lines.Add("")
        $lines.Add("| 形式 | 書いた件数（ローカル／共有） | 共有で書けなかった回数 | 中央値 | 1 回目 |")
        $lines.Add("|---|---|---|---|---|")
        foreach ($f in @($fe.Formats)) {
            $lines.Add(("| {0} | {1:N0}／{2} | {3} | {4} | {5} |" -f $f.Format, [double]$f.Written, $(if ($null -ne $f.ShareWritten) { "{0:N0}" -f [double]$f.ShareWritten } else { "–" }),
                $(if ($null -ne $f.ShareFailures) { $f.ShareFailures } else { "–" }), (formatSharePair $f.Ms), (formatSharePair $f.FirstMs)))
        }
    }
    if (@($share.Problems).Count) { $lines.Add(""); $lines.Add("**" + (@($share.Problems) -join "／") + "**") }
    return $lines.ToArray()
}
