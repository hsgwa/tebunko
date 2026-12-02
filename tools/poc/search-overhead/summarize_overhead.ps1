# PoC（製品には入れない）: measure_overhead.ps1 の結果（-Raw の overhead-*.json）を、語・直し・回（1 回目・2 回目）ごとの中央値の内訳にまとめる。
# 内訳（ms。どの回も要求を送った時刻から。tools\perf\measure_search.ps1 と同じく、司令のスレッドを作る呼び出しそのもの（ランスペースを開く）は含めない）:
#   司令の用意 … 要求を送ってから、司令のスレッドが受け取るまで（lib.ps1 の読み込み・照合のプールの残り）。2 回目は 0 に近い。
#   うち lib … 司令のスレッドを作り始めてから lib.ps1 を読み終えるまで（参考）
#   要求の前処理 … 受け取りから列挙の始めまで（溢れの片づけ・前の結果の使い回しの判定・語の 2-gram）
#   列挙 … 本文インデックスのファイルの列挙（2 回列挙したときは合計）
#   区画 … gram 索引の区画を開き、候補を求め、絞るまで
#   照合の用意 … 列挙の終わりから、照合のプールの最初の作業が始まるまで
#   最初の作業 … 照合のプールの最初の作業（検索の順で先頭の作業）の始めから終わりまで
#   受け渡し … 最初の作業の終わりから、最初の 1 件が受け渡しの Queue から取り出されるまで
# 当たりの指紋（Digest）が、同じ語・同じ止め方で直しの間で違えば「違う」と出す。
param (
    [Parameter(Mandatory = $true)][string]$Raw,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$Label = "",
    [string]$Prefix = "overhead-"
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\perf_common.ps1".Replace('`', '``')))

function getMark($marks, [string]$name) {
    foreach ($m in $marks) { if ($m.Name -eq $name) { return [double]$m.Ms } }
    return $null
}
function diffOf($a, $b) { if ($null -eq $a -or $null -eq $b) { return $null }; return [Math]::Round($a - $b, 1) }

function getPhases($search) {
    $m = $search.Marks
    $base = [double]$search.RequestAtMs
    $reqStart = getMark $m "req:start"
    $enumStart = getMark $m "enum:start"
    $enumSum = 0.0; $enumSeen = $false
    foreach ($suffix in @("", "#2", "#3")) {
        $s = getMark $m "enum:start$suffix"; $e = getMark $m "enum:end$suffix"
        if ($null -ne $s -and $null -ne $e) { $enumSum += $e - $s; $enumSeen = $true }
    }
    $gramEnum = getMark $m "gram:enum"
    $gramSelected = getMark $m "gram:selected"
    $reqEnum = getMark $m "req:enum"
    $job0 = getMark $m "job:start:0"
    $job0End = getMark $m "job:end:0"
    $first = if ($null -ne $search.FirstHitMs) { $base + [double]$search.FirstHitMs } else { $null }
    return [ordered]@{
        Svc = (diffOf $reqStart $base)
        Lib = $(if ($search.ServiceMarks) { getMark $search.ServiceMarks "svc:lib" } else { getMark $m "svc:lib" })
        Pre = (diffOf $enumStart $reqStart)
        Enum = $(if ($enumSeen) { [Math]::Round($enumSum, 1) } else { $null })
        Seg = (diffOf $gramSelected $gramEnum)
        MatchPrep = (diffOf $job0 $reqEnum)
        Job0 = (diffOf $job0End $job0)
        Handoff = (diffOf $first $job0End)
        List = $(if ($null -ne $reqEnum) { [Math]::Round($reqEnum - $base, 1) } else { $null })
        First = $search.FirstHitMs
        Page = $search.PageMs
        Shown = $search.ShownMs
        Total = [double]$search.TotalMs
    }
}

$rows = New-Object System.Collections.Generic.List[object]
$cpu = $null
foreach ($file in [System.IO.Directory]::GetFiles($Raw, "$Prefix*.json") | Sort-Object) {
    $r = [System.IO.File]::ReadAllText($file, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if (!$cpu) { $cpu = $r.Cpu }
    foreach ($s in $r.Searches) {
        $fixName = $(if ($r.Fix) { $r.Fix } else { "none" })
        if ($r.WaitReady) { $fixName = "$fixName（用意を待つ）" }
        $rows.Add([ordered]@{ Name = $r.Name; Fix = $fixName; Stop = $r.Stop; N = [int]$s.N; Digest = $s.Digest; Hits = $s.Hits; HitTotal = $s.HitTotal; Route = $s.Route; ColdRatio = $s.ColdRatio; Phases = (getPhases $s); File = [System.IO.Path]::GetFileName($file) })
    }
}

$keys = @("Svc", "Lib", "Pre", "Enum", "Seg", "MatchPrep", "Job0", "Handoff", "List", "First", "Page", "Shown", "Total")
function medianOf($items, [string]$key) {
    $values = [double[]]@($items | ForEach-Object { $_.Phases[$key] } | Where-Object { $null -ne $_ })
    if ($values.Count -eq 0) { return $null }
    return [Math]::Round((getStats $values).Median, 0)
}
function fmt($v) { if ($null -eq $v) { return "–" }; return ("{0:N0}" -f $v) }

$groups = [ordered]@{}
foreach ($row in $rows) {
    $key = "$($row.Name)`t$($row.N)`t$($row.Fix)"
    if (!$groups.Contains($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
    $groups[$key].Add($row)
}
$summary = New-Object System.Collections.Generic.List[object]
foreach ($key in $groups.Keys) {
    $items = $groups[$key]
    $entry = [ordered]@{ Name = $items[0].Name; N = $items[0].N; Fix = $items[0].Fix; Stop = $items[0].Stop; Runs = $items.Count; Route = $items[0].Route; Hits = $items[0].Hits
        ColdRatio = $(if ($items[0].N -eq 1) { $v = [double[]]@($items | ForEach-Object { $_.ColdRatio } | Where-Object { $null -ne $_ }); if ($v.Count) { [Math]::Round((getStats $v).Median, 2) } else { $null } } else { $null })
        Digests = @($items | ForEach-Object { $_.Digest } | Select-Object -Unique) }
    foreach ($k in $keys) { $entry[$k] = medianOf $items $k }
    $summary.Add($entry)
}

# 当たりの一致: 同じ語・同じ回で、直しの間で指紋がそろうか（止めない回だけ。止めた回は止めた時刻で件数が変わる）
$mismatch = New-Object System.Collections.Generic.List[string]
foreach ($name in @($summary | ForEach-Object { $_.Name } | Select-Object -Unique)) {
    $digests = @($rows | Where-Object { $_.Name -eq $name -and $_.Stop -eq "none" } | ForEach-Object { $_.Digest } | Select-Object -Unique)
    if ($digests.Count -gt 1) { $mismatch.Add("$name（$($digests -join ' / ')）") }
}

$result = [ordered]@{ Label = $Label; Cpu = $cpu; Summary = $summary.ToArray(); Mismatch = $mismatch.ToArray() }
[System.IO.File]::WriteAllText((Join-Path $Out "overhead.json"), ($result | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))

$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 検索の 1 回目・2 回目の内訳（$Label）")
$md.Add("")
$md.Add("CPU: $cpu。語・直し・回ごとの中央値（ms）。どの回も要求を送った時刻から（1 回目は冷えた 1 回目。司令のスレッドを作った直後に要求を送る）。「うち lib」だけは司令のスレッドを作り始めた時刻から。")
$md.Add("")
$md.Add("| 語 | 回 | 直し | 組 | 経路 | 司令の用意 | うち lib | 前処理 | 列挙 | 区画 | 照合の用意 | 最初の作業 | 受け渡し | 列挙の終わり | 最初の 1 件 | 1 画面分 | 表がそろう | 全体 | 割合 |")
$md.Add("|---|---:|---|---:|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|")
foreach ($e in $summary) {
    $md.Add(("| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} | {12} | {13} | {14} | {15} | {16} | {17} | {18} |" -f $e.Name, $e.N, $e.Fix, $e.Runs, $e.Route,
        (fmt $e.Svc), (fmt $e.Lib), (fmt $e.Pre), (fmt $e.Enum), (fmt $e.Seg), (fmt $e.MatchPrep), (fmt $e.Job0), (fmt $e.Handoff), (fmt $e.List), (fmt $e.First), (fmt $e.Page), (fmt $e.Shown), (fmt $e.Total), $(if ($null -ne $e.ColdRatio) { $e.ColdRatio } else { "–" })))
}
$md.Add("")
if ($mismatch.Count -gt 0) { $md.Add("当たりの指紋が直しの間で違う語: " + ($mismatch -join "、")) } else { $md.Add("当たりの指紋（止めない回）: 全部の語で、直しの間で同じ。") }
[System.IO.File]::WriteAllText((Join-Path $Out "overhead.md"), ($md -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
