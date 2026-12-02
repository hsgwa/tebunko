# 今の製品の検索（tools\perf\measure_search.ps1 -ColdCache を、語ごとに別のプロセスで -Runs 回）の結果をまとめる PoC（製品には入れない）。
# 1 回の起動の 1 回目が冷えた 1 回目、3 回目が温まった回。語ごとに、起動をまたいだ中央値を出す。
# 結果は -Out の product.json と product.md。
param (
    [Parameter(Mandatory = $true)][string]$Raw,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$Label = ""
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\perf_common.ps1".Replace('`', '``')))

$byWord = [ordered]@{}
foreach ($file in [System.IO.Directory]::GetFiles($Raw, "search-*.json") | Sort-Object) {
    $r = [System.IO.File]::ReadAllText($file, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if (!$byWord.Contains($r.Name)) { $byWord[$r.Name] = New-Object System.Collections.Generic.List[object] }
    $byWord[$r.Name].Add($r)
}

function medianOf($rows, [string]$key) {
    $s = getStats ([double[]]@($rows | ForEach-Object { $_.$key } | Where-Object { $null -ne $_ }))
    if ($null -eq $s) { return $null }
    return [Math]::Round($s.Median, 1)
}
function fmt($v) { if ($null -eq $v) { return "–" }; return ("{0:N0}" -f $v) }

$words = New-Object System.Collections.Generic.List[object]
foreach ($name in $byWord.Keys) {
    $runs = $byWord[$name]
    $cold = @($runs | ForEach-Object { $_.Searches[0] })
    $warm = @($runs | ForEach-Object { if ($_.Searches.Count -ge 3) { $_.Searches[2] } })
    $words.Add([ordered]@{
        Name = $name; Runs = $runs.Count; Route = $cold[0].Route; Hits = $cold[0].Hits; Truncated = $cold[0].Truncated
        Cold = [ordered]@{
            TotalMs = (medianOf $cold "TotalMs"); ShownMs = (medianOf $cold "ShownMs"); FirstHitMs = (medianOf $cold "FirstHitMs"); PageMs = (medianOf $cold "PageMs")
            ListMs = (medianOf $cold "ListMs"); ProcessReadMB = [Math]::Round([double](medianOf $cold "ProcessReadBytes") / 1MB, 1); ColdRatio = (medianOf $cold "ColdRatio")
            All = @($cold | ForEach-Object { [ordered]@{ TotalMs = $_.TotalMs; FirstHitMs = $_.FirstHitMs; PageMs = $_.PageMs; ListMs = $_.ListMs; ColdRatio = $_.ColdRatio } })
        }
        Warm = [ordered]@{ TotalMs = (medianOf $warm "TotalMs"); FirstHitMs = (medianOf $warm "FirstHitMs"); PageMs = (medianOf $warm "PageMs") }
    })
}
$cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim()
$result = [ordered]@{ Label = $Label; Cpu = $cpu; Cores = [Environment]::ProcessorCount; Words = $words.ToArray() }
[System.IO.File]::WriteAllText((Join-Path $Out "product.json"), ($result | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))

$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 今の製品の検索（冷えた 1 回目・$Label）")
$md.Add("")
$md.Add("CPU: $cpu（$([Environment]::ProcessorCount) コア）。起動ごとの 1 回目（冷えた）と 3 回目（温まった）の、起動をまたいだ中央値。FirstHitMs・PageMs は受け渡しの Queue に入った時刻")
$md.Add("")
$md.Add("| 語 | 起動 | 経路 | 件数 | 冷えた 全体 ms | 表がそろう ms | 最初の 1 件 ms | 1 画面分 ms | 列挙 ms | 読んだ MB | 割合 | 温まった 全体 ms | 温まった 最初の 1 件 | 温まった 1 画面分 |")
$md.Add("|---|---:|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|")
foreach ($w in $words) {
    $md.Add(("| {0} | {1} | {2} | {3}{4} | {5} | {6} | {7} | {8} | {9} | {10} | {11} | {12} | {13} | {14} |" -f $w.Name, $w.Runs, $w.Route, $w.Hits, $(if ($w.Truncated) { "+" } else { "" }),
        (fmt $w.Cold.TotalMs), (fmt $w.Cold.ShownMs), (fmt $w.Cold.FirstHitMs), (fmt $w.Cold.PageMs), (fmt $w.Cold.ListMs), $w.Cold.ProcessReadMB, $w.Cold.ColdRatio,
        (fmt $w.Warm.TotalMs), (fmt $w.Warm.FirstHitMs), (fmt $w.Warm.PageMs)))
}
[System.IO.File]::WriteAllText((Join-Path $Out "product.md"), ($md -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
