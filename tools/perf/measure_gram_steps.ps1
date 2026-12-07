# gram 索引を作ったあと、インデックス作成を何回も重ねたとき（回ごとに本文インデックスのファイルを少しずつ書き換える）の、
# gram 索引の作成（updateGramIndexes）の時間・数えたファイルの数・区画の数を測る。perf.yml が、測る ref・組ごとに別のプロセスで起動する。
#   .\tools\perf\measure_gram_steps.ps1 -Tool <tebunko> -Index <W>\store\content\<名前> -Gram <gram 索引の置き場> -Out <結果の JSON> -Steps 10 -Touch 20
#   .\tools\perf\measure_gram_steps.ps1 -Report <結果の JSON>,<結果の JSON> -Out <Markdown>
# 書き換えは、回ごとに -Touch 個のファイルの更新日時だけを、回ごとに決まった値に変える（中身は同じ。索引の側からは変わったファイルに見える）。
# 書き換えるファイルの選び方は getPerfGramStepItems（perf_common.ps1）。終わったら更新日時を元に戻すので、続けて別の ref・組を
# 同じ本文インデックスで測れる（どの ref も同じ並びの書き換えを受ける）。gram 索引は -Gram に作る（ref・組ごとに別の置き場を渡す）。
# 本文インデックスが TSV のときは、始めに pack にする（測らない）。
[CmdletBinding(DefaultParameterSetName = "Measure")]
param (
    [Parameter(Mandatory = $true, ParameterSetName = "Measure")][string]$Tool,
    [Parameter(Mandatory = $true, ParameterSetName = "Measure")][string]$Index,
    [Parameter(Mandatory = $true, ParameterSetName = "Measure")][string]$Gram,
    [Parameter(Mandatory = $true, ParameterSetName = "Report")][string[]]$Report,
    [Parameter(Mandatory = $true)][string]$Out,
    [Parameter(ParameterSetName = "Measure")][string]$Side = "target",
    [Parameter(ParameterSetName = "Measure")][string]$Label = "",
    [Parameter(ParameterSetName = "Measure")][int]$Round = 1,
    [Parameter(ParameterSetName = "Measure")][int]$Steps = 10,
    [Parameter(ParameterSetName = "Measure")][int]$Touch = 20
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
$utf8 = New-Object System.Text.UTF8Encoding($false)

if ($PSCmdlet.ParameterSetName -eq "Report") {
    $results = @($Report | ForEach-Object { [System.IO.File]::ReadAllText($_, [System.Text.Encoding]::UTF8) | ConvertFrom-Json })
    [System.IO.File]::WriteAllText($Out, ((getPerfGramStepsLines $results) -join "`n") + "`n", $utf8)
    return
}

. ([WildcardPattern]::Escape((resolveTebunkoLib $Tool).Replace('`', '``')))
assertTebunkoFunctions @("updateGramIndexes", "findIndexFoldersWithBooks", "publishIndexFolders", "findContentIndexFiles")
$Index = $Index.TrimEnd("\", "/")
$indexRoot = [System.IO.Path]::GetDirectoryName($Index)
$name = [System.IO.Path]::GetFileName($Index)

$folders = [string[]](findIndexFoldersWithBooks $Index)
if ($folders.Count -gt 0) {
    Write-Information ("pack を作ります（フォルダ {0:N0}）…" -f $folders.Count) -InformationAction Continue
    $pending = @{}
    foreach ($f in $folders) { $pending[$f] = [string[]]@() }
    [void](publishIndexFolders $pending $Index)
}
$items = [object[]](findContentIndexFiles $indexRoot $name $true)
if ($items.Count -eq 0) {
    throw "本文インデックスのファイルがありません: $Index"
}
$originals = New-Object 'long[]' $items.Count
for ($i = 0; $i -lt $items.Count; $i++) { $originals[$i] = [long]$items[$i].Ticks }

$result = [ordered]@{ Side = $Side; Label = $(if ($Label) { $Label } else { $Side }); Round = $Round; Files = $items.Count; Touch = $Touch; Steps = @() }
$rows = New-Object System.Collections.Generic.List[object]
$tocPath = Join-Path (Join-Path $Gram $name) "toc.tsv"
# 書き換えた更新日時（回ごとに違う値。元の値とも重ならない）
$touchedBase = [DateTime]::new(2001, 1, 1, 0, 0, 0, [DateTimeKind]::Utc)
try {
    for ($step = 0; $step -le $Steps; $step++) {
        foreach ($k in (getPerfGramStepItems $items.Count $step $Touch)) {
            [System.IO.File]::SetLastWriteTimeUtc($items[$k].Path, $touchedBase.AddSeconds($step))
        }
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $summary = updateGramIndexes -indexRoot $indexRoot -gramRoot $Gram
        $seconds = $watch.Elapsed.TotalSeconds
        $segments = 0
        if ([System.IO.File]::Exists($tocPath)) {
            $segments = @([System.IO.File]::ReadAllLines($tocPath) | Where-Object { $_.StartsWith("seg`t") }).Count
        }
        $recounted = if ($summary.ContainsKey("Recounted")) { [long]$summary.Recounted } else { $null }
        $rows.Add([ordered]@{ Step = $step; Seconds = [Math]::Round($seconds, 3); Files = [long]$summary.Files; Recounted = $recounted; Segments = $segments; Failed = @($summary.Failed).Count })
        Write-Information ("回 {0}: {1:N2} 秒・数えた {2:N0}・区画 {3}" -f $step, $seconds, [long]$summary.Files, $segments) -InformationAction Continue
    }
} finally {
    for ($i = 0; $i -lt $items.Count; $i++) {
        [System.IO.File]::SetLastWriteTimeUtc($items[$i].Path, [DateTime]::new($originals[$i], [DateTimeKind]::Utc))
    }
}
$result.Steps = $rows.ToArray()
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 5), $utf8)
