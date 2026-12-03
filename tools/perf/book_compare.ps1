# 同じ取り込みの標本（tools\perf\new_book_sample.ps1 で作ったもの）を、いくつかの tebunko（前の版・DLL なし・DLL あり など）で
# 同じジョブの中で交互に取り込み、1 件あたりの値を比べる（perf.yml の入力 native が compare のとき）。
# 実行機ごとの差を消すため、同じ実行機の中で組ごとに順を入れ替えて（奇数の組は並びの順、偶数の組は逆順）測り、組の中央値で比べる。
# 3 つ以上を並べると、真ん中のものはどの組でも同じ位置で測られる（逆順にしても動かない）。組が進むほど遅くなる実行機があり、原因は分かっていない
#
#   .\tools\perf\book_compare.ps1 -Sample <標本のフォルダ> -Variants main=<tebunko のフォルダ>,nodll=<…>,dll=<…> -Rounds 5 -Work <作業> -Out <結果のフォルダ>
#   -Sample   … new_book_sample.ps1 の -Dest（中の docx\ を取り込み、sample.json を読む）
#   -Variants … 「名前=tebunko のフォルダ」。最初のものを比べの基準にする
#   -Rounds   … 組の数
#
# 書くもの: <Out>\book_compare.md（Summary の節）・<Out>\book_compare.json（組ごとの値と中央値）。取り込みは 1 回ごとに新しいプロセス（measure_ingest.ps1）
param (
    [Parameter(Mandatory = $true)][string]$Sample,
    [Parameter(Mandatory = $true)][string[]]$Variants,
    [int]$Rounds = 5,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Population = 54000
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\ingest_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))

function readJson([string]$path) { [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }

function getMedian([double[]]$values) {
    $sorted = [double[]]@($values | Sort-Object)
    if ($sorted.Count -eq 0) { return $null }
    $mid = [int][Math]::Floor($sorted.Count / 2)
    if ($sorted.Count % 2) { return $sorted[$mid] }
    return ($sorted[$mid - 1] + $sorted[$mid]) / 2
}

$pairs = New-Object System.Collections.Generic.List[object]
foreach ($item in $Variants) {
    $parts = $item.Split([char[]]"=", 2)
    if ($parts.Count -ne 2) { throw "-Variants は「名前=tebunko のフォルダ」で渡してください: $item" }
    $pairs.Add([pscustomobject]@{ Name = $parts[0]; Tool = $parts[1] })
}
$sampleJson = readJson (Join-Path $Sample "sample.json")
$data = Join-Path $Sample "docx"
[void][System.IO.Directory]::CreateDirectory($Out)

$measured = New-Object System.Collections.Generic.List[object]
for ($round = 1; $round -le $Rounds; $round++) {
    $order = New-Object System.Collections.Generic.List[object]
    foreach ($pair in $pairs) { $order.Add($pair) }
    if ($round % 2 -eq 0) { $order.Reverse() }
    foreach ($variant in $order) {
        $json = Join-Path $Out "ingest-$($variant.Name)-$round.json"
        & (Join-Path $PSScriptRoot "measure_ingest.ps1") -Tool $variant.Tool -Data $data -Work (Join-Path $Work "$($variant.Name)-$round") -Out $json
        $run = readJson $json
        $estimate = newBookSampleEstimate $sampleJson $run $Population
        $measured.Add([ordered]@{
            Variant = $variant.Name; Round = $round
            WorkerMs = $estimate.PerFileMs.WorkerMs; IngestMs = $estimate.PerFileMs.IngestMs; CommanderMs = $estimate.PerFileMs.CommanderMs
            WallMs = $estimate.PerFileMs.WallMs; EstimateHours = $estimate.EstimateHours
            Native = $run.Native; NativeReads = $run.NativeReads
        })
    }
}

$inv = [System.Globalization.CultureInfo]::InvariantCulture
# 実行機の CPU の型（目標の判定は AMD EPYC 7763 の run を正とする）
try { $cpu = (@(Get-CimInstance Win32_Processor)[0].Name).Trim() } catch { $cpu = "不明" }
$summary = New-Object System.Collections.Generic.List[object]
foreach ($variant in $pairs) {
    $rows = @($measured | Where-Object { $_.Variant -eq $variant.Name })
    $summary.Add([ordered]@{
        Variant = $variant.Name
        WorkerMs = (getMedian ([double[]]@($rows | ForEach-Object { $_.WorkerMs })))
        IngestMs = (getMedian ([double[]]@($rows | ForEach-Object { $_.IngestMs })))
        CommanderMs = (getMedian ([double[]]@($rows | Where-Object { $null -ne $_.CommanderMs } | ForEach-Object { $_.CommanderMs })))
        EstimateHours = (getMedian ([double[]]@($rows | ForEach-Object { $_.EstimateHours })))
        Workers = @($rows | ForEach-Object { $_.WorkerMs })
        Native = $rows[0].Native; NativeReads = $rows[0].NativeReads
    })
}
$base = $summary[0]
$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("## 取り込みの標本の比べ（同じ実行機で交互に）")
[void]$sb.AppendLine()
[void]$sb.AppendLine([string]::Format($inv, "標本 {0:N0} 冊を、{1} 組、組ごとに順を入れ替えて取り込んだ（奇数の組は並びの順、偶数の組は逆順）。値は組の中央値。比は最初の「{2}」に対して。並びの真ん中のものは、どの組でも同じ位置で測られる（組が進むほど遅くなる実行機があり、原因は分かっていない）。", [int]$sampleJson.Books, $Rounds, $base.Variant))
[void]$sb.AppendLine("実行機の CPU: $cpu")
$note = getGoalCpuNote $cpu
if ($note) { [void]$sb.AppendLine(""); [void]$sb.AppendLine("**$note**") }
[void]$sb.AppendLine()
[void]$sb.AppendLine("| 比べるもの | ワーカー（ms／件） | 比 | 組ごとのワーカー（ms／件） | 取り込みの段階（ms／件） | 司令（ms／件） | $([string]::Format($inv, '{0:N0}', $Population)) 件に伸ばした時間 | 経路 |")
[void]$sb.AppendLine("|---|---|---|---|---|---|---|---|")
foreach ($s in $summary) {
    $ratio = if ($base.WorkerMs -gt 0) { [string]::Format($inv, "{0:P1}", $s.WorkerMs / $base.WorkerMs - 1) } else { "—" }
    $each = (@($s.Workers | ForEach-Object { [string]::Format($inv, "{0:N1}", [double]$_) }) -join "・")
    $commander = if ($null -ne $s.CommanderMs) { [string]::Format($inv, "{0:N1}", $s.CommanderMs) } else { "—" }
    [void]$sb.AppendLine([string]::Format($inv, "| {0} | {1:N1} | {2} | {3} | {4:N1} | {5} | {6:N1} 時間 | {7} |", $s.Variant, $s.WorkerMs, $ratio, $each, $s.IngestMs, $commander, $s.EstimateHours, (formatNativeReads $s.Native $s.NativeReads)))
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "book_compare.md"), $sb.ToString(), $utf8)
[System.IO.File]::WriteAllText((Join-Path $Out "book_compare.json"), ([ordered]@{ Cpu = $cpu; Rounds = $Rounds; Summary = $summary.ToArray(); Runs = $measured.ToArray() } | ConvertTo-Json -Depth 6), $utf8)
Write-Output $sb.ToString()
