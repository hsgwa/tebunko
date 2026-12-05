# 試作: 1 つの形・1 つの語で、冷えた 1 回目と温まった検索を測り、JSON に書く。run.ps1 が測る回ごとに別のプロセスで起動する。
# 冷えた 1 回目: キャッシュを空にする型の用意と WMI の空読みを済ませた後、OS のファイルキャッシュを空にし（CI の実行機の上だけ）、
# そこから DLL の読み込み（LoadFrom）・列挙・索引を開く・候補を求める・本文を読んで照合する、までを測る。
#
#   .\tools\poc\gram-unit\search.ps1 -Dll <GramUnit.dll> -Index <.pgu> -Form B -ContentRoot <W>\store\content\perfdata -WordFile <語の JSON> -Out <JSON> [-ColdCache] [-Warm 2]
#   -WordFile … Name・Word・Regex・GramText（製品の getGramSearchText で作った、2-gram を作る文字列）の JSON
param (
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][ValidateSet("A", "B", "C")][string]$Form,
    [Parameter(Mandatory = $true)][string]$ContentRoot,
    [Parameter(Mandatory = $true)][string]$WordFile,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Limit = 10000,
    [int]$PageHits = 50,
    [int]$Warm = 2,
    [switch]$ColdCache
)

$ErrorActionPreference = "Stop"
$InformationPreference = "Continue"
$perf = Join-Path $PSScriptRoot "..\..\perf"
. ([WildcardPattern]::Escape("$perf\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$perf\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$perf\cold_cache.ps1".Replace('`', '``')))
if ($ColdCache -and !(isCiRunner)) { throw "-ColdCache は、GitHub のホストのランナーの上だけで使えます。" }
$spec = [System.IO.File]::ReadAllText($WordFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json

$volume = getVolumeName $Index
[void](getReadCounters $volume)
if ($ColdCache) { initFileCacheClearer }
$clearSeconds = $null
if ($ColdCache) { $clearSeconds = clearFileCache }
$before = getReadCounters $volume

function toRow($s, [double]$loadMs) {
    $row = [ordered]@{}
    foreach ($p in $s.GetType().GetFields()) {
        if ($p.Name -eq "HitList") { continue }
        $v = $p.GetValue($s)
        if ($v -is [double]) { $v = $(if ($v -lt 0) { $null } else { [Math]::Round($v, 1) }) }
        $row[$p.Name] = $v
    }
    $row.LoadMs = [Math]::Round($loadMs, 1)
    # 開いた直後の 1 回目 = DLL の読み込み + 検索（表がそろうまで）
    $row.FirstSearchMs = [Math]::Round($loadMs + $s.TableMs, 1)
    return $row
}

$watch = [System.Diagnostics.Stopwatch]::StartNew()
[void][System.Reflection.Assembly]::LoadFrom($Dll)
$loadMs = $watch.Elapsed.TotalMilliseconds
$cold = [TebunkoPoc.Searcher]::Run($Index, $ContentRoot, $Form, [string]$spec.GramText, [string]$spec.Word, [bool]$spec.Regex, $Limit, $PageHits, $true)
$io = getColdRatio $before (getReadCounters $volume)
$coldRow = toRow $cold $loadMs
foreach ($k in $io.Keys) { $coldRow[$k] = $io[$k] }
# 照合の結果の印（形どうしで同じ結果かを確かめる）: 件数と、先頭・末尾の数件の行
$sample = @($cold.HitList | Select-Object -First 3) + @($cold.HitList | Select-Object -Last 3)
$coldRow.HitSample = @($sample | ForEach-Object { "{0}|{1}|{2}|{3}" -f $_.Doc, $_.Place, $_.LineNo, $(if ($_.Line.Length -gt 60) { $_.Line.Substring(0, 60) } else { $_.Line }) })

$warmRows = New-Object System.Collections.Generic.List[object]
for ($i = 1; $i -le $Warm; $i++) {
    $b = getReadCounters $volume
    $w = [TebunkoPoc.Searcher]::Run($Index, $ContentRoot, $Form, [string]$spec.GramText, [string]$spec.Word, [bool]$spec.Regex, $Limit, $PageHits, $false)
    $row = toRow $w 0
    $io = getColdRatio $b (getReadCounters $volume)
    foreach ($k in $io.Keys) { $row[$k] = $io[$k] }
    $warmRows.Add($row)
}
$result = [ordered]@{
    Name = $spec.Name; Word = $spec.Word; Form = $Form; Index = [System.IO.Path]::GetFileName($Index); ColdCache = [bool]$ColdCache; ClearCacheSeconds = $clearSeconds
    Cold = $coldRow; Warm = $warmRows.ToArray(); PeakWorkingSetMB = [Math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
Write-Information ("  {0} {1}: 1 回目 {2:N0} ms（候補 {3:N0} 文書・{4:N0} 行・本文 {5:N1} MB・{6} 件）・温まった {7:N0} ms" -f $Form, $spec.Name, $coldRow.FirstSearchMs, $cold.CandidateDocs, $cold.CandidateRecords, ($cold.BodyBytes / 1MB), $cold.Hits, $(if ($warmRows.Count) { $warmRows[$warmRows.Count - 1].TableMs } else { 0 }))
