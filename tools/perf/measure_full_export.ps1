# 検索結果の全件の出力（表に入らなかった分の照合し直しを含む）の時間を、温まった状態で測る。tools\measure_perf.ps1 が別のプロセスで起動する。
# 画面と同じ流れで測る: 検索の司令のスレッド（newSearchService）に語の検索を 1 回送り（上限 -Limit。表の分と、照合した本文インデックスのファイルの一覧ができる）、
# その要求を元に、出力の要求（newExportRequest）を司令のスレッドへ渡す（SearchService.Export。中で invokeSearchExport が溢れを照合し直して書く）。
# 時間は、出力の要求を渡してから、ファイルができる（Finished が立つ）まで。表の分は、検索で受け取ったヒットを見つかった順のまま渡す（画面で並べ替えていない表に当たる）。
# 前の検索が本文インデックスを全部読む（上限を超えた後も総数を数える）ので、出力は温まった状態（OS のファイルキャッシュに載った状態）から始まる。
# 形式（xlsx・csv・tsv）ごとに -Repeat 回続けて出力し、1 回ごとの時間・書いた件数・何を書いたか（Scope）・ファイルの大きさを出す。
# 検索する語は -WordFile の JSON（Name・Word・Regex）で受け取る（日本語や正規表現を引数で渡すと崩れることがあるため）。
# 結果を -Out の JSON に書く。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$WordFile,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Repeat = 1,
    [int]$Limit = 10000,
    [int]$SampleMs = 200
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
$lib = resolveTebunkoLib $Tool
. ([WildcardPattern]::Escape($lib.Replace('`', '``')))
assertTebunkoFunctions @("newTsvTextCache", "newSearchService", "newSearchRequest", "newExportRequest", "invokeSearchExport")
$spec = [System.IO.File]::ReadAllText($WordFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$Name = [string]$spec.Name
$Word = [string]$spec.Word
$Regex = [bool]$spec.Regex
# 検索先と workDir の渡し方は measure_search.ps1 と同じ（置き場が <W>\store\content\<名前> の形なら、画面と同じ形で渡す）
$gramWork = $null
if ((Get-Command newSearchRequest).Parameters.ContainsKey("workDir")) { $gramWork = getPerfGramWorkDir $Index }
$searchFolders = @($Index)
if ($gramWork) { $searchFolders = @(@{ Root = ([Workspace]::new($gramWork)).IndexDir; RelPath = [System.IO.Path]::GetFileName($Index.TrimEnd("\", "/")); Recurse = $true }) }

function waitPerfRequest($service, [hashtable]$request, [string]$what) {
    # 司令のスレッドに渡した要求が終わるまで待つ
    while (!$request.Finished) {
        if (!$service.IsRunning()) { throw "検索のスレッドが止まりました（$what）: $($service.GetFailure())" }
        [System.Threading.Thread]::Sleep(5)
    }
}

function getFullExportShownHits($items) {
    # 検索で受け取った表の分を、出力の要求に渡す形にする。1 件ずつの値ならそのまま、ファイルごとのまとまり（Lines を持つ）ならまとまりの一覧として渡す。
    # 画面（getExportHits）は、表の並べ替え・絞り込みに合わせてファイルごとのまとまり（Runs）と書く順（Order）を渡すが、ここでは並べ替えない表に当たる、見つかった順のまま渡す。
    # 表の分は 1 万件で、溢れ（約 100 万件）の照合し直しと書き込みが時間のほとんどなので、渡し方の違いは時間にほぼ効かない
    $list = @($items)
    if ($list.Count -gt 0 -and $null -ne $list[0].PSObject.Properties["Lines"]) {
        return , @(@{ Runs = $list; Order = $null })
    }
    return , $list
}

$dir = Join-Path $Work "full_export"
[void][System.IO.Directory]::CreateDirectory($dir)
$monitor = startResourceMonitor $SampleMs
$formats = New-Object System.Collections.Generic.List[object]
$service = $null
try {
    $service = newSearchService (newTsvTextCache)
    setMonitorPhase $monitor "検索"
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $source = $(if ($gramWork) { newSearchRequest $Word (!$Regex) $searchFolders $Limit -workDir $gramWork } else { newSearchRequest $Word (!$Regex) $searchFolders $Limit })
    $source = $service.Request($source)
    waitPerfRequest $service $source "検索"
    $searchMs = $watch.Elapsed.TotalMilliseconds
    if ($source.Error) { throw "検索に失敗しました: $($source.Error)" }
    $items = New-Object System.Collections.Generic.List[object]
    $item = $null
    while ($source.Queue.TryDequeue([ref]$item)) { $items.Add($item) }
    $shown = getFullExportShownHits $items.ToArray()
    Write-Information ("  検索: {0:N0} ms（表 {1} 件・総数 {2}）" -f $searchMs, $items.Count, $source.HitTotal) -InformationAction Continue
    foreach ($format in @("xlsx", "csv", "tsv")) {
        setMonitorPhase $monitor $format
        $path = Join-Path $dir "result.$format"
        $runs = New-Object System.Collections.Generic.List[object]
        $sizeMB = 0
        for ($i = 1; $i -le $Repeat; $i++) {
            $request = newExportRequest $source $path $shown "" $Word $format
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            [void]$service.Export($request)
            waitPerfRequest $service $request "出力"
            $ms = $watch.Elapsed.TotalMilliseconds
            Write-Information ("  {0} {1} 回目: {2:N0} ms（{3}・{4} 件）" -f $format, $i, $ms, $request.Outcome, $request.Written) -InformationAction Continue
            $fileExists = [System.IO.File]::Exists($path)
            $runs.Add([ordered]@{ Ms = [Math]::Round($ms, 1); Outcome = [string]$request.Outcome; Scope = [string]$request.Scope; HeadOnlyReason = [string]$request.HeadOnlyReason
                Written = [int]$request.Written; DroppedRows = [int]$request.DroppedRows; Error = [string]$request.Error; FileExists = $fileExists })
            if ($fileExists) {
                $sizeMB = [Math]::Round(([System.IO.FileInfo]$path).Length / 1MB, 2)
                # 100 万件の出力は大きい（数百 MB になりうる）ので、測るたびに消す
                [System.IO.File]::Delete($path)
            }
        }
        $formats.Add([ordered]@{ Format = $format; SizeMB = $sizeMB; Runs = $runs.ToArray() })
    }
} finally {
    if ($service) { $service.Close() }
    $samples = stopResourceMonitor $monitor
}
$result = [ordered]@{
    Name = $Name; Word = $Word; Regex = $Regex; Repeat = $Repeat; Limit = $Limit
    SearchMs = [Math]::Round($searchMs, 1); Shown = $items.Count; Truncated = [bool]$source.Truncated; HitTotal = [int]$source.HitTotal; CountTimeout = [bool]$source.CountTimeout
    Formats = $formats.ToArray(); Samples = $samples
    PeakWorkingSetMB = [Math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
