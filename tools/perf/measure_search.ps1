# 1 つの語で、同じプロセスのまま -Count 回続けて検索し、1 回ごとの時間とメモリを測る。tools\measure_perf.ps1 が語ごとに別のプロセスで起動する。
# 検索は、測る tebunko の画面と同じ流れで行う。
#   service  … #102 以降。検索の司令のスレッド（newSearchService）をプロセスで 1 つ作り、要求（newSearchRequest）を順に送る。
#              lib.ps1 の読み込みと照合のプールの用意は、司令のスレッドが始めに 1 回だけ行う（1 回目の検索の時間に含まれる）
#   runspace … #102 より前。検索のたびに新しい Runspace で lib.ps1 を読み込み、列挙して照合する（newSearchService が無い版）
# 置き場が <W>\store\content\<名前> の形で、要求に workDir を渡せる版では、検索先を画面と同じ形（Root = <W>\store\content・RelPath = <名前>）で渡し、
# 要求に workDir も渡す（検索が <W>\store\gram の gram 索引を探せる）。GramUsed は gram 索引で絞ったか、AllPacks は絞る前の全部の pack の数（Packs は照合した数）。
# 検索のキャッシュ（newTsvTextCache）は、画面と同じくプロセスで 1 つを持ち続ける。1 回目は「画面を開き直した直後の検索」に当たる。
# 位置の経路を持つ版では、要求の GramPositionFiles（位置の経路で照合したファイルの数）・GramAxisTotal（軸の並びの位置の合計）を、
# 行の PositionFiles・AxisTotal に書き、Route は PositionFiles が 1 以上なら「位置」、それ以外は「全文」にする（要求に無い版は 0 として扱う）。
# gram 索引の区画（<W>\store\gram）があれば、節 1〜6 ごとの合計バイト数を結果の GramSections（長さ 6 の配列。読めなければ null）に書く（tools\measure_perf.ps1 が Index.Gram に写す）。
# -Limit は検索結果の件数の上限（既定 10000。0 は制限なし。設定 searchLimit と同じ）。
# 検索する語は -WordFile の JSON（Name・Word・Regex）で受け取る（日本語や正規表現を引数で渡すと崩れることがあるため）。
# 結果（検索 1 回ごとの時間・ヒット件数・メモリと、リソースの記録）を -Out の JSON に書く。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$WordFile,
    [int]$Count = 20,
    [int]$Limit = 10000,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$SampleMs = 200
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
$lib = resolveTebunkoLib $Tool
. ([WildcardPattern]::Escape($lib.Replace('`', '``')))
assertTebunkoFunctions @("newTsvTextCache")
# 本文インデックスを列挙・検索する関数は、名前を改めた後と前の両方を受け付ける
$getFiles = resolveTebunkoFunction @("getContentIndexFiles", "getIndexPackFiles")
$searchIndex = resolveTebunkoFunction @("searchContentIndex", "searchPackIndex")
$spec = [System.IO.File]::ReadAllText($WordFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$Name = [string]$spec.Name
$Word = [string]$spec.Word
$Regex = [bool]$spec.Regex
# 検索先と workDir の渡し方。gram 索引が効く形でなければ、今までどおり文字列で渡す
# 要求に workDir を渡せない版（gram 索引より前）は、置き場の形を調べず、今までどおり文字列で渡す
$gramWork = $null
$hasWorkDir = (Get-Command newSearchRequest -CommandType Function -ErrorAction SilentlyContinue) -and (Get-Command newSearchRequest).Parameters.ContainsKey("workDir")
if ($hasWorkDir) { $gramWork = getPerfGramWorkDir $Index }
$canPassWorkDir = [bool]$gramWork
$searchFolders = @($Index)
if ($canPassWorkDir) { $searchFolders = @(@{ Root = ([Workspace]::new($gramWork)).IndexDir; RelPath = [System.IO.Path]::GetFileName($Index.TrimEnd("\", "/")); Recurse = $true }) }
$mode = if (Get-Command newSearchService -CommandType Function -ErrorAction SilentlyContinue) { "service" } else { "runspace" }

# service: 要求を 1 つ送り、終わるまで待つ。列挙が終わった時刻（IndexTotal が -1 から件数になった時刻）で、列挙と照合の時間を分ける。
# 待つ間隔は短くするが、Windows のタイマーの細かさ（約 15 ミリ秒）より細かくは測れない
function invokeServiceSearch($service) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $newRequest = if ($canPassWorkDir) { newSearchRequest $Word (!$Regex) $searchFolders $Limit -workDir $gramWork } else { newSearchRequest $Word (!$Regex) $searchFolders $Limit }
    $request = $service.Request($newRequest)
    $listMs = $null
    $shownMs = $null
    while (!$request.Finished) {
        # 表がそろう時刻（上限を超えたと分かった時刻。超えなければ終わった時刻）
        if ($null -eq $shownMs -and $request.Truncated) { $shownMs = $watch.Elapsed.TotalMilliseconds }
        if ($null -eq $listMs -and $request.IndexTotal -ge 0) { $listMs = $watch.Elapsed.TotalMilliseconds }
        if (!$service.IsRunning()) { throw "検索のスレッドが止まりました: $($service.GetFailure())" }
        [System.Threading.Thread]::Sleep(5)
    }
    $totalMs = $watch.Elapsed.TotalMilliseconds
    if ($request.Error) { throw "検索に失敗しました: $($request.Error)" }
    if ($null -eq $listMs) { $listMs = $totalMs }
    # Truncated を途中で書かない版では、終わってから立つので ShownMs = TotalMs になる
    if ($null -eq $shownMs) { $shownMs = $totalMs }
    $hitTotal = if ($request.ContainsKey("HitTotal")) { [int]$request.HitTotal } else { $null }
    $hits = 0
    $hit = $null
    while ($request.Queue.TryDequeue([ref]$hit)) { $hits++ }
    # 位置の経路の欄は、要求に無い版では 0（全文）として扱う
    $positionFiles = if ($request.ContainsKey("GramPositionFiles")) { [int]$request.GramPositionFiles } else { 0 }
    $axisTotal = if ($request.ContainsKey("GramAxisTotal")) { [long]$request.GramAxisTotal } else { 0L }
    return @{ TotalMs = $totalMs; ShownMs = $shownMs; HitTotal = $hitTotal; LoadMs = $null; ListMs = $listMs; MatchMs = $totalMs - $listMs; Packs = [int]$request.IndexTotal; GramUsed = [bool]$request.GramUsed; Hits = $hits; Truncated = [bool]$request.Truncated; PositionFiles = $positionFiles; AxisTotal = $axisTotal }
}

# runspace: #102 より前の画面の流れ（検索のたびに新しい Runspace で lib.ps1 を読み込む）
$runspaceScript = {
    param ($lib, $index, $word, $simple, $cache, $getFiles, $searchIndex, $filesNames)
    $total = [System.Diagnostics.Stopwatch]::StartNew(); $step = [System.Diagnostics.Stopwatch]::StartNew()
    . ([WildcardPattern]::Escape($lib.Replace('`', '``')))
    $load = $step.Elapsed.TotalMilliseconds; $step.Restart()
    $found = & $getFiles @($index)
    $list = $step.Elapsed.TotalMilliseconds; $step.Restart()
    $filesName = $filesNames | Where-Object { $found.ContainsKey($_) } | Select-Object -First 1
    if (!$filesName) { throw "取得した本文インデックスの一覧に項目がありません" }
    $files = $found[$filesName]
    $r = & $searchIndex $word $files $simple $Limit -cache $cache
    @{ LoadMs = $load; ListMs = $list; MatchMs = $step.Elapsed.TotalMilliseconds; TotalMs = $total.Elapsed.TotalMilliseconds; ShownMs = $total.Elapsed.TotalMilliseconds; HitTotal = $null; Packs = $files.Count; GramUsed = $false; Hits = $r.Hits.Count; Truncated = [bool]$r.Truncated; PositionFiles = 0; AxisTotal = 0L }
}
function invokeRunspaceSearch($cache) {
    $ps = [powershell]::Create()
    try {
        [void]$ps.AddScript($runspaceScript.ToString()).AddArgument($lib).AddArgument($Index).AddArgument($Word).AddArgument(!$Regex).AddArgument($cache).AddArgument($getFiles).AddArgument($searchIndex).AddArgument(@("ContentIndexFiles", "Packs"))
        return $ps.Invoke()[0]
    } finally {
        $ps.Dispose()
    }
}

function roundMs($value) { if ($null -eq $value) { return $null }; return [Math]::Round([double]$value, 1) }

# gram 索引の区画を開き、節 1〜6 ごとの合計バイト数（長さ 6 の配列）を返す。版 2 の区画が無い・開けない版・置き場では $null
function getGramSectionBytes($gramRoot) {
    foreach ($name in @("readGramToc", "openGramSegment")) {
        if (!(Get-Command $name -CommandType Function -ErrorAction SilentlyContinue)) { return $null }
    }
    if (!$gramRoot -or ![System.IO.Directory]::Exists($gramRoot)) { return $null }
    $sizes = New-Object long[] 6
    $found = $false
    foreach ($dir in @($gramRoot) + @([System.IO.Directory]::GetDirectories($gramRoot, "*", "AllDirectories"))) {
        $toc = readGramToc $dir
        if ($null -eq $toc) { continue }
        foreach ($entry in $toc.Segments) {
            $segment = openGramSegment "$dir\$($entry.Name)" $entry.Length
            if ($null -eq $segment) { continue }
            try {
                if ($segment.Header.Sections) {
                    for ($k = 1; $k -le 6; $k++) { if ($segment.Header.Sections.ContainsKey($k)) { $sizes[$k - 1] += [long]$segment.Header.Sections[$k].Length } }
                    $found = $true
                }
            } finally {
                $segment.Stream.Dispose()
            }
        }
    }
    if (!$found) { return $null }
    return , $sizes
}

$monitor = startResourceMonitor $SampleMs
$searches = New-Object System.Collections.Generic.List[object]
$service = $null
try {
    $cache = newTsvTextCache
    # 絞る前の全部の pack の数（ループの前に 1 回だけ数える。検索の時間には含めない）
    $allPacks = @(getTebunkoProperty (& $getFiles @($Index)) @("ContentIndexFiles", "Packs")).Count
    setMonitorPhase $monitor "検索"
    # 画面を開いたときに当たる（司令のスレッドを始める。lib.ps1 の読み込みは司令のスレッドで行われ、1 回目の検索の時間に含まれる）
    if ($mode -eq "service") { $service = newSearchService $cache }
    for ($i = 1; $i -le $Count; $i++) {
        $r = if ($mode -eq "service") { invokeServiceSearch $service } else { invokeRunspaceSearch $cache }
        $row = [ordered]@{ N = $i; TotalMs = (roundMs $r.TotalMs); ShownMs = (roundMs $r.ShownMs); HitTotal = $r.HitTotal; LoadMs = (roundMs $r.LoadMs); ListMs = (roundMs $r.ListMs)
            MatchMs = (roundMs $r.MatchMs); Packs = $r.Packs; AllPacks = $allPacks; GramUsed = $r.GramUsed
            Route = $(if ([int]$r.PositionFiles -ge 1) { "位置" } else { "全文" }); PositionFiles = [int]$r.PositionFiles; AxisTotal = [long]$r.AxisTotal; Hits = $r.Hits; Truncated = $r.Truncated }
        $snap = getProcessSnapshot
        foreach ($k in $snap.Keys) { $row[$k] = $snap[$k] }
        $searches.Add($row)
        Write-Host ("  {0} {1}: {2:N0} ms（{3}{4} 件）" -f $Name, $i, $r.TotalMs, $r.Hits, $(if ($r.Truncated) { "+" } else { "" }))
    }
} finally {
    if ($service) { $service.Close() }
    $samples = stopResourceMonitor $monitor
# 区画の節の大きさは、検索の計測が終わってから数える（資源の計測の「検索」の段に含めない）
$gramSections = $null
if ($canPassWorkDir) { $gramSections = getGramSectionBytes ([Workspace]::new($gramWork)).GramDir }
}
$result = [ordered]@{
    Name = $Name; Word = $Word; Regex = $Regex; Mode = $mode; GramSections = $(if ($null -ne $gramSections) { [object[]]@($gramSections | ForEach-Object { [long]$_ }) } else { $null }); Searches = $searches.ToArray(); Samples = $samples
    PeakWorkingSetMB = [Math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
