# 1 つの語で、同じプロセスのまま -Count 回続けて検索し、1 回ごとの時間とメモリを測る。tools\measure_perf.ps1 が語ごとに別のプロセスで起動する。
# 検索は、測る tebunko の画面と同じ流れで行う。
#   service  … #102 以降。検索の司令のスレッド（newSearchService）をプロセスで 1 つ作り、要求（newSearchRequest）を順に送る。
#              lib.ps1 の読み込みと照合のプールの用意（用意の空の検索がある版はそれも）は、司令のスレッドが始めに 1 回だけ行う。
#              画面を開いてから利用者が語を打つ間に済む前提で、用意が済むのを待ってから 1 回目を送る（用意の時間は 1 回目に含めず、1 回目の行の ReadyMs に入れる）。
#              済んだことが分からない版（IsReady も GetReadyTicks も無い）は待たない
#   runspace … #102 より前。検索のたびに新しい Runspace で lib.ps1 を読み込み、列挙して照合する（newSearchService が無い版）
# 置き場が <W>\store\content\<名前> の形で、要求に workDir を渡せる版では、検索先を画面と同じ形（Root = <W>\store\content・RelPath = <名前>）で渡し、
# 要求に workDir も渡す（検索が <W>\store\gram の gram 索引を探せる）。
# 検索 1 回ごとの数え方の名前:
#   Route             … 経路。gram（gram 索引で pack を絞って照合した）・all（絞らずに全部を照合した）・narrow（前の検索のヒットだけを照合し直した）
#   PacksBeforeNarrow … 絞る前の全部の pack の数（ループの前に 1 回数える）
#   PacksAfterNarrow  … 絞った後の、照合した pack の数（Route が all なら全部の数と同じ）
#   GramRecords       … gram 索引を行まで引いた（C# の部品で 記録まで の区画を引いた）ときの、候補の記録（行）の数。行まで引かなかった回・前の版は $null
#   HitPacks          … ヒットのあった pack の数（ヒットの Root・RelPath の重なりを除いた数。上限で打ち切った回は、打ち切るまでの数）
#   ProcessReadBytes・VolumeReadBytes … その検索の間にプロセスが読んだ量・置き場のボリュームが物理的に読んだ量（バイト）
# 検索のキャッシュ（newTsvTextCache）は、画面と同じくプロセスで 1 つを持ち続ける。1 回目は「画面を開き直した直後の検索」に当たる。
# -Limit は検索結果の件数の上限（既定 10000。0 は制限なし。設定 searchLimit と同じ）。
# -PageHits は「表の最初の 1 画面分」の件数（既定 50。G1 の、索引で絞れない語・散らばる語の測る所）。検索 1 回ごとに、要求を送ってから、
#   ヒットが司令のスレッドから画面への受け渡し（要求の Queue）に 1 件入るまで（FirstHitMs）と、-PageHits 件入るまで（PageMs）を記録する。
#   そこまで届かなかった回は $null（ヒットが -PageHits 件より少ない語の PageMs など）。画面がヒットを取り込む間隔（100 ms）と描く時間は含まない。
# 検索する語は -WordFile の JSON（Name・Word・Regex）で受け取る（日本語や正規表現を引数で渡すと崩れることがあるため）。
# 検索 1 回ごとに、その検索の間に置き場のボリュームが物理的に読んだ量（VolumeReadBytes）・このプロセスが読んだ量（ProcessReadBytes）と、その割合（ColdRatio）を記録する（tools\perf\cold_cache.ps1）。
# -ColdCache は、WMI の空読みとキャッシュを空にする型のコンパイルを済ませた後、司令のスレッドを作る直前に OS のファイルキャッシュを空にする（CI の実行機の上だけ。1 回目が「冷えた 1 回目」になる）。
# 結果（検索 1 回ごとの時間・ヒット件数・メモリと、リソースの記録）を -Out の JSON に書く。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$WordFile,
    [int]$Count = 20,
    [int]$Limit = 10000,
    [int]$PageHits = 50,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$SampleMs = 200,
    [switch]$ColdCache
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\isolation\isolation_common.ps1".Replace('`', '``')))
# 書き込み先が利用者の既定のワークスペースの中なら、書く前に止める
assertToolPathsNotRealWorkspace @{ Out = $Out }
# 動かす間は、使い捨ての既定のワークスペースに差し替える（子のプロセス・Runspace にも引き継がれる）。終わったら元に戻し、既定のワークスペースの前後を比べる
$workspaceGuard = startWorkspaceGuard -Prefix "tebunko-tool-ws"
try {
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\cold_cache.ps1".Replace('`', '``')))
# 手元の PC のキャッシュは捨てないので、測る前に止める
if ($ColdCache -and !(isCiRunner)) { throw "-ColdCache（OS のファイルキャッシュを空にする）は、GitHub のホストのランナーの上だけで使えます。" }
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
    $firstHitMs = $null
    $pageMs = $null
    while (!$request.Finished) {
        # 最初の 1 件・最初の 1 画面分が受け渡しに入った時刻（画面はここから取り込む）。両方を記録した後は数えない。
        # この道は、検索が待つ間隔（5 ms）より長くかかるときだけ通る。テストの小さなインデックスでは検索が先に終わり、下の「終わった時刻にする」道を通るので、
        # テストでは確かめていない（確かめるには検索を遅らせる仕掛けが要る）。値の正しさは perf.yml の scale 1 の run で、TotalMs より小さく出ることで見る
        if ($null -eq $pageMs) {
            $queued = $request.Queue.Count
            if ($null -eq $firstHitMs -and $queued -ge 1) { $firstHitMs = $watch.Elapsed.TotalMilliseconds }
            if ($queued -ge $PageHits) { $pageMs = $watch.Elapsed.TotalMilliseconds }
        }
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
    $hitPacks = New-Object System.Collections.Generic.HashSet[string]
    while ($request.Queue.TryDequeue([ref]$hit)) { $hits++; [void]$hitPacks.Add("$($hit.Root)|$($hit.RelPath)") }
    # 待つ間に見えなかった（終わる直前に入った）ときは、終わった時刻にする
    if ($null -eq $firstHitMs -and $hits -ge 1) { $firstHitMs = $totalMs }
    if ($null -eq $pageMs -and $hits -ge $PageHits) { $pageMs = $totalMs }
    $route = if ($request.ContainsKey("Narrowed") -and $request.Narrowed) { "narrow" } elseif ($request.GramUsed) { "gram" } else { "all" }
    $gramRecords = $(if ($route -eq "gram" -and $request.ContainsKey("GramRecords")) { $request.GramRecords })
    return @{ TotalMs = $totalMs; ShownMs = $shownMs; FirstHitMs = $firstHitMs; PageMs = $pageMs; HitTotal = $hitTotal; LoadMs = $null; ListMs = $listMs; MatchMs = $totalMs - $listMs; PacksAfterNarrow = [int]$request.IndexTotal; Route = $route; GramRecords = $gramRecords; HitPacks = $hitPacks.Count; Hits = $hits; Truncated = [bool]$request.Truncated }
}

function newServiceForMeasure($cache) {
    # 検索の司令のスレッドを作る。用意の空の検索がある版（newSearchService -prewarmDir）は、測るワークスペースを探させる（画面では今のワークスペース）。
    # IsReady が無く GetReadyTicks がある版は、用意が済んだ時刻を読めるよう処理の記録を入れる（区分 startup。検索の記録は書かない）
    $type = "SearchService" -as [type]
    $hasIsReady = $type -and $type.GetMethod("IsReady")
    if (!$hasIsReady -and $type -and $type.GetMethod("GetReadyTicks") -and (Get-Command initTrace -CommandType Function -ErrorAction SilentlyContinue)) { initTrace "startup" }
    if ($gramWork -and (Get-Command newSearchService).Parameters.ContainsKey("prewarmDir")) { return newSearchService $cache -prewarmDir $gramWork }
    return newSearchService $cache
}

function waitServiceReady($service, $watch) {
    # 司令のスレッドの用意が済むまで待ち、司令のスレッドを作り始めてからの時間（ミリ秒）を返す。済んだことが分からない版は待たずに $null
    $hasIsReady = [bool]$service.GetType().GetMethod("IsReady")
    $hasTicks = !$hasIsReady -and [bool]$service.GetType().GetMethod("GetReadyTicks") -and (Get-Command testTraceActive -CommandType Function -ErrorAction SilentlyContinue) -and (testTraceActive)
    if (!$hasIsReady -and !$hasTicks) { return $null }
    while ($true) {
        if ($hasIsReady -and $service.IsReady()) { break }
        if ($hasTicks -and $service.GetReadyTicks() -gt 0) { break }
        if (!$service.IsRunning()) { throw "検索のスレッドが止まりました: $($service.GetFailure())" }
        if ($watch.Elapsed.TotalSeconds -gt 300) { throw "検索の司令のスレッドの用意が 300 秒で済みませんでした。" }
        [System.Threading.Thread]::Sleep(5)
    }
    $elapsed = $watch.Elapsed.TotalMilliseconds
    # 用意の空の検索がある版で、最後まで通らなかった（失敗・止められた）なら、温めずに測ることになるので失敗にする（ネットワークの場所で行わなかったときは除く）
    $prewarm = $(if ($hasIsReady) { $service.Prewarm })
    if ($null -ne $prewarm -and !$prewarm.Completed -and !$prewarm.Skipped) { throw "検索の司令の用意の空の検索が、最後まで通りませんでした。" }
    return $elapsed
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
    $hitPacks = @($r.Hits | ForEach-Object { "$($_.Root)|$($_.RelPath)" } | Select-Object -Unique).Count
    @{ LoadMs = $load; ListMs = $list; MatchMs = $step.Elapsed.TotalMilliseconds; TotalMs = $total.Elapsed.TotalMilliseconds; ShownMs = $total.Elapsed.TotalMilliseconds; FirstHitMs = $null; PageMs = $null; HitTotal = $null; PacksAfterNarrow = $files.Count; Route = "all"; GramRecords = $null; HitPacks = $hitPacks; Hits = $r.Hits.Count; Truncated = [bool]$r.Truncated }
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

$monitor = startResourceMonitor $SampleMs
$searches = New-Object System.Collections.Generic.List[object]
$service = $null
try {
    $cache = newTsvTextCache
    # 絞る前の全部の pack の数（ループの前に 1 回だけ数える。検索の時間には含めない）
    $allPacks = @(getTebunkoProperty (& $getFiles @($Index)) @("ContentIndexFiles", "Packs")).Count
    setMonitorPhase $monitor "検索"
    # 読んだ量の数え（WMI）の 1 回目と、キャッシュを空にする型のコンパイルは遅いので、司令のスレッドを作る前に済ませる
    $volume = getVolumeName $Index
    [void](getReadCounters $volume)
    if ($ColdCache) { initFileCacheClearer }
    # -ColdCache: 司令のスレッドを作る直前に空にする（司令のスレッドの lib.ps1 の読み込みも含めて、1 回目の検索が冷えた状態から始まる）。
    # 1 回目の読んだ量は、空にした直後から数える（司令のスレッドを作る間の読みも 1 回目に入れる）
    $clearSeconds = $null
    $firstBefore = $null
    if ($ColdCache) { $clearSeconds = clearFileCache; $firstBefore = getReadCounters $volume }
    # 画面を開いたときに当たる（司令のスレッドを始める。lib.ps1 の読み込みは司令のスレッドで行われる）。用意が済むまで待つ（waitServiceReady）
    $readyMs = $null
    if ($mode -eq "service") {
        $readyWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $service = newServiceForMeasure $cache
        $readyMs = waitServiceReady $service $readyWatch
    }
    for ($i = 1; $i -le $Count; $i++) {
        $before = $(if ($i -eq 1 -and $firstBefore) { $firstBefore } else { getReadCounters $volume })
        $r = if ($mode -eq "service") { invokeServiceSearch $service } else { invokeRunspaceSearch $cache }
        $io = getColdRatio $before (getReadCounters $volume)
        $row = [ordered]@{ N = $i; TotalMs = (roundMs $r.TotalMs); ShownMs = (roundMs $r.ShownMs); FirstHitMs = (roundMs $r.FirstHitMs); PageMs = (roundMs $r.PageMs); HitTotal = $r.HitTotal; LoadMs = (roundMs $r.LoadMs); ListMs = (roundMs $r.ListMs)
            MatchMs = (roundMs $r.MatchMs); ReadyMs = $(if ($i -eq 1) { roundMs $readyMs }); Route = $r.Route; PacksBeforeNarrow = $allPacks; PacksAfterNarrow = $r.PacksAfterNarrow; GramRecords = $r.GramRecords; HitPacks = $r.HitPacks; Hits = $r.Hits; Truncated = $r.Truncated
            VolumeReadBytes = $io.VolumeReadBytes; ProcessReadBytes = $io.ProcessReadBytes; ColdRatio = $io.ColdRatio }
        $snap = getProcessSnapshot
        foreach ($k in $snap.Keys) { $row[$k] = $snap[$k] }
        $searches.Add($row)
        Write-Host ("  {0} {1}: {2:N0} ms（{3}{4} 件）" -f $Name, $i, $r.TotalMs, $r.Hits, $(if ($r.Truncated) { "+" } else { "" }))
    }
} finally {
    if ($service) { $service.Close() }
    $samples = stopResourceMonitor $monitor
}
# 照合がどの道を通ったか（C# の部品を使うかの理由。getNativeCoreStatus の Reason。loaded なら C# の部品。関数の無い前の版は空）
$nativeReason = $(if (Get-Command getNativeCoreStatus -ErrorAction SilentlyContinue) { [string](getNativeCoreStatus).Reason } else { "" })
$result = [ordered]@{
    Name = $Name; Word = $Word; Regex = $Regex; Mode = $mode; PageHits = $PageHits; ColdCache = [bool]$ColdCache; ClearCacheSeconds = $clearSeconds; Volume = $volume; Searches = $searches.ToArray(); Samples = $samples; Native = $nativeReason
    PeakWorkingSetMB = [Math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
} finally {
    $guardReport = finishWorkspaceGuard $workspaceGuard
}
if ($guardReport.ExitCode -ne 0) {
    throw ($guardReport.Lines -join "`n")
}
