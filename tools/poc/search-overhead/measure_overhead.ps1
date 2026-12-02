# PoC（製品には入れない）: 今の製品の検索の 1 回目と 2 回目の内訳を測る。tools\perf\measure_search.ps1 の service の流れを写し、
# 製品のコードに置いた印（shared/core/trace.ps1 の pocMark。プロセスで 1 つの入れ物に時刻を控える）を、検索 1 回ごとに読み出す。
#   -Fix   … 環境変数 TEBUNKO_POC_FIX に入れる直しの名前（カンマ区切り。空は今の製品と同じ動き。all は全部）。lib.ps1 を読む前に入れる
#   -Stop  … none（終わるまで）・shown（表がそろったら取り消す。上限を超えたと分かった時刻か、終わり）・page（-PageHits 件が受け渡しに入ったら取り消す）・first（1 件入ったら取り消す）
#   -ColdCache … 司令のスレッドを作る直前に OS のファイルキャッシュを空にする（CI の実行機の上だけ）
#   -WaitReady … 司令のスレッドの用意が済む（印 svc:ready）まで待ってから 1 回目の要求を送る（画面を開いてから語を打つ間に用意が済む場合。用意の間の印は ServiceMarks に分けて書く）
# 1 回ごとに、要求を送った時刻からの印（ms）・最初の 1 件・1 画面分・終わりの時刻と、当たりの指紋（受け渡しに入った順の行の SHA256）を -Out の JSON に書く。
# 1 回目は、司令のスレッドを作り始めた時刻からの印も書く（司令の用意: lib.ps1 の読み込み・照合のプール）。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$WordFile,
    [int]$Count = 2,
    [int]$Limit = 10000,
    [int]$PageHits = 13,
    [ValidateSet("none", "shown", "page", "first")][string]$Stop = "none",
    [string]$Fix = "",
    [Parameter(Mandatory = $true)][string]$Out,
    [switch]$ColdCache,
    [switch]$WaitReady
)

$ErrorActionPreference = "Stop"
[System.Environment]::SetEnvironmentVariable("TEBUNKO_POC_FIX", $Fix, "Process")
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\isolation\isolation_common.ps1".Replace('`', '``')))
assertToolPathsNotRealWorkspace @{ Out = $Out }
$workspaceGuard = startWorkspaceGuard -Prefix "tebunko-tool-ws"
try {
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\cold_cache.ps1".Replace('`', '``')))
if ($ColdCache -and !(isCiRunner)) { throw "-ColdCache は、GitHub のホストのランナーの上だけで使えます。" }
$lib = resolveTebunkoLib $Tool
. ([WildcardPattern]::Escape($lib.Replace('`', '``')))
$spec = [System.IO.File]::ReadAllText($WordFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$Name = [string]$spec.Name
$Word = [string]$spec.Word
$Regex = [bool]$spec.Regex
$gramWork = getPerfGramWorkDir $Index
if (!$gramWork) { throw "-Index は <W>\store\content\<名前> の形にしてください（gram 索引が効く形）。" }
# 用意の空の検索（直し prewarm）の検索先（画面では今のワークスペース）
[System.Environment]::SetEnvironmentVariable("TEBUNKO_POC_WARMDIR", $gramWork, "Process")
$searchFolders = @(@{ Root = ([Workspace]::new($gramWork)).IndexDir; RelPath = [System.IO.Path]::GetFileName($Index.TrimEnd("\", "/")); Recurse = $true })

$marks = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
[System.AppDomain]::CurrentDomain.SetData("tebunkoPocMarks", $marks)
$frequency = [double][System.Diagnostics.Stopwatch]::Frequency
function toMs([long]$from, [long]$to) { return [Math]::Round(($to - $from) * 1000.0 / $frequency, 1) }

function readMarks([long]$origin) {
    # 控えた印を全部取り出し、origin からの ms にする（同じ名前が何度もあれば、最初のものを名前のまま、2 回目以降は #2 などを付ける）
    $list = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $item = $null
    while ($marks.TryDequeue([ref]$item)) {
        $name = [string]$item[1]
        if ($seen.ContainsKey($name)) { $seen[$name]++; $name = "$name#$($seen[$name])" } else { $seen[$name] = 1 }
        $list.Add([ordered]@{ Name = $name; Ms = (toMs $origin ([long]$item[0])) })
    }
    return , $list.ToArray()
}

function invokeOne($service) {
    $origin = [System.Diagnostics.Stopwatch]::GetTimestamp()
    $request = $service.Request((newSearchRequest $Word (!$Regex) $searchFolders $Limit -workDir $gramWork))
    $firstHitMs = $null; $pageMs = $null; $listMs = $null; $stoppedMs = $null; $shownMs = $null
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $taken = 0
    $hit = $null
    $encoding = [System.Text.Encoding]::UTF8
    while ($true) {
        $finished = $request.Finished
        # 受け渡しの Queue から取り出しながら数える（画面が取り込むのと同じく、入った順）
        while ($request.Queue.TryDequeue([ref]$hit)) {
            $taken++
            $bytes = $encoding.GetBytes("$($hit.Root)|$($hit.RelPath)|$($hit.Book)|$($hit.Location)|$($hit.LineNumber)|$($hit.Line)`n")
            [void]$sha.TransformBlock($bytes, 0, $bytes.Length, $null, 0)
            $now = [System.Diagnostics.Stopwatch]::GetTimestamp()
            if ($taken -eq 1) { $firstHitMs = toMs $origin $now }
            if ($taken -eq $PageHits) { $pageMs = toMs $origin $now }
        }
        if ($null -eq $listMs -and $request.IndexTotal -ge 0) { $listMs = toMs $origin ([System.Diagnostics.Stopwatch]::GetTimestamp()) }
        if ($finished) { break }
        if ($null -eq $shownMs -and $request.Truncated) { $shownMs = toMs $origin ([System.Diagnostics.Stopwatch]::GetTimestamp()) }
        if ($null -eq $stoppedMs -and (($Stop -eq "page" -and $taken -ge $PageHits) -or ($Stop -eq "first" -and $taken -ge 1) -or ($Stop -eq "shown" -and $null -ne $shownMs))) {
            $request.Stop = $true
            $stoppedMs = toMs $origin ([System.Diagnostics.Stopwatch]::GetTimestamp())
        }
        if (!$service.IsRunning()) { throw "検索のスレッドが止まりました: $($service.GetFailure())" }
        [System.Threading.Thread]::Sleep(2)
    }
    $totalMs = toMs $origin ([System.Diagnostics.Stopwatch]::GetTimestamp())
    if ($null -eq $shownMs) { $shownMs = $totalMs }
    if ($request.Error) { throw "検索に失敗しました: $($request.Error)" }
    [void]$sha.TransformFinalBlock((New-Object 'byte[]' 0), 0, 0)
    $digest = [System.BitConverter]::ToString($sha.Hash).Replace("-", "").Substring(0, 16)
    $route = if ($request.Narrowed) { "narrow" } elseif ($request.GramUsed) { "gram" } else { "all" }
    return [ordered]@{ Origin = $origin; TotalMs = $totalMs; ShownMs = $shownMs; FirstHitMs = $firstHitMs; PageMs = $pageMs; ListMs = $listMs; StoppedMs = $stoppedMs
        Route = $route; Packs = [int]$request.IndexTotal; Hits = $taken; HitTotal = [int]$request.HitTotal; Truncated = [bool]$request.Truncated; Cancelled = [bool]$request.Cancelled; Digest = $digest }
}

$searches = New-Object System.Collections.Generic.List[object]
$service = $null
try {
    $cache = newTsvTextCache
    $volume = getVolumeName $Index
    [void](getReadCounters $volume)
    if ($ColdCache) { initFileCacheClearer }
    $clearSeconds = $null
    $firstBefore = $null
    if ($ColdCache) { $clearSeconds = clearFileCache; $firstBefore = getReadCounters $volume }
    [void](readMarks 0)
    $serviceStart = [System.Diagnostics.Stopwatch]::GetTimestamp()
    $service = newSearchService $cache
    $serviceCreatedMs = toMs $serviceStart ([System.Diagnostics.Stopwatch]::GetTimestamp())
    $serviceMarks = $null
    $serviceReadyMs = $null
    if ($WaitReady) {
        while (!(@($marks.ToArray() | ForEach-Object { $_[1] }) -contains "svc:ready")) {
            if (!$service.IsRunning()) { throw "検索のスレッドが止まりました: $($service.GetFailure())" }
            [System.Threading.Thread]::Sleep(10)
        }
        $serviceReadyMs = toMs $serviceStart ([System.Diagnostics.Stopwatch]::GetTimestamp())
        $serviceMarks = readMarks $serviceStart
    }
    for ($i = 1; $i -le $Count; $i++) {
        $before = $(if ($i -eq 1 -and $firstBefore) { $firstBefore } else { getReadCounters $volume })
        $r = invokeOne $service
        $io = getColdRatio $before (getReadCounters $volume)
        # 1 回目の印は司令のスレッドを作り始めた時刻から、2 回目以降は要求を送った時刻から
        # -WaitReady のときは、1 回目も要求を送った時刻から（用意の間の印は ServiceMarks）
        $origin = if ($i -eq 1 -and !$WaitReady) { $serviceStart } else { $r.Origin }
        $offset = if ($i -eq 1 -and !$WaitReady) { toMs $serviceStart $r.Origin } else { 0 }
        $row = [ordered]@{ N = $i; Fix = $Fix; Stop = $Stop; WaitReady = [bool]$WaitReady; RequestAtMs = $offset; ServiceCreatedMs = $(if ($i -eq 1) { $serviceCreatedMs } else { $null })
            ServiceReadyMs = $(if ($i -eq 1) { $serviceReadyMs } else { $null }); ServiceMarks = $(if ($i -eq 1) { $serviceMarks } else { $null }) }
        foreach ($k in $r.Keys) { if ($k -ne "Origin") { $row[$k] = $r[$k] } }
        $row.Marks = readMarks $origin
        $row.VolumeReadBytes = $io.VolumeReadBytes; $row.ProcessReadBytes = $io.ProcessReadBytes; $row.ColdRatio = $io.ColdRatio
        $searches.Add($row)
        [Console]::Out.WriteLine(("  {0} [{1}] {2}: total {3:N0} ms / first {4} / page {5} / list {6}（{7} 件 {8}）" -f $Name, $Fix, $i, $r.TotalMs, $r.FirstHitMs, $r.PageMs, $r.ListMs, $r.Hits, $r.Digest))
    }
} finally {
    if ($service) { $service.Close() }
}
$result = [ordered]@{
    Name = $Name; Word = $Word; Regex = $Regex; Fix = $Fix; Stop = $Stop; WaitReady = [bool]$WaitReady; PageHits = $PageHits; ColdCache = [bool]$ColdCache; ClearCacheSeconds = $clearSeconds
    Cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim(); Cores = [Environment]::ProcessorCount; Searches = $searches.ToArray()
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 8), (New-Object System.Text.UTF8Encoding($false)))
} finally {
    $guardReport = finishWorkspaceGuard $workspaceGuard
}
if ($guardReport.ExitCode -ne 0) {
    throw ($guardReport.Lines -join "`n")
}
