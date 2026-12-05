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
    [int]$SampleMs = 200,
    # 調べ（全件の出力の内訳）: 空でなければ、通常の計測の後に内訳を取る試しを流し、結果をこの JSON に書く
    [string]$ProbeOut = "",
    # full（通常の計測 + 調べ）・gc（GC の設定を変えた子のプロセス。CSV の調べだけ）
    [string]$Mode = "full"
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

#region 調べ（全件の出力の内訳）
# 製品のコード（invokeSearchExport・searchContentIndex・作業のスクリプト）が、要求の Probe に区切りの刻み（Stopwatch.GetTimestamp）を残す。
# ここでそれを、段階ごと・作業ごとのミリ秒にまとめる。刻みはプロセスの中で共通なので、司令のスレッドと作業のスレッドの刻みをそのまま比べられる
$probeFreq = [System.Diagnostics.Stopwatch]::Frequency / 1000.0
$probeResults = New-Object System.Collections.Generic.List[object]

function newExportProbe {
    return [hashtable]::Synchronized(@{ Marks = [hashtable]::Synchronized(@{}); ToArrayTicks = 0L; WriteTicks = 0L; UnwrapCalls = 0 })
}

function getProbeThreadCpu {
    # 今のスレッドの CPU 時間（100 ns の Ticks）
    $tid = [System.AppDomain]::GetCurrentThreadId()
    foreach ($thread in [System.Diagnostics.Process]::GetCurrentProcess().Threads) {
        if ($thread.Id -eq $tid) { return $thread.TotalProcessorTime.Ticks }
    }
    return 0L
}

function getProbeSnapshot {
    $process = [System.Diagnostics.Process]::GetCurrentProcess()
    return @{ Ts = [System.Diagnostics.Stopwatch]::GetTimestamp(); Gc = @([System.GC]::CollectionCount(0), [System.GC]::CollectionCount(1), [System.GC]::CollectionCount(2))
        ProcCpu = $process.TotalProcessorTime.Ticks; ThreadCpu = (getProbeThreadCpu) }
}

function getProbeMs($from, $to) {
    if ($null -eq $from -or $null -eq $to -or $from -eq 0 -or $to -eq 0) { return $null }
    return [Math]::Round(([long]$to - [long]$from) / $probeFreq, 1)
}

function addProbeResult($result) {
    $probeResults.Add($result)
    $r = $result
    Write-Information ("  [調べ] {0} {1} {2}: 全体 {3:N0} ms・作る {4}・表 {5}・溢れ {6}（プール {7}・受け取り待ち {8}・書く {9}・最初の答え {10}）・閉じる {11}・作業の和 {12}（読む {13}・照合 {14}・包む {15}・他 {16}）・作業の使用率 {17}・GC {18}・CPU {19}" -f `
            $r.Label, $r.Format, $r.Run, $r.TotalMs, $r.SinkMs, $r.ShownMs, $r.OverflowMs, $r.PoolCreateMs, $r.RecvWaitMs, $r.WriteMs, $r.FirstResultMs, $r.CloseMs,
        $r.WorkerWallMs, $r.ReadMs, $r.MatchMs, $r.WrapMs, $r.WorkerOtherMs, $r.Utilization, ($r.Gc -join "/"), $r.ProcCpuMs) -InformationAction Continue
}

function convertProbeTasks($probe, [long]$t0) {
    # 作業ごとの刻みを、t0 からのミリ秒の並びにする: Slot・Hits・Submit・Start・End・Recv0・Recv1・Prog0・Prog1・Read・Match・Wrap・CpuMs・Tid
    $rows = New-Object System.Collections.Generic.List[object]
    if ($null -eq $probe.Tasks) { return , $rows.ToArray() }
    foreach ($task in $probe.Tasks) {
        $w = $task.Worker
        $ticks = $(if ($null -ne $w) { $w[2] } else { $null })
        $rows.Add(@($task.Slot, $task.Hits, (getProbeMs $t0 $task.Submit), (getProbeMs $t0 $(if ($w) { $w[0] })), (getProbeMs $t0 $(if ($w) { $w[1] })),
                (getProbeMs $t0 $task.Recv0), (getProbeMs $t0 $task.Recv1), (getProbeMs $t0 $task.Prog0), (getProbeMs $t0 $task.Prog1),
                $(if ($ticks) { [Math]::Round($ticks[0] / $probeFreq, 1) }), $(if ($ticks) { [Math]::Round($ticks[1] / $probeFreq, 1) }), $(if ($ticks) { [Math]::Round($ticks[2] / $probeFreq, 1) }),
                $(if ($w) { [Math]::Round($w[4] / 10000.0, 1) }), $(if ($w) { $w[3] })))
    }
    return , $rows.ToArray()
}

function measureProbeTasks($probe, [hashtable]$out, $loopStart) {
    # 作業の並びから、司令のスレッドの待ち・書く時間と、作業のスレッドの和・使用率を出す
    # List[object] を @() に渡すと 5.1 で落ちるので、そのまま読む
    $tasks = $probe.Tasks
    if ($null -eq $tasks -or $tasks.Count -eq 0) { return }
    $recv = 0L; $prog = 0L; $wall = 0L; $read = 0L; $match = 0L; $wrap = 0L; $cpu = 0L; $queue = 0L; $ready = 0L; $hits = 0L
    $minStart = [long]::MaxValue; $maxEnd = 0L; $firstRecv = [long]::MaxValue
    $tids = New-Object 'System.Collections.Generic.HashSet[long]'
    foreach ($task in $tasks) {
        $recv += $task.Recv1 - $task.Recv0
        $prog += $task.Prog1 - $task.Prog0
        $hits += $task.Hits
        if ($task.Recv1 -lt $firstRecv) { $firstRecv = $task.Recv1 }
        $w = $task.Worker
        if ($null -eq $w) { continue }
        $wall += $w[1] - $w[0]
        $read += $w[2][0]; $match += $w[2][1]; $wrap += $w[2][2]
        $cpu += $w[4]
        [void]$tids.Add([long]$w[3])
        if ($w[0] -gt $task.Submit) { $queue += $w[0] - $task.Submit }
        if ($task.Recv0 -gt $w[1]) { $ready += $task.Recv0 - $w[1] }
        if ($w[0] -lt $minStart) { $minStart = $w[0] }
        if ($w[1] -gt $maxEnd) { $maxEnd = $w[1] }
    }
    $out.RecvWaitMs = [Math]::Round($recv / $probeFreq, 1)
    $out.ProgressMs = [Math]::Round($prog / $probeFreq, 1)
    $out.FirstResultMs = getProbeMs $loopStart $firstRecv
    $out.WorkerWallMs = [Math]::Round($wall / $probeFreq, 1)
    $out.ReadMs = [Math]::Round($read / $probeFreq, 1)
    $out.MatchMs = [Math]::Round($match / $probeFreq, 1)
    $out.WrapMs = [Math]::Round($wrap / $probeFreq, 1)
    $out.WorkerOtherMs = [Math]::Round(($wall - $read - $match - $wrap) / $probeFreq, 1)
    $out.WorkerCpuMs = [Math]::Round($cpu / 10000.0, 1)
    $out.QueueMs = [Math]::Round($queue / $probeFreq, 1)
    $out.ReadyUnreceivedMs = [Math]::Round($ready / $probeFreq, 1)
    $out.WorkerSpanMs = getProbeMs $minStart $maxEnd
    $out.LastWorkerEnd = $maxEnd
    $out.Threads = $tids.Count
    $out.TaskHits = $hits
    if ($out.WorkerSpanMs -gt 0 -and $probe.Workers -gt 0) { $out.Utilization = [Math]::Round($out.WorkerWallMs / ($probe.Workers * $out.WorkerSpanMs), 3) }
}

function convertProbeResult($request, $before, $after, [string]$label, [string]$format, [int]$run) {
    # 1 回の出力（要求の Probe）を、段階ごとのミリ秒にまとめる
    $probe = $request.Probe
    $m = $probe.Marks
    $t0 = $before.Ts
    $out = [ordered]@{ Label = $label; Format = $format; Run = $run; TotalMs = (getProbeMs $t0 $after.Ts); Outcome = [string]$request.Outcome; Written = [int]$request.Written
        SetupMs = (getProbeMs $t0 $m.Setup); SinkMs = (getProbeMs $m.Setup $m.Sink); ShownMs = (getProbeMs $m.Sink $m.Shown); IndexCheckMs = (getProbeMs $m.Shown $m.IndexChecked)
        OverflowMs = (getProbeMs $m.IndexChecked $m.Body); CloseMs = (getProbeMs $m.Body $m.Close); ReplaceMs = (getProbeMs $m.Close $m.Replace); AfterMs = (getProbeMs $m.Replace $after.Ts)
        PoolCreateMs = $(if ($probe.PoolCreate) { getProbeMs $probe.PoolCreate[0] $probe.PoolCreate[1] } else { 0 })
        ToArrayMs = [Math]::Round($probe.ToArrayTicks / $probeFreq, 1); WriteMs = [Math]::Round($probe.WriteTicks / $probeFreq, 1); UnwrapCalls = $probe.UnwrapCalls
        Workers = $probe.Workers; TaskCount = $probe.TaskCount
        Gc = @(($after.Gc[0] - $before.Gc[0]), ($after.Gc[1] - $before.Gc[1]), ($after.Gc[2] - $before.Gc[2]))
        ProcCpuMs = [Math]::Round(($after.ProcCpu - $before.ProcCpu) / 10000.0, 1); MainCpuMs = [Math]::Round(($after.ThreadCpu - $before.ThreadCpu) / 10000.0, 1) }
    $loopStart = $(if ($probe.PoolCreate) { $probe.PoolCreate[1] } else { $m.IndexChecked })
    measureProbeTasks $probe $out $loopStart
    $out.TailMs = $(if ($out.LastWorkerEnd) { getProbeMs $out.LastWorkerEnd $m.Body } else { $null })
    $out.Remove("LastWorkerEnd")
    $out.Tasks = convertProbeTasks $probe $t0
    return $out
}

function invokeProbeExport([string]$label, [string]$format, [int]$run, $pool, [bool]$cpu = $false) {
    # 出力を、この（計測の）スレッドで直に 1 回行う（pool が $null なら、製品と同じく出力のたびにプールを作る）
    $path = Join-Path $dir "probe.$format"
    $request = newExportRequest $source $path $shown "" $Word $format
    $request.Probe = newExportProbe
    if ($null -ne $pool) { $request.Pool = $pool }
    if ($cpu) { $request.ProbeCpu = $true }
    $before = getProbeSnapshot
    [void](invokeSearchExport $request)
    $after = getProbeSnapshot
    if ([System.IO.File]::Exists($path)) { [System.IO.File]::Delete($path) }
    if ($request.Outcome -ne "Done") { Write-Warning "調べの出力が終わりませんでした: $label $($request.Outcome) $($request.Error)" }
    addProbeResult (convertProbeResult $request $before $after $label $format $run)
}

function invokeProbeMatchOnly([string]$label, [int]$run, $pool, [bool]$cpu = $false, $collectList = $null) {
    # 書かずに、溢れの照合し直しと同じ照合だけを流す（collectList があれば、包まないヒットを溜める）
    $stop = [hashtable]::Synchronized(@{ Stop = $false; ProbeCpu = $cpu })
    $probe = newExportProbe
    $before = getProbeSnapshot
    $probe.Marks.IndexChecked = $before.Ts
    $null = searchContentIndex $source.Word $source.ContentIndexFiles ([bool]$source.SimpleMatch) 0 -caseSensitive ([bool]$source.CaseSensitive) `
        -fileFilter ([string]$source.FileFilter) -includeShapes ([bool]$source.IncludeShapes) -includeComments ([bool]$source.IncludeComments) `
        -keepHits $false -stopSignal $stop -pool $pool -probe $probe -onProgress {
        param ($done, $total, $newHits, $hitTotal, $nativeHits)
        if ($null -ne $collectList) { $collectList.AddRange($nativeHits) }
    }
    $after = getProbeSnapshot
    $probe.Marks.Body = $after.Ts
    $fake = @{ Probe = $probe; Outcome = "Done"; Written = 0 }
    addProbeResult (convertProbeResult $fake $before $after $label "-" $run)
}

function invokeProbeWriteOnly([string]$format, $hitArray, [int]$run) {
    # 溜めたヒットを、照合と重ねずに、この（計測の）スレッドだけで書く（開く・書く・閉じる＝見出しを付けて写す）
    $path = Join-Path $dir "probe-write.$format"
    $newPath = "$path.new"
    $bodyPath = "$path.body"
    $request = newExportRequest $source $path $shown "" $Word $format
    $before = getProbeSnapshot
    $state = newSearchExportSink $format $bodyPath $newPath
    $t1 = [System.Diagnostics.Stopwatch]::GetTimestamp()
    [void](writeSearchExportNativeHits $request $state $hitArray 0 "")
    $t2 = [System.Diagnostics.Stopwatch]::GetTimestamp()
    [void](closeSearchExportSink $state $bodyPath $newPath)
    $t3 = [System.Diagnostics.Stopwatch]::GetTimestamp()
    $after = getProbeSnapshot
    foreach ($p in @($path, $newPath, $bodyPath)) { if ([System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } }
    $out = [ordered]@{ Label = "write-only"; Format = $format; Run = $run; TotalMs = (getProbeMs $before.Ts $after.Ts); Written = $state.Count
        SinkMs = (getProbeMs $before.Ts $t1); WriteMs = (getProbeMs $t1 $t2); CloseMs = (getProbeMs $t2 $t3)
        Gc = @(($after.Gc[0] - $before.Gc[0]), ($after.Gc[1] - $before.Gc[1]), ($after.Gc[2] - $before.Gc[2]))
        ProcCpuMs = [Math]::Round(($after.ProcCpu - $before.ProcCpu) / 10000.0, 1); MainCpuMs = [Math]::Round(($after.ThreadCpu - $before.ThreadCpu) / 10000.0, 1) }
    $probeResults.Add($out)
    Write-Information ("  [調べ] write-only {0} {1}: 全体 {2:N0} ms・開く {3}・書く {4}・閉じる {5}・GC {6}・CPU {7}・このスレッドの CPU {8}" -f $format, $run, $out.TotalMs, $out.SinkMs, $out.WriteMs, $out.CloseMs, ($out.Gc -join "/"), $out.ProcCpuMs, $out.MainCpuMs) -InformationAction Continue
}

function invokeProbePoolRuns([string]$label, [int]$workers, [bool]$cpu = $false) {
    # 前もって作ったプール（workers 本）を使い回して出力する。1 回目は捨て（ランスペースの用意を含む）として warm の名前で残す
    $pool = newContentIndexWorkerPool $workers
    try {
        invokeProbeExport "$label-warm" "csv" 0 $pool
        for ($i = 1; $i -le $Repeat; $i++) { invokeProbeExport $label "csv" $i $pool $cpu }
        if ($Mode -ne "gc" -and $cpu -eq $false -and $workers -eq (getWorkerCount)) {
            for ($i = 1; $i -le $Repeat; $i++) { invokeProbeExport "$label-cpu" "csv" $i $pool $true }
            for ($i = 1; $i -le $Repeat; $i++) { invokeProbeMatchOnly "match-only-$label" $i $pool }
            invokeProbeMatchOnly "match-only-$label-cpu" 1 $pool $true
        }
    } finally {
        $pool.Close()
    }
}

function invokeProbeExperiments {
    # 通常の計測の後に、内訳を取る試しを流す（CSV。1 万件の表の分は検索で受け取ったもの）
    if ($Mode -eq "gc") {
        invokeProbePoolRuns "direct-pool$(getWorkerCount)" (getWorkerCount)
        return
    }
    for ($i = 1; $i -le $Repeat; $i++) { invokeProbeExport "direct-own" "csv" $i $null }
    $n = getWorkerCount
    invokeProbePoolRuns "direct-pool$n" $n
    foreach ($k in @(2, 4)) {
        if ($k -ne $n) { invokeProbePoolRuns "direct-pool$k" $k }
    }
    # 照合だけで、包まないヒットを全部溜めてから、書くだけを測る
    $core = getNativeCore
    if ($null -eq $core) { return }
    $pool = newContentIndexWorkerPool $n
    try {
        $all = [System.Activator]::CreateInstance([System.Collections.Generic.List`1].MakeGenericType($core.Hit))
        invokeProbeMatchOnly "match-collect" 1 $pool $false $all
    } finally {
        $pool.Close()
    }
    $array = $all.ToArray()
    $all = $null
    for ($i = 1; $i -le $Repeat; $i++) { invokeProbeWriteOnly "csv" $array $i }
    invokeProbeWriteOnly "tsv" $array 1
    $array = $null
    [System.GC]::Collect()
}

function invokeProbeGcChildren {
    # GC の設定を変えた子のプロセス（同じ検索・CSV の出力）で、GC の重さを見る
    # （COMPlus_gcServer は .NET Framework の powershell.exe では効かなかったので使わない。gen0 の大きさ（256 MB）と、並行 GC を止めるものを試す）
    foreach ($gc in @(@{ Name = "gcGen0-256MB"; Var = "COMPlus_GCgen0size"; Value = "10000000" }, @{ Name = "gcNonConcurrent"; Var = "COMPlus_gcConcurrent"; Value = "0" })) {
        $childProbe = Join-Path $Work "probe-$($gc.Name).json"
        [System.Environment]::SetEnvironmentVariable($gc.Var, $gc.Value, "Process")
        try {
            invokeChildScript $PSCommandPath @("-Tool", $Tool, "-Index", $Index, "-WordFile", $WordFile, "-Work", $Work, "-Out", (Join-Path $Work "probe-$($gc.Name)-out.json"),
                "-Repeat", $Repeat, "-Limit", $Limit, "-SampleMs", $SampleMs, "-ProbeOut", $childProbe, "-Mode", "gc")
            $child = [System.IO.File]::ReadAllText($childProbe, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
            foreach ($r in $child.Results) {
                $r.Label = "$($gc.Name):$($r.Label)"
                $probeResults.Add($r)
            }
            Write-Information ("  [調べ] {0}: IsServerGC {1}・LatencyMode {2}" -f $gc.Name, $child.IsServerGC, $child.LatencyMode) -InformationAction Continue
        } catch {
            Write-Warning "GC の設定を変えた子が失敗しました（$($gc.Name)）: $($_.Exception.Message)"
        } finally {
            [System.Environment]::SetEnvironmentVariable($gc.Var, $null, "Process")
        }
    }
}

function writeProbeResults {
    $doc = [ordered]@{ Mode = $Mode; IsServerGC = [System.Runtime.GCSettings]::IsServerGC; LatencyMode = [string][System.Runtime.GCSettings]::LatencyMode
        Cores = [Environment]::ProcessorCount; DefaultWorkers = (getWorkerCount); Native = ($null -ne (getNativeCore)); Results = $probeResults.ToArray() }
    [System.IO.File]::WriteAllText($ProbeOut, ($doc | ConvertTo-Json -Depth 8 -Compress), (New-Object System.Text.UTF8Encoding($false)))
}
#endregion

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
    $standardFormats = $(if ($Mode -eq "gc") { @("csv") } else { @("xlsx", "csv", "tsv") })
    foreach ($format in $standardFormats) {
        setMonitorPhase $monitor $format
        $path = Join-Path $dir "result.$format"
        $runs = New-Object System.Collections.Generic.List[object]
        $sizeMB = 0
        for ($i = 1; $i -le $Repeat; $i++) {
            $request = newExportRequest $source $path $shown "" $Word $format
            if ($ProbeOut) { $request.Probe = newExportProbe }
            $probeBefore = getProbeSnapshot
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            [void]$service.Export($request)
            waitPerfRequest $service $request "出力"
            $ms = $watch.Elapsed.TotalMilliseconds
            if ($ProbeOut) { addProbeResult (convertProbeResult $request $probeBefore (getProbeSnapshot) "service" $format $i) }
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
    if ($ProbeOut) {
        setMonitorPhase $monitor "調べ"
        invokeProbeExperiments
    }
} finally {
    if ($service) { $service.Close() }
    $samples = stopResourceMonitor $monitor
}
if ($ProbeOut) {
    if ($Mode -eq "full") { invokeProbeGcChildren }
    writeProbeResults
}
$result = [ordered]@{
    Name = $Name; Word = $Word; Regex = $Regex; Repeat = $Repeat; Limit = $Limit
    SearchMs = [Math]::Round($searchMs, 1); Shown = $items.Count; Truncated = [bool]$source.Truncated; HitTotal = [int]$source.HitTotal; CountTimeout = [bool]$source.CountTimeout
    Formats = $formats.ToArray(); Samples = $samples
    PeakWorkingSetMB = [Math]::Round([System.Diagnostics.Process]::GetCurrentProcess().PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
