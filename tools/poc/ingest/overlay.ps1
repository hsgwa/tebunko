# PoC: 計測のために写したツール（<Work>\tool\scripts）の indexer_main.ps1 の最後から dot-source して、製品の取り込みの流れの一部を差し替える。
# リポジトリの scripts\ は変えない（measure_ingest_poc.ps1 が写しの末尾に 1 行足す）。司令（indexer.ps1）と取り込みのワーカー（Runspace）の両方で読まれる。
# 何を差し替えるかは、プロセスの環境変数で決める（ワーカーの Runspace も同じプロセスなので同じ値を見る）:
#   POC_INGEST_DLL … PoC の C#（tools\poc\xlsx\*.cs・tools\poc\ingest\PocIngest.cs）をまとめた DLL。読み込むだけ
#   POC_XLSX=1     … .xlsx・.xlsm を Office のレーンに回さず、Office を使わずに読むワーカーで C# の読み手（[PocXlsx.Reader]::Export）で読む。
#                    書く TSV は製品と同じ（シートは prettyTsv と同じ「中身 + CRLF」を BOM 付き UTF-8、図形などは writeUnits）。
#                    読めない形（未対応の部品）は Office が要るとして返す（製品の回し直し。実行機には Excel が無いので失敗に数える）
#   POC_PUBLISH=1  … 司令のまとめ（updateFolderContentIndex）を C#（[PocXlsx.Ingest]::PublishFolder）にする。扱えない形は製品の関数に戻す
#   POC_FIX_STATIC=1 … 司令が結果を受けるたびに呼ぶ [IngestTiming]::GetKind・GetOutcome（PowerShell のクラスの静的メソッド）を、同じ判定の関数に置き換える。
#                    ワーカーの Runspace も同じクラスを読み込むので、司令の [IngestTiming] が後から定義されたワーカーの型に解決され、
#                    静的メソッドの本体がそのワーカーの Runspace で動くのを待つ（ワーカーが .NET の呼び出しや列の待ちにいる間は進まない）疑いを確かめる。PowerShell のままの削減
#   POC_LEAN=1     … 司令が渡す側の手数を減らす（PowerShell のまま）: 並びの先を見る数（${ingestLookAhead}。今 200）を 8 にし、
#                    Office の要らないファイルの渡し先を決める selectIngestWorker を、同じ結果の短い形にする（空きが無いときに並びの先を見て回る手数を減らす）
#   POC_DISPLAY=1  … C# の読み手を「画面の表示」の型にする（[PocXlsx.Format]::Display）
# 司令の分の時間は、completeIngestJob を包んで AppDomain のデータ "pocCommander" に貯める（measure_ingest_poc.ps1 が読む）。

if ($env:POC_INGEST_DLL -and -not ("PocIngest.Clock" -as [type])) {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    [void][System.Reflection.Assembly]::LoadFrom($env:POC_INGEST_DLL)
}
if ($env:POC_DISPLAY -eq "1" -and ("PocXlsx.Format" -as [type])) {
    [PocXlsx.Format]::Display = $true
}

if ($env:POC_XLSX -eq "1") {
    if (!(Get-Command pocOriginalGetIngestApp -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalGetIngestApp} = ${function:getIngestApp} }
    function getIngestApp {
        param ([string]$relPath)
        $ext = [System.IO.Path]::GetExtension($relPath).ToLowerInvariant()
        if ($ext -eq ".xlsx" -or $ext -eq ".xlsm") { return "" }
        return (pocOriginalGetIngestApp $relPath)
    }

    if (!(Get-Command pocOriginalIngestFile -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalIngestFile} = ${function:ingestFile} }
    function ingestFile {
        param ([string]$sourcePath, [hashtable]$timing = $null)
        $ext = [System.IO.Path]::GetExtension($sourcePath).ToLowerInvariant()
        if ($ext -ne ".xlsx" -and $ext -ne ".xlsm") {
            return (pocOriginalIngestFile $sourcePath -timing $timing)
        }
        try {
            $book = [PocXlsx.Reader]::Export((toLongPath $sourcePath))
        } catch {
            # ZIP でない・Strict などの読めない形は、Office が要るとして返す（製品と同じ回し直し）
            throw (New-Object System.OperationCanceledException ${officeRequiredMessage})
        }
        foreach ($sheet in $book.Sheets) {
            if ($sheet.UnsupportedParts.Count -gt 0) { throw (New-Object System.OperationCanceledException ${officeRequiredMessage}) }
        }
        $count = 0
        foreach ($sheet in $book.Sheets) {
            if ($sheet.Text -eq "") { continue }
            [System.IO.File]::WriteAllText((toLongPath (Join-Path $tmpDir (toIndexFileName $sheet.Name))), $sheet.Text + "`r`n", ${utf8Bom})
            $count++
        }
        if ($book.NeedsObjectReader) {
            $units = New-Object System.Collections.Specialized.OrderedDictionary
            foreach ($unit in [PocXlsx.Objects]::ReadUnits((toLongPath $sourcePath))) { $units[$unit.Place] = [string[]]$unit.Lines.ToArray() }
            $count += writeUnits $units $tmpDir
        }
        return $count
    }
}

if ($env:POC_PUBLISH -eq "1") {
    if (!(Get-Command pocOriginalUpdateFolder -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalUpdateFolder} = ${function:updateFolderContentIndex} }
    function updateFolderContentIndex {
        param ([string]$folder, [string[]]$removeBooks = @())
        try {
            [void][PocXlsx.Ingest]::PublishFolder((toLongPath $folder), [string[]]@($removeBooks))
            $c = [AppDomain]::CurrentDomain.GetData("pocCommander"); if ($null -ne $c) { $c.PublishCSharp++ }
            return @{ Requeued = @(); Dropped = @() }
        } catch {
            if ($_.Exception.GetBaseException() -isnot [System.NotSupportedException]) { throw }
            $c = [AppDomain]::CurrentDomain.GetData("pocCommander"); if ($null -ne $c) { $c.PublishFallback++ }
            return (pocOriginalUpdateFolder $folder $removeBooks)
        }
    }
}

# 司令の 1 件ごとの分（結果を受けて取り込み一覧・ジャーナル・ログ・まとめに反映する completeIngestJob）を測る。
# CPU は司令のスレッドの CPU 時間で、最初の結果を受けた時から最後の結果を受け終えた時まで（渡す側の手数も入る）
if (!(Get-Command pocOriginalCompleteIngestJob -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalCompleteIngestJob} = ${function:completeIngestJob} }
function completeIngestJob {
    param ($run, $received)
    $t = [AppDomain]::CurrentDomain.GetData("pocCommander")
    if ($null -eq $t) {
        $t = @{ Calls = 0; CompleteMs = 0.0; FirstCpuMs = $null; LastCpuMs = 0.0; FirstWallMs = 0.0; LastWallMs = 0.0; Watch = [System.Diagnostics.Stopwatch]::StartNew(); PublishCSharp = 0; PublishFallback = 0; TaskMs = 0.0; TaskCpuMs = 0.0; ClearMs = 0.0 }
        [AppDomain]::CurrentDomain.SetData("pocCommander", $t)
    }
    if ($null -eq $t.FirstCpuMs) {
        $t.FirstCpuMs = [PocIngest.Clock]::ThreadCpuMs()
        $t.FirstWallMs = $t.Watch.Elapsed.TotalMilliseconds
    }
    $start = $t.Watch.Elapsed.TotalMilliseconds
    if ($t.ContainsKey("ReceivedAtMs")) { pocAddPart "receivedToComplete" ($start - $t.ReceivedAtMs) }
    try {
        pocOriginalCompleteIngestJob $run $received
    } finally {
        $t.LastWallMs = $t.Watch.Elapsed.TotalMilliseconds
        $t.LastDoneMs = $t.LastWallMs
        $t.CompleteMs += $t.LastWallMs - $start
        $t.Calls++
        if ($null -ne $received.Result -and $null -ne $received.Result.Timing -and $received.Result.Timing.ContainsKey('TaskMs')) {
            $t.TaskMs += [double]$received.Result.Timing.TaskMs; $t.TaskCpuMs += [double]$received.Result.Timing.TaskCpuMs; $t.ClearMs += [double]$received.Result.Timing.ClearMs
        }
        $t.LastCpuMs = [PocIngest.Clock]::ThreadCpuMs()
    }
}

# ワーカーの 1 件の全体（invokeIngestTask。作業フォルダの片付け・抽出・置き場へ移す・後始末）の壁時計と CPU を、結果の Timing に足す（司令が上の包みで貯める）
if (!(Get-Command pocOriginalInvokeIngestTask -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalInvokeIngestTask} = ${function:invokeIngestTask} }
function invokeIngestTask {
    param ([hashtable]$task, [int]$fileTimeoutMinutes, $channel = $null)
    $script:pocClearMs = 0.0
    $cpu = [PocIngest.Clock]::ThreadCpuMs()
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $result = pocOriginalInvokeIngestTask $task $fileTimeoutMinutes $channel
    if ($null -ne $result -and $null -ne $result.Timing) {
        $result.Timing.TaskMs = $watch.Elapsed.TotalMilliseconds
        $result.Timing.TaskCpuMs = [PocIngest.Clock]::ThreadCpuMs() - $cpu
        $result.Timing.ClearMs = $script:pocClearMs
        $result.Timing.DoneTicks = [System.Diagnostics.Stopwatch]::GetTimestamp()
    }
    return $result
}

# 作業フォルダの片付け（clearTmpDir）の時間
if (!(Get-Command pocOriginalClearTmpDir -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOriginalClearTmpDir} = ${function:clearTmpDir} }
function clearTmpDir {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try { pocOriginalClearTmpDir } finally { $script:pocClearMs += $watch.Elapsed.TotalMilliseconds }
}

# 結果を受けた時: ワーカーが結果を置いてから司令が受け取るまでの待ち（列に残っていた時間）
if (!(Get-Command pocOrig_addReceivedTiming -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOrig_addReceivedTiming} = ${function:addReceivedTiming} }
function addReceivedTiming {
    param ($lastResult, $received)
    if ($null -ne $lastResult -and $null -ne $lastResult.Timing -and $lastResult.Timing.ContainsKey("DoneTicks")) {
        $ms = ([System.Diagnostics.Stopwatch]::GetTimestamp() - [long]$lastResult.Timing.DoneTicks) * 1000.0 / [System.Diagnostics.Stopwatch]::Frequency
        pocAddPart "queueLatency" $ms
    }
    $c = [AppDomain]::CurrentDomain.GetData("pocCommander")
    if ($null -ne $c -and $c.ContainsKey("LastDoneMs")) { pocAddPart "sinceLastComplete" ($c.Watch.Elapsed.TotalMilliseconds - $c.LastDoneMs) }
    $pocWatch = [System.Diagnostics.Stopwatch]::StartNew()
    pocOrig_addReceivedTiming $lastResult $received
    pocAddPart "addReceivedTiming" $pocWatch.Elapsed.TotalMilliseconds
    if ($null -ne $c) { $c.ReceivedAtMs = $c.Watch.Elapsed.TotalMilliseconds }
}

if ($env:POC_FIX_STATIC -eq "1") {
    function pocIngestKind {
        param ([string]$relPath)
        $ext = [System.IO.Path]::GetExtension($relPath).ToLowerInvariant()
        if ($ext -eq "") { return "(なし)" }
        return $ext
    }
    function pocIngestOutcome {
        param ($result)
        if ($result.Ok) { return "Ok" }
        if ($result.Reroute) { return "Reroute" }
        if ($result.Postponed -or $result.Stopped) { return "Postponed" }
        return "Failed"
    }
    function addIngestResultTiming {
        param ($result)
        if ($null -eq $script:ingestTiming -or $null -eq $result) { return }
        $time = $result.Timing
        if ($null -eq $time) { $time = @{ CopyMs = 0.0; ExtractMs = 0.0; PublishMs = 0.0 } }
        $script:ingestTiming.AddFile((pocIngestKind ([string]$result.RelPath)), (pocIngestOutcome $result), [double]$time.CopyMs, [double]$time.ExtractMs, [double]$time.PublishMs)
    }
    function addPostponedTiming {
        param ([string]$relPath)
        if ($null -ne $script:ingestTiming) { $script:ingestTiming.AddPostponed((pocIngestKind $relPath)) }
    }
}

if ($env:POC_LEAN -eq "1") {
    ${ingestLookAhead} = 8
    if (!(Get-Command pocOrig_selectIngestWorkerLean -CommandType Function -ErrorAction SilentlyContinue)) { ${function:pocOrig_selectIngestWorkerLean} = ${function:selectIngestWorker} }
    function selectIngestWorker {
        # Office の要らないファイル（app が空）だけ短い形で決める（Office を持たない空きのワーカーのうち渡してある数の少ないもの、無ければ空きのワーカー。
        # 生きているワーカーが無ければ Abandoned、空きが無ければ Wait）。Office の要るファイルは今の関数のまま
        param ($workers, [string]$app, [int]$capacity)
        if ($app) { return (pocOrig_selectIngestWorkerLean $workers $app $capacity) }
        $bare = -1; $any = -1; $alive = $false
        for ($i = 0; $i -lt $workers.Count; $i++) {
            $w = $workers[$i]
            if ($w.Abandoned) { continue }
            $alive = $true
            $busy = [int]$w.Busy
            if ($busy -ge $capacity) { continue }
            if (@($w.Owns).Count -eq 0) {
                if ($bare -lt 0 -or $busy -lt [int]$workers[$bare].Busy) { $bare = $i }
            }
            if ($any -lt 0 -or $busy -lt [int]$workers[$any].Busy) { $any = $i }
        }
        if (!$alive) { return @{ Kind = "Abandoned"; Index = -1 } }
        $index = if ($bare -ge 0) { $bare } else { $any }
        if ($index -lt 0) { return @{ Kind = "Wait"; Index = -1 } }
        return @{ Kind = "Worker"; Index = $index }
    }
}

# 司令の繰り返しの中の部品ごとの時間（壁時計・回数）を、AppDomain のデータ "pocParts"（名前 → @(ミリ秒, 回数)）に貯める。
# 渡す側（selectIngestWorker・splitIndexRelPath・convertToIngestJournalLine・reportIngestProgress）と、結果を受けた直後の addReceivedTiming。
function pocAddPart {
    param ([string]$name, [double]$ms)
    $parts = [AppDomain]::CurrentDomain.GetData("pocParts")
    if ($null -eq $parts) { return }
    if (!$parts.ContainsKey($name)) { $parts[$name] = @(0.0, 0) }
    $parts[$name] = @(($parts[$name][0] + $ms), ($parts[$name][1] + 1))
}
foreach ($pocName in @("selectIngestWorker", "splitIndexRelPath", "convertToIngestJournalLine", "reportIngestProgress", "postponeAbandonedEntries")) {
    if (!(Get-Command $pocName -CommandType Function -ErrorAction SilentlyContinue)) { continue }
    if (!(Get-Command "pocOrig_$pocName" -CommandType Function -ErrorAction SilentlyContinue)) {
        Set-Item -Path "function:pocOrig_$pocName" -Value (Get-Item -Path "function:$pocName").ScriptBlock
    }
    Set-Item -Path "function:$pocName" -Value ([scriptblock]::Create("`$pocWatch = [System.Diagnostics.Stopwatch]::StartNew(); try { pocOrig_$pocName @args } finally { pocAddPart '$pocName' `$pocWatch.Elapsed.TotalMilliseconds }"))
}
