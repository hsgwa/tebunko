# Office からの取り込みの計測（measure_ingest.ps1・measure_perf.ps1）で使う部品。
# 取り込みの計測が tebunko の受け渡しの口・取り込み一覧から読んだ値を、確かめて数える処理をまとめる（単体でテストする）。

# 受け渡しの口（Progress.Phase）の値（計測の口。tebunko の core\paths.ps1 の ${indexingPhase*} と同じ）
$ingestPhaseNames = @("クロール", "確認", "取り込み", "仕上げ")
$ingestPhaseIngest = "取り込み"
# 取り込み一覧の状態の値（計測の口。tebunko の core\paths.ps1 の ${stateDone}・${stateFailed} と同じ。
# インデクサ側で StatusLedger（indexer\indexer_state.ps1）を通しても、この値は変えない）。
# 取り込み一覧の場所は、測る版の Workspace の StatusFile から取る
$ingestStateDone = "済"
$ingestStateFailed = "失敗"

function getIngestKindCounts {
    # データのフォルダにあるファイルを、種類（拡張子）ごとに数える。@{ xlsx; docx; pptx; doc; ppt; Total }
    param (
        [string]$dataDir
    )

    $counts = [ordered]@{ xlsx = 0; docx = 0; pptx = 0; doc = 0; ppt = 0 }
    $total = 0
    foreach ($f in [System.IO.Directory]::GetFiles($dataDir, "*", "AllDirectories")) {
        $ext = [System.IO.Path]::GetExtension($f).TrimStart(".").ToLowerInvariant()
        if ($counts.Contains($ext)) { $counts[$ext]++; $total++ }
    }
    $counts.Total = $total
    return $counts
}

function getCurrentThreadCpuSeconds {
    # このスレッド（OS のスレッド）の CPU 時間（秒）。見つからなければ $null
    $id = [AppDomain]::GetCurrentThreadId()
    foreach ($thread in [System.Diagnostics.Process]::GetCurrentProcess().Threads) {
        if ($thread.Id -eq $id) { return $thread.TotalProcessorTime.TotalSeconds }
    }
    return $null
}

function getIngestLanes {
    # データにある種類から、使う Office のレーンを決める（Excel・Word・PowerPoint は種類ごとに 1 つ。.docx・.pptx は Office を使わない）
    param (
        $counts
    )

    $lanes = New-Object System.Collections.Generic.List[string]
    if ($counts.xlsx -gt 0) { $lanes.Add("Excel") }
    if ($counts.doc -gt 0) { $lanes.Add("Word") }
    if ($counts.ppt -gt 0) { $lanes.Add("PowerPoint") }
    if ($lanes.Count -eq 0) { return "なし" }
    return ($lanes -join "・")
}

function readIngestStatusCounts {
    # 取り込み一覧（TSV）から、成功（済）と失敗の数を数える。@{ Done; Failed; Other }。
    # 見出しの行（クロール対象フォルダの行の後にある。「相対パス」で始まる最初の行）から「相対パス」「状態」の列を名前で探し、列の数が見出しと同じ行だけを見る
    # （クロール対象フォルダの行は列の数が違うので外れる）。同じ相対パスが何行あっても、最後の行の状態を使う
    param (
        [string]$path
    )

    if (!(Test-Path -LiteralPath $path)) { throw "取り込み一覧がありません（取り込みが動いていません）。" }
    $lines = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) -split "\r?\n"
    $headerIndex = [Array]::FindIndex([string[]]$lines, [Predicate[string]]{ param($l) $l.StartsWith("相対パス`t") })
    if ($headerIndex -lt 0) { throw "取り込み一覧に見出しの行がありません。" }
    $header = $lines[$headerIndex].Split("`t")
    $pathColumn = [Array]::IndexOf($header, "相対パス")
    $stateColumn = [Array]::IndexOf($header, "状態")
    if ($pathColumn -lt 0 -or $stateColumn -lt 0) { throw "取り込み一覧の見出しに「相対パス」「状態」の列がありません。" }
    $states = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($line in @($lines | Select-Object -Skip ($headerIndex + 1))) {
        $f = $line.Split("`t")
        if ($f.Count -ne $header.Count -or $f[$pathColumn] -eq "") { continue }
        $states[$f[$pathColumn]] = $f[$stateColumn]
    }
    $done = 0; $failed = 0; $other = 0
    foreach ($s in $states.Values) {
        if ($s -eq $ingestStateDone) { $done++ } elseif ($s -eq $ingestStateFailed) { $failed++ } else { $other++ }
    }
    return @{ Done = $done; Failed = $failed; Other = $other }
}

function assertIngestCounts {
    # 成功 + 失敗 = データのファイル数でなければ失敗にする（取り込まれなかったファイルを黙って見逃さない）
    param (
        $status,
        [int]$total
    )

    if (($status.Done + $status.Failed) -ne $total) {
        throw ("取り込み一覧の成功 {0} + 失敗 {1} が、データのファイル数 {2} と合いません（未取り込み・その他 {3}）。" -f $status.Done, $status.Failed, $total, $status.Other)
    }
}

function getIngestPhaseSeconds {
    # 記録した段階（@{ Name; StartMs; EndMs } の配列）から、段階ごとの秒を返す（同じ段階が何度かあれば足す）。
    # 取り込みの段階が一度も読めなかったとき、知らない段階の名前があったときは失敗にする
    # （1 ファイルあたりの ms は取り込みの段階の秒から出すので、黙って 0 秒や空の行を出さない）
    param (
        [object[]]$phases
    )

    $seconds = [ordered]@{}
    foreach ($p in @($phases)) {
        if ($ingestPhaseNames -notcontains $p.Name) { throw "知らない段階の名前が受け渡しの口に来ました: $($p.Name)" }
        if ($null -eq $p.EndMs) { throw "段階「$($p.Name)」が閉じていません。" }
        if (!$seconds.Contains($p.Name)) { $seconds[$p.Name] = 0.0 }
        $seconds[$p.Name] += ($p.EndMs - $p.StartMs) / 1000
    }
    # 最初に読めた段階がクロールでなければ、記録の開始が遅れて最初の段階を取りこぼしている（時間が短く出る）
    if (@($phases).Count -gt 0 -and @($phases)[0].Name -ne $ingestPhaseNames[0]) { throw "最初に読めた段階が「$(@($phases)[0].Name)」です（記録の開始が遅れて「$($ingestPhaseNames[0])」を取りこぼした疑いがあります）。" }
    if (!$seconds.Contains($ingestPhaseIngest)) { throw "取り込みの段階が読めませんでした（受け渡しの口の Progress.Phase が変わった疑いがあります）。" }
    return $seconds
}

function getIngestStageTimings {
    # 受け渡しの口（channel）の StageTimings（段階ごとの時間と、種類ごとの時間。@{ Stages; Kinds }）を返す。
    # 口に項目が無い前の版・まだ入っていないときは $null（任意のコミットを測るため、失敗にしない）
    param (
        $channel
    )

    if ($null -eq $channel -or !$channel.ContainsKey("StageTimings") -or $null -eq $channel["StageTimings"]) {
        return $null
    }
    return $channel["StageTimings"]
}

function getOfficeVersions {
    # 入っている Office（Excel・Word・PowerPoint）のビルド番号を返す。取れないときは「不明」
    $versions = [ordered]@{}
    foreach ($app in @(@("Excel", "EXCEL.EXE"), @("Word", "WINWORD.EXE"), @("PowerPoint", "POWERPNT.EXE"))) {
        $version = "不明"
        try {
            $exe = ([string](Get-Item -LiteralPath "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\$($app[1])" -ErrorAction Stop).GetValue("")).Trim('"')
            $found = (Get-Item -LiteralPath $exe -ErrorAction Stop).VersionInfo.FileVersion
            if ($found) { $version = [string]$found }
        } catch { }
        $versions[$app[0]] = $version
    }
    return $versions
}

function newIngestResult {
    # 取り込みを何回か測った結果（measure_ingest.ps1 の JSON を読んだもの）から、result.json の Ingest を作る。
    # 全体・段階ごと・1 ファイルあたりは最小・中央値・平均・最大（getStats）。リソースは、全体の時間が中央値の回のもの
    param (
        [object[]]$runs
    )

    $first = $runs[0]
    $byTime = @($runs | Sort-Object { [double]$_.Seconds })
    $median = $byTime[[int][Math]::Floor(($byTime.Count - 1) / 2)]
    $phases = New-Object System.Collections.Generic.List[object]
    foreach ($name in $ingestPhaseNames) {
        $values = [double[]]@($runs | ForEach-Object { @($_.Phases) | Where-Object { $_.Phase -eq $name } | ForEach-Object { $_.Seconds } })
        if ($values.Count) { $phases.Add([ordered]@{ Phase = $name; Stats = (getStats $values) }) }
    }
    return [ordered]@{
        Files = $first.Files; Total = $first.Total
        Done = ($runs | ForEach-Object { $_.Done } | Measure-Object -Minimum).Minimum
        Failed = ($runs | ForEach-Object { $_.Failed } | Measure-Object -Maximum).Maximum
        Threads = $first.Threads; Lanes = $first.Lanes; Repeat = $runs.Count
        # C# の部品を使ったか（getNativeCoreStatus の理由。最初に値のある回。無い版は空）と、
        # Word・PowerPoint の文書を C# で読んだ件数・読み直しの理由の種類ごとの件数（1 回目の分）
        Native = [string]@($runs | ForEach-Object { $_.PSObject.Properties["Native"] } | Where-Object { $null -ne $_ } | ForEach-Object { $_.Value } | Select-Object -First 1)
        NativeReads = $first.NativeReads
        # Excel のブックを C# で読んだ件数・Excel に回した理由ごとの件数（1 回目の分。無い版は $null）
        NativeXlsxReads = $(if ($null -ne $first.PSObject.Properties["NativeXlsxReads"]) { $first.NativeXlsxReads } else { $null })
        Seconds = (getStats ([double[]]@($runs | ForEach-Object { $_.Seconds })))
        PhaseSeconds = $phases.ToArray()
        PerFileMs = (getStats ([double[]]@($runs | Where-Object { $null -ne $_.PerFileMs } | ForEach-Object { $_.PerFileMs })))
        Resources = $median.Resources
        ResourceRun = ([Array]::IndexOf($runs, $median) + 1)
        PeakWorkingSetMB = ($runs | ForEach-Object { $_.PeakWorkingSetMB } | Measure-Object -Maximum).Maximum
    }
}

function selectBookSampleFolders {
    # 取り込みの標本にするフォルダを選ぶ（フォルダはまるごと取る。まとめの重さは 1 フォルダの冊数で変わるので、
    # フォルダをまたいで薄く取ると、司令の分を軽く見積もるため）。
    #   folders : @{ Name; Count } の配列（Name はデータのフォルダからの相対パス、Count はその中の冊数）。並びは呼び出し側が決める
    #   target  : 標本のおよその冊数。選んだフォルダの冊数の合計が target 以上になる最小のフォルダの数 k を探し、
    #             並びの中から等間隔に k 個（i 番目は floor((i + 0.5) × フォルダの数 ÷ k)）を選ぶ。全部でも足りなければ全部
    # 同じ引数からは同じフォルダを選ぶ。選んだ Name の配列を、並びの順で返す。
    # 等間隔に取るので、並びに周期がある（perfdata では 部署 × 年度 で、名前の順に 年度0〜9 が 10 個ずつ繰り返す）と、
    # 間隔がその周期と重なったとき、同じ年度ばかりを選ぶことがある。perfdata の冊は乱数で部署・年度に配るので、年度による中身の偏りは無い見込み
    param (
        [object[]]$folders,
        [int]$target
    )

    $all = @($folders)
    if ($target -le 0) { throw "標本の冊数は 1 以上にしてください（$target）。" }
    if ($all.Count -eq 0) { throw "標本を選ぶフォルダがありません。" }
    for ($k = 1; $k -le $all.Count; $k++) {
        $picked = New-Object System.Collections.Generic.List[string]
        $sum = 0
        for ($i = 0; $i -lt $k; $i++) {
            $f = $all[[int][Math]::Floor(($i + 0.5) * $all.Count / $k)]
            $picked.Add([string]$f.Name)
            $sum += [int]$f.Count
        }
        if ($sum -ge $target) { return , $picked.ToArray() }
    }
    return , [string[]]@($all | ForEach-Object { [string]$_.Name })
}

# 標本から伸ばすときの 1 件あたりの値（名前・見出し）。newBookSampleEstimate の PerFileMs のキー。
# 後ろの 3 つ（クロール・仕上げのまとめ・gram 索引）は、直線に伸ばしてよいか（件数とともに 1 件あたりの値が増えないか）を見るための値。
# 件数によらない固定の分が乗るので、標本が小さいほど 1 件あたりが大きく出る。揺れ（getBookSampleSpread）は出さない
$bookEstimateMetrics = [ordered]@{
    WallMs        = "全体"
    IngestMs      = "取り込みの段階"
    CpuMs         = "計測のプロセスの CPU"
    WorkerMs      = "ワーカー（抽出・コピー・置き場への移し）"
    FlushMs       = "まとめ（司令）"
    PublishMs     = "置き場への移し（ワーカー）"
    CommanderMs   = "司令（取り込みの段 - 結果待ち）"
    CommanderCpuMs = "司令のスレッドの CPU"
    CrawlMs       = "クロール"
    FinishFlushMs = "仕上げのまとめ"
    GramMs        = "gram 索引"
}
$bookEstimateFixedMetrics = @("CrawlMs", "FinishFlushMs", "GramMs")
# 標本の中身の大きさ（TSV の 1 MB）あたりの値（秒／MB）。newBookSampleEstimate の PerMBSeconds のキー。
# 標本ごとに 1 冊あたりの中身の量が違うので、1 件あたりの値の揺れのうち、どれだけが中身の違いかを見るためのもの
$bookEstimatePerMB = [ordered]@{
    WallSeconds = "全体"
    CpuSeconds  = "CPU"
}

function newBookSampleEstimate {
    # 標本 1 つの取り込み（measure_ingest.ps1 の JSON を読んだもの）から、1 件あたりの値（ms）と、全体の件数に伸ばした時間を出す。
    #   sample     : new_book_sample.ps1 の sample.json（Books・Folders・TsvBytes）
    #   run        : measure_ingest.ps1 の JSON（Total・Done・Failed・Seconds・IngestSeconds・Stages・Kinds・Resources・PeakWorkingSetMB）
    #   population : 伸ばす先の件数（例 54,000）
    # 取り込んだファイルの数が標本の冊数と違うとき・失敗したファイルがあるときは止める（失敗を含む時間を伸ばさない）。
    # 1 件あたりの値（PerFileMs。どれも ÷ 取り込んだファイルの数）:
    #   WallMs   … 全体の時間（起動口を呼んでから戻るまで）
    #   IngestMs … 取り込みの段階（受け渡しの口の Progress.Phase）の時間
    #   CpuMs    … 計測のプロセスの CPU 時間（段階ごとの合計。ワーカー・司令・GC を含むコア秒）
    #   WorkerMs … ワーカーの抽出・コピー・置き場への移しの合計（StageTimings の Kinds。スレッドの数だけ並ぶ）
    #   FlushMs  … まとめ（StageTimings の StartupFlush・IngestFlush・FinishFlush。司令の 1 本の線に乗る）
    #   PublishMs … ワーカーの置き場への移し（StageTimings の Kinds の PublishSeconds。WorkerMs の内訳）
    #   CommanderMs … 取り込みの段のうち、司令が結果を待たずに動いた時間（StageTimings の Ingest - IngestWait。司令は 1 本なので、1 件あたりの直列の線と比べる）。IngestWait の無い版では $null
    #   CommanderCpuMs … 司令のスレッド（起動口を呼んだスレッド）の CPU 時間（measure_ingest.ps1 の CommanderCpuSeconds。無い版は $null）。
    #                    G3 の司令の線（1 件約 55 ms）と比べる。起動・クロール・仕上げの分も入る
    #   CrawlMs・FinishFlushMs・GramMs … StageTimings の Crawl・FinishFlush・Gram
    # StageTimings の無い版では、StageTimings から出す値を $null にする。
    # 中身の 1 MB あたり（PerMBSeconds。÷ 標本の TSV のバイト数（MB））: WallSeconds・CpuSeconds。sample.json に TsvBytes が無ければ $null。
    # 全体に伸ばした時間（EstimateHours）は WallMs × population
    param (
        $sample,
        $run,
        [int]$population
    )

    $files = [int]$run.Total
    if ($files -le 0) { throw "取り込んだファイルがありません。" }
    if ($files -ne [int]$sample.Books) { throw "取り込んだファイルが $files 件で、標本の冊数 $($sample.Books) と合いません。" }
    if ([int]$run.Failed -ne 0 -or [int]$run.Done -ne $files) { throw "取り込みに失敗したファイルがあります（成功 $($run.Done)・失敗 $($run.Failed)）。" }
    $perFile = [ordered]@{}
    foreach ($name in $bookEstimateMetrics.Keys) { $perFile[$name] = $null }
    $perFile.WallMs = [double]$run.Seconds * 1000 / $files
    $perFile.IngestMs = [double]$run.IngestSeconds * 1000 / $files
    $cpu = 0.0
    foreach ($r in @($run.Resources)) { if ($null -ne $r.CpuSeconds) { $cpu += [double]$r.CpuSeconds } }
    $perFile.CpuMs = $cpu * 1000 / $files
    $commander = $run.PSObject.Properties["CommanderCpuSeconds"]
    if ($null -ne $commander -and $null -ne $commander.Value) { $perFile.CommanderCpuMs = [double]$commander.Value * 1000 / $files }
    if ($null -ne $run.Kinds -and $null -ne $run.Stages) {
        $worker = 0.0
        foreach ($k in @($run.Kinds.PSObject.Properties)) {
            $worker += [double]$k.Value.ExtractSeconds + [double]$k.Value.CopySeconds + [double]$k.Value.PublishSeconds
        }
        $perFile.WorkerMs = $worker * 1000 / $files
        $publish = 0.0
        foreach ($k in @($run.Kinds.PSObject.Properties)) { $publish += [double]$k.Value.PublishSeconds }
        $perFile.PublishMs = $publish * 1000 / $files
        $stage = { param($name) $p = $run.Stages.PSObject.Properties[$name]; if ($null -ne $p -and $null -ne $p.Value) { [double]$p.Value } else { 0.0 } }
        $perFile.FlushMs = ((& $stage "StartupFlush") + (& $stage "IngestFlush") + (& $stage "FinishFlush")) * 1000 / $files
        if ($null -ne $run.Stages.PSObject.Properties["IngestWait"]) {
            $perFile.CommanderMs = ((& $stage "Ingest") - (& $stage "IngestWait")) * 1000 / $files
        }
        $perFile.CrawlMs = (& $stage "Crawl") * 1000 / $files
        $perFile.FinishFlushMs = (& $stage "FinishFlush") * 1000 / $files
        $perFile.GramMs = (& $stage "Gram") * 1000 / $files
    }
    $perMB = [ordered]@{}
    foreach ($name in $bookEstimatePerMB.Keys) { $perMB[$name] = $null }
    $tsvProperty = $sample.PSObject.Properties["TsvBytes"]
    $mb = if ($null -ne $tsvProperty -and $null -ne $tsvProperty.Value) { [double]$tsvProperty.Value / 1MB } else { 0.0 }
    if ($mb -gt 0) {
        $perMB.WallSeconds = [double]$run.Seconds / $mb
        $perMB.CpuSeconds = $cpu / $mb
    }
    return [ordered]@{
        Books = [int]$sample.Books; Folders = @($sample.Folders).Count; Files = $files
        Done = [int]$run.Done; Failed = [int]$run.Failed; Seconds = [double]$run.Seconds
        TsvMB = $(if ($mb -gt 0) { $mb } else { $null })
        PerFileMs = $perFile
        PerMBSeconds = $perMB
        PeakWorkingSetMB = $(if ($null -ne $run.PeakWorkingSetMB) { [double]$run.PeakWorkingSetMB } else { $null })
        Population = $population
        Native = $run.Native; NativeReads = $run.NativeReads
        Threads = $(if ($null -ne $run.PSObject.Properties["Threads"] -and $null -ne $run.Threads) { [int]$run.Threads } else { $null })
        EstimateHours = $perFile.WallMs * $population / 1000 / 3600
    }
}

function getBookSampleSpread {
    # 標本の件数ごとの値（newBookSampleEstimate の配列）が、どれだけ揺れるか。値ごとに (最大 - 最小) ÷ 中央値。
    # キーは PerFileMs の名前（固定の分が乗る $bookEstimateFixedMetrics は出さない）・"PerMB.<PerMBSeconds の名前>"・PeakWorkingSetMB。
    # 値の無い標本は除き、2 つ以上そろわない値は $null
    param (
        [object[]]$estimates
    )

    $getters = [ordered]@{}
    foreach ($name in $bookEstimateMetrics.Keys) {
        if ($bookEstimateFixedMetrics -contains $name) { continue }
        $n = $name
        $getters[$name] = { param($e) $e.PerFileMs[$n] }.GetNewClosure()
    }
    foreach ($name in $bookEstimatePerMB.Keys) {
        $n = $name
        $getters["PerMB.$name"] = { param($e) $e.PerMBSeconds[$n] }.GetNewClosure()
    }
    $getters["PeakWorkingSetMB"] = { param($e) $e.PeakWorkingSetMB }
    $spread = [ordered]@{}
    foreach ($key in $getters.Keys) {
        $get = $getters[$key]
        $values = [double[]]@($estimates | ForEach-Object { & $get $_ } | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ })
        if ($values.Count -lt 2) { $spread[$key] = $null; continue }
        $sorted = [double[]]($values | Sort-Object)
        $mid = [int][Math]::Floor($sorted.Count / 2)
        $median = if ($sorted.Count % 2) { $sorted[$mid] } else { ($sorted[$mid - 1] + $sorted[$mid]) / 2 }
        $spread[$key] = if ($median -gt 0) { ($sorted[-1] - $sorted[0]) / $median } else { $null }
    }
    return $spread
}

function formatNativeReads {
    # C# の部品を使ったか（getNativeCoreStatus の理由。無い版は "none"）と、Word・PowerPoint の文書を C# で読んだ件数・
    # PowerShell の読み手で読み直した理由の種類ごとの件数（reads）、Excel のブックを C# で読んだ件数・Excel に回した理由ごとの件数（xlsxReads）を、
    # 1 行の文字列にする。reads・xlsxReads は JSON を読んだもの（PSCustomObject）か辞書（無い版・C# の部品を使わない回は $null か空）
    param (
        $native,
        $reads,
        $xlsxReads = $null
    )

    $text = "C# の部品: $(if ($native) { $native } else { '—' })"
    $pairs = getNativeReadPairs $reads
    if ($pairs.Count -gt 0) {
        $text += "（Word・PowerPoint の文書: $($pairs -join '・')。C# は C# の部品で読んだ件数、ほかは読み直しの理由）"
    }
    $pairs = getNativeReadPairs $xlsxReads
    if ($pairs.Count -gt 0) {
        $text += "（Excel のブック: $($pairs -join '・')。C# は C# の部品で読んだ件数、ほかは Excel に回した理由）"
    }
    return $text
}

function getNativeReadPairs {
    # 件数の表（辞書か、JSON を読んだ PSCustomObject）を「<名前> <件数>」の並びにする
    param (
        $reads
    )

    $pairs = New-Object System.Collections.Generic.List[string]
    if ($reads -is [System.Collections.IDictionary]) {
        foreach ($key in $reads.Keys) { $pairs.Add("$key $($reads[$key])") }
    } elseif ($null -ne $reads) {
        foreach ($p in @($reads.PSObject.Properties)) { $pairs.Add("$($p.Name) $($p.Value)") }
    }
    return , $pairs
}

function formatBookEstimateCondition {
    # 見積もりを測った条件（Defender の有無と、ファイルキャッシュを空にしていないこと）の断り書き。
    # 取り込みの計測は OS のファイルキャッシュを空にしないので、どちらでも「冷えていない」と書く
    param ([bool]$defender)

    if ($defender) {
        return "Defender あり（入力 defender = 1。利用者の PC の既定に近づけた）・冷えていない（取り込みの前に OS のファイルキャッシュを空にしていない）。目標の判定は、実行機の CPU が AMD EPYC 7763 の run の値で行う。"
    }
    return "Defender なし（入力 defender = 0）・冷えていない（取り込みの前に OS のファイルキャッシュを空にしていない）ので、インデックスを一から作る時間の目標の判定の数字ではない。"
}

function formatBookEstimateMarkdown {
    # 標本ごとの 1 件あたりの値・中身の 1 MB あたりの値・全体に伸ばした時間と、標本の件数による揺れを、Summary の節（Markdown）にする。
    # 1 件あたり 10 ms 未満の値は小数 2 桁で出す。defender は perf.yml の入力 defender が 1 だったか（測った条件の断り書きを変える）
    param (
        [object[]]$estimates,
        $spread,
        [bool]$defender = $false
    )

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $population = @($estimates)[0].Population
    $fmt = { param($v, $f) if ($null -eq $v) { "—" } else { [string]::Format($inv, $f, [double]$v) } }
    $ms = { param($v) if ($null -ne $v -and [Math]::Abs([double]$v) -lt 10) { & $fmt $v "{0:N2}" } else { & $fmt $v "{0:N1}" } }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("## 取り込みの標本から全体への見積もり")
    [void]$sb.AppendLine()
    [void]$sb.AppendLine([string]::Format($inv, "標本（フォルダをまるごと取った .docx）の 1 件あたりの値を、{0:N0} 件に伸ばした。1 件あたりの値は取り込んだファイルの数で割った値（ms）、1 MB あたりの値は標本の TSV の大きさ（MB）で割った値（秒）。1 回ずつ測った値で、同じ run の中の標本どうしで比べる。標本ごとに 1 冊あたりの中身の量が違うので、1 件あたりの値の揺れの一部は中身の違い（1 MB あたりの値と見比べる）。クロール・仕上げのまとめ・gram 索引の 1 件あたりの値とワーキングセットのピークは、直線に伸ばしてよいか（件数とともに増えないか）を見るためのもの。クロール・仕上げのまとめ・gram 索引は件数によらない固定の分が乗る（標本が小さいほど 1 件あたりが大きい）ので、揺れは出さない。", $population) + (formatBookEstimateCondition $defender))
    [void]$sb.AppendLine()
    $header = "| 標本の冊数 | フォルダ | 成功 | 失敗 | 全体（秒） | TSV（MB） | " + (($bookEstimateMetrics.Values | ForEach-Object { "$_（ms／件）" }) -join " | ") + " | " + (($bookEstimatePerMB.Values | ForEach-Object { "$_（秒／MB）" }) -join " | ") + " | ワーキングセットのピーク（MB） | $([string]::Format($inv, '{0:N0}', $population)) 件に伸ばした時間 |"
    [void]$sb.AppendLine($header)
    [void]$sb.AppendLine("|" + ("---|" * (8 + $bookEstimateMetrics.Count + $bookEstimatePerMB.Count)))
    foreach ($e in $estimates) {
        $cells = foreach ($name in $bookEstimateMetrics.Keys) { & $ms $e.PerFileMs[$name] }
        $mbCells = foreach ($name in $bookEstimatePerMB.Keys) { & $fmt $e.PerMBSeconds[$name] "{0:N2}" }
        [void]$sb.AppendLine([string]::Format($inv, "| {0:N0} | {1} | {2:N0} | {3:N0} | {4:N1} | {5} | {6} | {7} | {8} | {9:N1} 時間 |", $e.Books, $e.Folders, $e.Done, $e.Failed, $e.Seconds, (& $fmt $e.TsvMB "{0:N1}"), ($cells -join " | "), ($mbCells -join " | "), (& $fmt $e.PeakWorkingSetMB "{0:N1}"), $e.EstimateHours))
    }
    $spreadCells = foreach ($name in $bookEstimateMetrics.Keys) { if ($bookEstimateFixedMetrics -contains $name) { "（出さない）" } else { & $fmt $spread[$name] "{0:P1}" } }
    $spreadMB = foreach ($name in $bookEstimatePerMB.Keys) { & $fmt $spread["PerMB.$name"] "{0:P1}" }
    [void]$sb.AppendLine("| 揺れ（(最大 - 最小) ÷ 中央値） | | | | | | $($spreadCells -join ' | ') | $($spreadMB -join ' | ') | $(& $fmt $spread['PeakWorkingSetMB'] '{0:P1}') | |")
    # どの経路で読んだか（標本ごと。C# の部品の情報の無い版の結果では出さない）
    $withNative = @($estimates | Where-Object { $_.Native })
    if ($withNative.Count -gt 0) {
        [void]$sb.AppendLine()
        foreach ($e in $withNative) {
            $threads = if ($null -ne $e.Threads) { "（読み取りのスレッド $($e.Threads)）" } else { "" }
            [void]$sb.AppendLine([string]::Format($inv, "- {0:N0} 冊{1}: {2}", $e.Books, $threads, (formatNativeReads $e.Native $e.NativeReads)))
        }
    }
    return $sb.ToString()
}

function getMsStats {
    # ms の値の並びの統計（件数・中央値・平均・95 パーセンタイル・最大・合計）。値が無ければ $null
    param (
        [double[]]$values
    )

    if ($null -eq $values -or $values.Count -eq 0) { return $null }
    $sorted = [double[]]($values | Sort-Object)
    $n = $sorted.Count
    $mid = [int][Math]::Floor($n / 2)
    $sum = 0.0
    foreach ($v in $sorted) { $sum += $v }
    return [ordered]@{
        Count = $n
        Median = $(if ($n % 2) { $sorted[$mid] } else { ($sorted[$mid - 1] + $sorted[$mid]) / 2 })
        Mean = $sum / $n
        P95 = $sorted[[int][Math]::Ceiling(0.95 * $n) - 1]
        Max = $sorted[-1]
        Sum = $sum
    }
}

function getXlsxReadOptions {
    # 測る tebunko の readNativeXlsx の引数の名前（parameters）から、取り込みと同じ字の型で読むための引数を決める（tools\perf\measure_xlsx_books.ps1）。
    # 地域の設定の名前（cultureName）を受け取る版は、画面の表示の字の型で読む（字の型を選べる版は -display も付ける）。受け取らない前の版は、
    # 何も足さず、その版の字の型のまま読む。cultureName: 渡す地域の設定の名前
    # 返すもの: @{ Display（画面の表示の字の型で読むか）; Options（readNativeXlsx に足す引数の表） }
    param ([string[]]$parameters, [string]$cultureName)
    $options = @{}
    $display = $parameters -contains "cultureName"
    if ($display) {
        if ($parameters -contains "display") { $options["display"] = $true }
        $options["cultureName"] = $cultureName
    }
    return @{ Display = $display; Options = $options }
}

function getXlsxBookReadSummary {
    # .xlsx の C# の読み手で 1 冊ずつ読んだ結果（tools\perf\measure_xlsx_books.ps1 の 1 冊ごとの行）を、標本 1 つの値にまとめる。
    #   rows: @{ XlsxMs; Done; Reason; NeedsObjectReader; ObjectMs; DocxMs; Cells } の並び。ObjectMs は図形などの読み手で読んだ冊だけ、
    #         DocxMs は同じ中身の .docx を読んだ冊だけ値が入る（ほかは $null）
    # 返すもの: 冊数・C# で読めた冊数・Excel に回す冊数と割合・理由の種類（C# の理由の ":" より前）ごとの冊数・図形などの読み手が要る冊数と割合・
    #   ms の統計（.xlsx の C# の読み・図形などの読み・同じ中身の .docx の C# の読み）・1 冊あたりの合計（.xlsx の読み + 図形などの読み）・
    #   .docx も読んだ冊での .xlsx ÷ .docx の時間の比
    param (
        [object[]]$rows
    )

    $rows = @($rows)
    if ($rows.Count -eq 0) { throw "読んだブックがありません。" }
    $reasons = New-Object 'System.Collections.Generic.SortedDictionary[string,int]' ([System.StringComparer]::Ordinal)
    $done = 0; $objectBooks = 0; $cells = [long]0
    $xlsxSum = 0.0; $pairXlsx = 0.0; $pairDocx = 0.0
    $objectMs = New-Object System.Collections.Generic.List[double]
    $docxMs = New-Object System.Collections.Generic.List[double]
    foreach ($r in $rows) {
        $xlsxSum += [double]$r.XlsxMs
        if ($null -ne $r.ObjectMs) { $objectMs.Add([double]$r.ObjectMs) }
        if ($null -ne $r.DocxMs) { $docxMs.Add([double]$r.DocxMs); $pairXlsx += [double]$r.XlsxMs; $pairDocx += [double]$r.DocxMs }
        if (-not $r.Done) {
            $kind = ([string]$r.Reason -split ":")[0].Trim()
            if ($kind -eq "") { $kind = "（理由なし）" }
            if ($reasons.ContainsKey($kind)) { $reasons[$kind]++ } else { $reasons[$kind] = 1 }
            continue
        }
        $done++
        $cells += [long]$r.Cells
        if ($r.NeedsObjectReader) { $objectBooks++ }
    }
    $books = $rows.Count
    $objectStats = getMsStats $objectMs.ToArray()
    $objectSum = if ($null -ne $objectStats) { $objectStats.Sum } else { 0.0 }
    return [ordered]@{
        Books = $books; Done = $done; Rerouted = $books - $done; RerouteRate = ($books - $done) / $books
        Reasons = $reasons
        ObjectReaderBooks = $objectBooks; ObjectReaderRate = $objectBooks / $books
        Cells = $cells
        XlsxMs = getMsStats ([double[]]@($rows | ForEach-Object { [double]$_.XlsxMs }))
        ObjectMs = $objectStats
        DocxMs = getMsStats $docxMs.ToArray()
        PerBookMs = ($xlsxSum + $objectSum) / $books
        XlsxToDocx = $(if ($pairDocx -gt 0) { $pairXlsx / $pairDocx } else { $null })
    }
}

function formatXlsxBookReadMarkdown {
    # 標本ごとの .xlsx の C# の読み手のまとめ（getXlsxBookReadSummary）を、Summary の節（Markdown）にする。
    # population: 1 冊あたりの合計を伸ばす先の冊数（1 本のスレッドで読む時間。取り込みの全体の時間ではない）
    param (
        [object[]]$summaries,
        [int]$population = 54000
    )

    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $fmt = { param($v, $f) if ($null -eq $v) { "—" } else { [string]::Format($inv, $f, [double]$v) } }
    $stat = { param($s, $name) if ($null -eq $s) { "—" } else { & $fmt $s[$name] "{0:N2}" } }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("## .xlsx の C# の読み手（本物のブックの標本）")
    [void]$sb.AppendLine()
    [void]$sb.AppendLine([string]::Format($inv, "標本の .xlsx を、C# の部品のブックの読み手で 1 冊ずつ、1 本のスレッドで読んだ時間（読み手の時間だけ。コピー・置き場への移し・まとめは入らない。測る前に 1 冊読んで温めた）。Excel に回すブックは、C# の読み手が読めないと返したもの。図形などの読み手が要るブックは、取り込みと同じ図形・コメント・ヘッダー／フッターの読み手でも読み、その時間を 1 冊あたりの合計に足した。同じ中身の .docx を C# の部品で読んだ時間と比べ、.docx の取り込みの計測を .xlsx に置き換える見積もりに使う。最後の列は 1 冊あたりの合計 × {0:N0} 冊（1 本のスレッド）。", $population))
    [void]$sb.AppendLine()
    [void]$sb.AppendLine("| 冊数 | C# で読めた | Excel に回す | 回す理由 | 図形などの読み手が要る | .xlsx の読み 中央値（ms） | 平均（ms） | 95%（ms） | 最大（ms） | 図形などの読み 平均（ms） | 1 冊あたりの合計（ms） | 同じ中身の .docx の読み 平均（ms） | .xlsx ÷ .docx | 1 本で読む時間 |")
    [void]$sb.AppendLine("|---|---|---|---|---|---|---|---|---|---|---|---|---|---|")
    foreach ($s in $summaries) {
        $reasonText = if ($s.Reasons.Count -gt 0) { (@($s.Reasons.Keys | ForEach-Object { "$_ $($s.Reasons[$_])" })) -join "・" } else { "—" }
        [void]$sb.AppendLine([string]::Format($inv, "| {0:N0} | {1:N0} | {2:N0}（{3:P1}） | {4} | {5:N0}（{6:P1}） | {7} | {8} | {9} | {10} | {11} | {12:N2} | {13} | {14} | {15:N2} 時間 |",
            $s.Books, $s.Done, $s.Rerouted, $s.RerouteRate, $reasonText, $s.ObjectReaderBooks, $s.ObjectReaderRate,
            (& $stat $s.XlsxMs "Median"), (& $stat $s.XlsxMs "Mean"), (& $stat $s.XlsxMs "P95"), (& $stat $s.XlsxMs "Max"),
            (& $stat $s.ObjectMs "Mean"), $s.PerBookMs, (& $stat $s.DocxMs "Mean"), (& $fmt $s.XlsxToDocx "{0:N2}"), ($s.PerBookMs * $population / 1000 / 3600)))
    }
    return $sb.ToString()
}
