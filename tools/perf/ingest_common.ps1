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
