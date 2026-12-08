# 冷えた 1 回目の検索の時間の内訳を測る（perf.yml の入力 cold_parts が 1 のとき）。測るだけで、製品のコードは変えない。
# 画面の検索（検索の司令のスレッド）と同じ関数を、このプロセスのスレッドで順に呼び、区切りごとの時間を測る。
# 司令のスレッドを作ったときの用意（照合のプールを作り、本文を読まない空の検索を通す。invokeSearchPrewarm）を済ませてから、OS のファイルキャッシュを空にして測る。
#
# 語と測り方（Variant）ごとに、新しいプロセスで測る（このファイルを子として起動する）。測り方:
#   asis   … 画面と同じ（照合のプールあり）。冷えた 1 回目・温まった 2 回目と 3 回目・キャッシュをもう一度空にした 4 回目（プロセスは温まっていて、ファイルだけ冷えている）
#   pool   … 照合のプールの全部のスレッドで、照合の関数を 1 回動かしてから（ファイルは読まない）、キャッシュを空にして 1 回目を測る。asis の 1 回目との差が、プールの初めての分
#   serial … 照合のプールを使わず、このスレッドで本文インデックスのファイルを 1 つずつ照合する。列挙・索引の絞り込み・ファイルごとの「開くだけ」と照合の時間を分ける
#
# 使い方（親。perf.yml から）:
#   .\tools\perf\measure_cold_parts.ps1 -Tool target -Index <W>\store\content\perfdata -Words perfdata\words.tsv -WordNames "0 件,まれ,散らばる組" -Out <結果のフォルダ>
#   結果のフォルダに cold_parts.json（全部の数字）と cold_parts.md（表）を書く
# 子（親が起動する）: -WordFile <語の JSON（Name・Word・Regex）> -Variant <asis|pool|serial> -Out <JSON>
# OS のファイルキャッシュを空にするのは CI の実行機の上だけ（tools\perf\cold_cache.ps1）。手元で形だけ確かめるときは -NoClear（冷えていない数字になる）
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$Words = "",
    [string]$WordNames = "",
    [int]$Rounds = 2,
    [string]$WordFile = "",
    [ValidateSet("", "asis", "pool", "serial")][string]$Variant = "",
    [int]$Limit = 10000,
    [switch]$NoClear
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\isolation\isolation_common.ps1".Replace('`', '``')))
# 書き込み先が利用者の既定のワークスペースの中なら、書く前に止める
assertToolPathsNotRealWorkspace @{ Out = $Out }
# 動かす間は、使い捨ての既定のワークスペースに差し替える（子のプロセスにも引き継がれる）。終わったら元に戻し、既定のワークスペースの前後を比べる
$workspaceGuard = startWorkspaceGuard -Prefix "tebunko-tool-ws"
try {
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\cold_cache.ps1".Replace('`', '``')))
if (!$NoClear -and !(isCiRunner)) { throw "OS のファイルキャッシュを空にするのは、GitHub のホストのランナーの上だけです。手元では -NoClear を付けてください。" }
$utf8 = New-Object System.Text.UTF8Encoding($false)

function roundMs($value) { if ($null -eq $value) { return $null }; return [Math]::Round([double]$value, 1) }

function getMedian([double[]]$values) {
    if ($values.Count -eq 0) { return $null }
    $sorted = @($values | Sort-Object)
    $mid = [int][Math]::Floor($sorted.Count / 2)
    if ($sorted.Count % 2 -eq 1) { return $sorted[$mid] }
    return ($sorted[$mid - 1] + $sorted[$mid]) / 2
}

if ($WordFile) {
    # ---- 子: 1 つの語を 1 つの測り方で測る ----
    $lib = resolveTebunkoLib $Tool
    . ([WildcardPattern]::Escape($lib.Replace('`', '``')))
    $spec = [System.IO.File]::ReadAllText($WordFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    $word = [string]$spec.Word
    $simple = ![bool]$spec.Regex
    $gramWork = getPerfGramWorkDir $Index
    if (!$gramWork) { throw "-Index がワークスペースの本文インデックスの置き場の直下のフォルダではありません（gram 索引を探せません）。" }
    $own = [Workspace]::new($gramWork)
    $folders = @(@{ Root = $own.IndexDir; RelPath = [System.IO.Path]::GetFileName($Index.TrimEnd("\", "/")); Recurse = $true })
    # 読んだ量の数え（WMI）の 1 回目と、キャッシュを空にする型のコンパイルは遅いので、先に済ませる
    $volume = getVolumeName $Index
    [void](getReadCounters $volume)
    if (!$NoClear) { initFileCacheClearer }

    # 画面の司令のスレッドと同じ用意（照合のプール・区画の入れ物・読んだ内容の入れ物・空の検索）
    $native = getNativeCore
    $nativeReason = [string](getNativeCoreStatus).Reason
    $cache = newTsvTextCache
    $segmentCache = newGramSegmentCache
    $workers = getWorkerCount
    $pool = $null
    if ($Variant -ne "serial" -and $workers -gt 1) { $pool = newContentIndexWorkerPool $workers }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $prewarmOk = invokeSearchPrewarm $own $pool $segmentCache $null
    $prewarmMs = $watch.Elapsed.TotalMilliseconds
    if (!$prewarmOk) { throw "用意の空の検索が、最後まで通りませんでした。" }

    $poolWarmMs = $null
    if ($Variant -eq "pool" -and $null -ne $pool) {
        # プールの全部のスレッドで、照合の関数を 1 回動かす（ファイルは読まない）。同じスレッドに続けて入らないよう、各仕事は少し待ってから終わる
        $warmScript = 'param ($native, $sleepMs)' + "`r`n" +
            '[void](searchContentIndexFiles ([hashtable[]]@()) 0 0 ([regex]"a") -1 ([regex]"a") "lines" $null $null $null $null $null $null 0 64 $native)' + "`r`n" +
            '[System.Threading.Thread]::Sleep($sleepMs)'
        $watch.Restart()
        $jobs = @(for ($k = 0; $k -lt $pool.Size; $k++) { $pool.Submit($warmScript, @($native, 300)) })
        foreach ($job in $jobs) { [void]$pool.Receive($job) }
        $poolWarmMs = $watch.Elapsed.TotalMilliseconds
    }
    if ($Variant -eq "serial") {
        # 照合の関数を、このスレッドで 1 回動かしておく（ファイルは読まない。PowerShell の関数の初めての分を、1 つ目のファイルに入れない）
        [void](searchContentIndexFiles ([hashtable[]]@()) 0 0 ([regex]"a") -1 ([regex]"a") "lines" $null $null $null $null $null $null 0 64 $native)
    }

    function invokeGramPart {
        # 画面の検索と同じく、gram 索引で絞る（使えなければ列挙した全部）。@{ Index; Ms }
        $partWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $enumerated = @{ Index = $null }
        $found = getGramContentIndexFiles $word $simple $folders -indexRoot $own.IndexDir -gramRoot $own.GramDir -segmentCache $segmentCache -enumerated $enumerated
        if ($null -eq $found) { $found = $enumerated.Index }
        if ($null -eq $found) { $found = getContentIndexFiles $folders }
        return @{ Index = $found; Ms = $partWatch.Elapsed.TotalMilliseconds }
    }

    function getGramInfo($found) {
        # 値が無いときは $null にする（$() の中で何も出さないと空の配列になり、JSON に {} と書かれる）
        $gram = $found.Gram
        $ranged = $null; $records = $null
        if ($gram) { $ranged = $gram.Ranged; $records = $gram.Records }
        return @{ Files = @($found.ContentIndexFiles).Count; Ranged = $ranged; Records = $records }
    }

    function measureWhole([string]$label) {
        # 画面と同じ流れの検索 1 回（絞り込み → searchContentIndex）
        $before = getReadCounters $volume
        $gramPart = invokeGramPart
        $matchWatch = [System.Diagnostics.Stopwatch]::StartNew()
        $result = searchContentIndex $word $gramPart.Index.ContentIndexFiles $simple $Limit -cache $cache -pool $pool
        $matchMs = $matchWatch.Elapsed.TotalMilliseconds
        [void](trimTsvTextCache $cache)
        $io = getColdRatio $before (getReadCounters $volume)
        $info = getGramInfo $gramPart.Index
        return [ordered]@{ Label = $label; GramMs = (roundMs $gramPart.Ms); MatchMs = (roundMs $matchMs); TotalMs = (roundMs ($gramPart.Ms + $matchMs))
            Files = $info.Files; Ranged = $info.Ranged; Records = $info.Records; Hits = $result.Hits.Count; HitTotal = $result.HitTotal
            VolumeReadBytes = $io.VolumeReadBytes; ProcessReadBytes = $io.ProcessReadBytes }
    }

    function measureSerial {
        # 列挙・絞り込み・ファイルごとの「開くだけ」と照合を分けて測る（プールなし。このスレッドで 1 つずつ）
        $before = getReadCounters $volume
        $enumWatch = [System.Diagnostics.Stopwatch]::StartNew()
        [void](getContentIndexFiles $folders)
        $enumMs = $enumWatch.Elapsed.TotalMilliseconds
        $gramPart = invokeGramPart
        $files = $gramPart.Index.ContentIndexFiles
        $search = newSearchRegex $word $simple $false
        $excludePlace = newPlaceExclude $true $true
        $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $perFile = New-Object System.Collections.Generic.List[object]
        $hits = 0
        $fileWatch = New-Object System.Diagnostics.Stopwatch
        for ($i = 0; $i -lt $files.Count; $i++) {
            $file = $files[$i]
            $fileWatch.Restart()
            # 開いて閉じるだけ（読まない。Defender の開いたときの検査などの分）
            $stream = [System.IO.FileStream]::new($file.Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
            $stream.Dispose()
            $openMs = $fileWatch.Elapsed.TotalMilliseconds
            $fileWatch.Restart()
            $found = searchContentIndexFiles $files $i 1 $search.Regex ($Limit - $hits) $search.TextRegex $search.ScanMode $cache $null $null $excludePlace $null $null 0 64 $native
            $matchMs = $fileWatch.Elapsed.TotalMilliseconds
            $hits += $found.Hits.Count
            $perFile.Add([ordered]@{ N = $i + 1; SizeBytes = [long]$file.Size; Ranged = ($null -ne $file.Range); OpenMs = (roundMs $openMs); MatchMs = (roundMs $matchMs); Hits = $found.Hits.Count })
        }
        $io = getColdRatio $before (getReadCounters $volume)
        $info = getGramInfo $gramPart.Index
        $rows = $perFile.ToArray()
        $openSum = 0.0; $matchSum = 0.0
        foreach ($row in $rows) { $openSum += $row.OpenMs; $matchSum += $row.MatchMs }
        $firstMatchMs = $null
        if ($rows.Count -gt 0) { $firstMatchMs = $rows[0].MatchMs }
        return [ordered]@{ Label = "serial"; EnumMs = (roundMs $enumMs); GramMs = (roundMs $gramPart.Ms); OpenMs = (roundMs $openSum); MatchMs = (roundMs $matchSum)
            FirstMatchMs = $firstMatchMs; TotalMs = (roundMs ($enumMs + $gramPart.Ms + $openSum + $matchSum))
            Files = $info.Files; Ranged = $info.Ranged; Records = $info.Records; Hits = $hits
            VolumeReadBytes = $io.VolumeReadBytes; ProcessReadBytes = $io.ProcessReadBytes; PerFile = $rows }
    }

    $clearSeconds = New-Object System.Collections.Generic.List[double]
    if (!$NoClear) { $clearSeconds.Add((clearFileCache)) }
    $rowsOut = New-Object System.Collections.Generic.List[object]
    if ($Variant -eq "serial") {
        $rowsOut.Add((measureSerial))
    } else {
        $rowsOut.Add((measureWhole "cold"))
        if ($Variant -eq "asis") {
            $rowsOut.Add((measureWhole "warm2"))
            $rowsOut.Add((measureWhole "warm3"))
            # プロセスは温まったまま、ファイルだけ冷やす（キャッシュをもう一度空にする）
            if (!$NoClear) { $clearSeconds.Add((clearFileCache)) }
            $rowsOut.Add((measureWhole "recold"))
        }
    }
    if ($pool) { $pool.Close() }
    $result = [ordered]@{
        Name = [string]$spec.Name; Variant = $Variant; Native = $nativeReason; Workers = $workers; Cleared = !$NoClear; ClearSeconds = $clearSeconds.ToArray()
        PrewarmMs = (roundMs $prewarmMs); PoolWarmMs = (roundMs $poolWarmMs); Rows = $rowsOut.ToArray()
    }
    [System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), $utf8)
} else {
    # ---- 親: 語と測り方ごとに子を起動し、表にまとめる ----
    if (!$Words) { throw "-Words（words.tsv）か -WordFile を指定してください。" }
    [void][System.IO.Directory]::CreateDirectory($Out)
    $raw = Join-Path $Out "cold_parts"
    [void][System.IO.Directory]::CreateDirectory($raw)
    $selected = @(getSelectedWordNames $WordNames)
    $specs = New-Object System.Collections.Generic.List[object]
    foreach ($line in @([System.IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Words).ProviderPath, [System.Text.Encoding]::UTF8) | Select-Object -Skip 1)) {
        $f = $line.Split("`t")
        if ($f.Count -lt 3 -or $f[1] -eq "") { continue }
        if ($selected.Count -gt 0 -and $selected -notcontains $f[0]) { continue }
        $specs.Add([pscustomobject]@{ Name = $f[0]; Word = $f[1]; Regex = ($f[2] -eq "true") })
    }
    if ($specs.Count -eq 0) { throw "測る語がありません（-WordNames: $WordNames）。" }
    # インデックス作成などの読みが、測る読みに混ざらないよう、置き場のボリュームの読みが落ち着くまで待つ
    [void](waitVolumeQuiet (getVolumeName $Index))
    $variants = @("asis", "pool", "serial")
    $results = New-Object System.Collections.Generic.List[object]
    for ($w = 0; $w -lt $specs.Count; $w++) {
        $wordJson = Join-Path $raw "word-$w.json"
        [System.IO.File]::WriteAllText($wordJson, ($specs[$w] | ConvertTo-Json), $utf8)
        for ($round = 1; $round -le $Rounds; $round++) {
            # 奇数の組は asis → pool → serial、偶数の組は逆の順
            $order = if ($round % 2 -eq 1) { $variants } else { @($variants[2], $variants[1], $variants[0]) }
            foreach ($v in $order) {
                Write-Information "冷えた 1 回目の内訳を測ります（$($specs[$w].Name)・$v・組 $round）。" -InformationAction Continue
                $childJson = Join-Path $raw "w$w-$v-$round.json"
                $childArgs = @("-Tool", $Tool, "-Index", $Index, "-WordFile", $wordJson, "-Variant", $v, "-Limit", $Limit, "-Out", $childJson)
                if ($NoClear) { $childArgs += "-NoClear" }
                invokeChildScript $PSCommandPath $childArgs -failureLog (Join-Path $Out "child-failure-cold-parts.log")
                $child = [System.IO.File]::ReadAllText($childJson, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
                $child | Add-Member -NotePropertyName Round -NotePropertyValue $round
                $results.Add($child)
            }
        }
    }
    [System.IO.File]::WriteAllText((Join-Path $Out "cold_parts.json"), (@{ Rounds = $Rounds; Results = $results.ToArray() } | ConvertTo-Json -Depth 8), $utf8)

    # 表（語ごと。値は組の中央値）
    function medianOf($items, [scriptblock]$pick) {
        $values = [double[]]@($items | ForEach-Object { & $pick $_ } | Where-Object { $_ -is [System.ValueType] })
        $m = getMedian $values
        if ($null -eq $m) { return "–" }
        return ([Math]::Round($m)).ToString("N0", [System.Globalization.CultureInfo]::InvariantCulture)
    }
    function rowOf($items, [string]$label) { return @($items | ForEach-Object { @($_.Rows | Where-Object { $_.Label -eq $label })[0] } | Where-Object { $null -ne $_ }) }
    $md = New-Object System.Collections.Generic.List[string]
    $md.Add("## 冷えた 1 回目の内訳（照合の初めての分・ファイルの冷えの分）")
    $md.Add("")
    $md.Add("司令のスレッドの用意（照合のプール・空の検索）を済ませてから OS のファイルキャッシュを空にし、画面の検索と同じ関数をこのプロセスで呼んで測った。値は $Rounds 組の中央値（ms）。「絞り込み」は列挙と gram 索引の絞り込み（画面の ListMs に当たる）。")
    $md.Add("")
    $md.Add("- asis: 画面と同じ（プールあり）。冷えた 1 回目・温まった 3 回目・キャッシュをもう一度空にした 4 回目（プロセスは温まり、ファイルだけ冷えている）")
    $md.Add("- pool: プールの全部のスレッドで照合の関数を 1 回動かしてから（ファイルは読まない）、冷えた 1 回目")
    $md.Add("- serial: プールを使わず 1 つずつ。開くだけ＝ファイルを開いて閉じる時間の合計、1 つ目＝1 つ目のファイルの照合")
    $md.Add("")
    $md.Add("| 語 | ファイル | 記録 | asis 冷え 絞り込み | asis 冷え 照合 | asis 冷え 計 | asis 温まった 計 | asis 再冷え 絞り込み | asis 再冷え 照合 | pool 冷え 照合 | serial 列挙 | serial 絞り込み | serial 開くだけ | serial 照合 | serial 1 つ目 |")
    $md.Add("|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|")
    foreach ($spec in $specs) {
        $mine = @($results | Where-Object { $_.Name -eq $spec.Name })
        $asis = @($mine | Where-Object { $_.Variant -eq "asis" })
        $poolRuns = @($mine | Where-Object { $_.Variant -eq "pool" })
        $serial = @(rowOf @($mine | Where-Object { $_.Variant -eq "serial" }) "serial")
        $cold = @(rowOf $asis "cold")
        $warm = @(rowOf $asis "warm3")
        $recold = @(rowOf $asis "recold")
        $poolCold = @(rowOf $poolRuns "cold")
        $first = @($cold)[0]
        $md.Add("| $($spec.Name) | $(if ($first) { $first.Files }) | $(if ($first) { $first.Records }) | $(medianOf $cold { $args[0].GramMs }) | $(medianOf $cold { $args[0].MatchMs }) | $(medianOf $cold { $args[0].TotalMs }) | $(medianOf $warm { $args[0].TotalMs }) | $(medianOf $recold { $args[0].GramMs }) | $(medianOf $recold { $args[0].MatchMs }) | $(medianOf $poolCold { $args[0].MatchMs }) | $(medianOf $serial { $args[0].EnumMs }) | $(medianOf $serial { $args[0].GramMs }) | $(medianOf $serial { $args[0].OpenMs }) | $(medianOf $serial { $args[0].MatchMs }) | $(medianOf $serial { $args[0].FirstMatchMs }) |")
    }
    $md.Add("")
    $native = @($results | ForEach-Object { $_.Native } | Select-Object -Unique) -join ", "
    $md.Add("照合の道: $native。プールのスレッドの数: $(@($results | ForEach-Object { $_.Workers } | Select-Object -Unique) -join ', ')。ファイルごとの時間は cold_parts.json の PerFile。")
    [System.IO.File]::WriteAllText((Join-Path $Out "cold_parts.md"), ($md -join "`r`n") + "`r`n", $utf8)
}
} finally {
    $guardReport = finishWorkspaceGuard $workspaceGuard
}
if ($guardReport.ExitCode -ne 0) {
    throw ($guardReport.Lines -join "`n")
}
