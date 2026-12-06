# 前と後の 2 つの ref の検索の時間を、同じ機械で交互に測って比べる（perf.yml の入力 base_ref・rounds・scattered。手元でも使える）。
# 測るのは tools\measure_perf.ps1 で、ref ごと・データごとに起動する（このスクリプトは tebunko の lib を読まない。結果の result.json を読むだけ）。
#
#   .\tools\perf\measure_compare.ps1 -BaseTool <前の tebunko> -TargetTool <後の tebunko> -PerfdataIndex <TSV> -PerfdataWords <words.tsv>
#       [-ScatteredIndex <TSV> -ScatteredWords <語の表>] -Rounds 5 -Count 20 -Work <作業フォルダ> -Out <結果のフォルダ>
#   -BaseTool・-BaseRef     … 前の tebunko のフォルダと、見出しに出す ref の名前。省くと後だけを測る（比は出さない）
#   -TargetTool・-TargetRef … 後の tebunko のフォルダと、見出しに出す ref の名前
#   -PerfdataIndex・-PerfdataWords   … perfdata の TSV（tebunko-perfdata の new_index.ps1 で作る）と語の表。省くと測らない
#   -ScatteredIndex・-ScatteredWords … 散らばる語の TSV と語の表（tools\perf\new_scattered_data.ps1 で作る）。省くと測らない
#   -Rounds … 前と後を交互に測る組の数。奇数の組は 前 → 後、偶数の組は 後 → 前 の順に測る（順の偏りを打ち消すため、偶数にすると同じ数になる）。-Count … 語ごとに続けて検索する回数（measure_perf.ps1 の -Count）
#   -SettleMaxSeconds … 捨ての起動の後に、ボリュームの読みが落ち着くまで待つ上限の秒（既定 120。0 は待たない。テストで使う）
#   -ColdCache … 子の measure_perf.ps1 に -ColdCache を渡す（語ごとに 1 回目の直前に OS のファイルキャッシュを空にする。CI の実行機の上だけ）。冷えた 1 回目も前と後で比べる
#   -FullExport … 子の measure_perf.ps1 に -FullExport を渡し（perfdata の組 1 からだけ。捨ての起動では測らない）、全件の出力（形式ごと）の時間も前と後で比べる（既定 0 は測らない）。
#                値は、組ごとの中央値を並べた、その中央値。書いた件数が前と後・組で違えば、結果を書いた後に失敗にする
#   -Work  … ref ごと・データごとの置き場 <Work>\<base|target>\<perfdata|scattered> を作る。元の TSV は写して使い、消さない
#   -Out    … 起動ごとの結果を <Out>\compare\<組>\<base|target>\<perfdata|scattered> に、比べた結果を compare.json・compare.md に書く
#   -WordNames … 測る語を、perfdata の語の表の「名前」で絞る（, 区切り。例 "0 件,まれ"。空なら全部。散らばる語は絞らない）。名前は JSON のファイルにして、子の measure_perf.ps1 に渡す
#   -ReusePack … 本文インデックス（pack）を前と後で使い回す。捨ての起動で前が作った pack を、後の置き場に写す（後は TSV から pack を作らず、gram 索引だけを自分の版で作る）。
#                pack の形が前と後で違うと結果が誤るので、流す人が明示して選んだときだけ使う。-BaseTool が要る。使い回したことは compare.json・compare.md に書く。
#                歯止めとして、前と後の scripts\tebunko\index\content_index_format.ps1 の ${indexFormatVersion} が違う（か読めない）ときは止める
#   -MeasureScript … 起動する計測の道具（既定は tools\measure_perf.ps1。テストでは偽の道具を渡す）
#   -RunId・-Scale … 実行の情報（measure_perf.ps1 に渡す）
#   -PerfdataSha … データを作った tebunko-perfdata のコミット（compare.json の PerfdataSha に書き、measure_perf.ps1 にも渡す）
#
# 流れ:
#   1. ref ごと・データごとに、元の TSV の写しを置き場の本文インデックスのフォルダ（測る版の Workspace の IndexDir）の下に作る
#      （置き場の形を perf.yml の今の計測と同じ <W>\<IndexDir>\<データの名前> にし、gram 索引も作られるようにする）
#   1b. 組 1 の前に「捨ての起動」を、前 → 後 の順に 1 回ずつ入れる（インデックス作成もここで行う。値は使わない）
#   2. 組ごとに、前の perfdata → 前の散らばる語 → 後の perfdata → 後の散らばる語 の順に measure_perf.ps1 を起動する（偶数の組は前と後を入れ替える）。
#      捨ての起動が TSV を pack にする（インデックス作成）。組 1 からは pack だけの置き場なので、検索だけを測る
#   3. 語ごと・ref ごとに、組ごとの TotalMs の中央値を並べ、その中央値を「その ref の値」にする。
#      揺れは (最大 − 最小) ÷ 中央値、比は 後 ÷ 前。件数（Hits）は組と ref をまたいで同じかを見る。GC は組ごとの値の中央値
#   子の measure_perf.ps1 が結果を書いた後に失敗にした（冷えていなかった・期待する値から外れた）起動は、比べを続けて compare.json の ChildFailures と compare.md に書き、最後に失敗にする
#   4. 起動ごとの結果（result.json の Run.Cpu）から CPU の型を ref ごとに集め、前と後で違えば、結果を書いた後に失敗にする
#      （同じジョブの中なら同じはず。CPU の型が違う数字どうしは比べない、という決まりを機械で守る）
param (
    [string]$MeasureScript,
    [string]$WordNames = "",
    [switch]$ReusePack,
    [string]$BaseTool,
    [string]$BaseRef = "",
    [Parameter(Mandatory = $true)][string]$TargetTool,
    [string]$TargetRef = "",
    [string]$PerfdataIndex,
    [string]$PerfdataWords,
    [string]$ScatteredIndex,
    [string]$ScatteredWords,
    [int]$Rounds = 5,
    [int]$Count = 20,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$RunId = "",
    [string]$Scale = "",
    [string]$PerfdataSha = "",
    [switch]$ColdCache,
    [int]$FullExport = 0,
    [int]$SettleMaxSeconds = 120
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\cold_cache.ps1".Replace('`', '``')))
# Windows PowerShell 5.1 は -File で起動すると param の既定値の $PSScriptRoot が空になるため、既定の道具はここで決める
if (!$MeasureScript) { $MeasureScript = Join-Path (Split-Path $PSScriptRoot -Parent) "measure_perf.ps1" }
if ($Rounds -lt 1) { throw "-Rounds は 1 以上にしてください。" }
# 前と後を比べるときは、前 → 後 と 後 → 前 を同じ数にするため、組の数は偶数にする
if ($BaseTool -and $Rounds % 2 -ne 0) { throw "-Rounds は、前と後を比べるときは偶数にしてください（前 → 後 と 後 → 前 を同じ数にするため）。判断に使う比べは 4 以上にしてください。" }
if ($ReusePack -and !$BaseTool) { throw "-ReusePack は、前の tebunko（-BaseTool）があるときだけ使えます。" }
if (!$PerfdataIndex -and !$ScatteredIndex) { throw "-PerfdataIndex・-ScatteredIndex の少なくとも 1 つを指定してください。" }
if (($PerfdataIndex -and !$PerfdataWords) -or ($ScatteredIndex -and !$ScatteredWords)) { throw "TSV を指定したデータには、語の表（-PerfdataWords・-ScatteredWords）も指定してください。" }

function resolvePsPath([string]$path) { return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path).TrimEnd("\") }

function getShortSha([string]$tool) {
    # 見出しに出す短いコミット。git が使えなければ空
    $saved = $ErrorActionPreference
    $ErrorActionPreference = "Continue"
    try { $sha = [string](& git -C $tool rev-parse HEAD 2>$null); if ($LASTEXITCODE -or $sha.Length -lt 7) { return "" }; return $sha.Substring(0, 7) } catch { return "" } finally { $ErrorActionPreference = $saved }
}

function getIndexFormatVersion([string]$tool) {
    # 本文インデックスの形の版（scripts\tebunko\index\content_index_format.ps1 の ${indexFormatVersion}）。読めなければ空
    $path = Join-Path $tool "scripts\tebunko\index\content_index_format.ps1"
    if (![System.IO.File]::Exists($path)) { return "" }
    $m = [regex]::Match([System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8), '(?m)^\$\{indexFormatVersion\}\s*=\s*(\d+)\s*$')
    if (!$m.Success) { return "" }
    return $m.Groups[1].Value
}

function assertSamePackFormat([string]$baseTool, [string]$targetTool) {
    # pack を使い回す歯止め: 前と後で本文インデックスの形の版が違う（か読めない）なら止める
    $base = getIndexFormatVersion $baseTool
    $target = getIndexFormatVersion $targetTool
    if (!$base -or !$target -or $base -ne $target) {
        throw "-ReusePack は、前と後で本文インデックスの形の版（indexFormatVersion）が同じときだけ使えます（前: $(if ($base) { $base } else { '読めない' })・後: $(if ($target) { $target } else { '読めない' })）。形を変える比べは reuse_pack を 0 にしてください。"
    }
}

function newSides {
    # 測る ref の並び（前があれば前 → 後）
    $sides = New-Object System.Collections.Generic.List[object]
    if ($BaseTool) {
        $tool = (Resolve-Path -LiteralPath $BaseTool).ProviderPath
        $sides.Add(@{ Key = "base"; Tool = $tool; Ref = $BaseRef; Sha = (getShortSha $tool) })
    }
    $tool = (Resolve-Path -LiteralPath $TargetTool).ProviderPath
    $sides.Add(@{ Key = "target"; Tool = $tool; Ref = $TargetRef; Sha = (getShortSha $tool) })
    return , $sides.ToArray()
}

function newDataSets {
    # 測るデータの並び（perfdata → 散らばる語）
    $data = New-Object System.Collections.Generic.List[object]
    if ($PerfdataIndex) { $data.Add(@{ Key = "perfdata"; Source = (Resolve-Path -LiteralPath $PerfdataIndex).ProviderPath; Words = (Resolve-Path -LiteralPath $PerfdataWords).ProviderPath }) }
    if ($ScatteredIndex) { $data.Add(@{ Key = "scattered"; Source = (Resolve-Path -LiteralPath $ScatteredIndex).ProviderPath; Words = (Resolve-Path -LiteralPath $ScatteredWords).ProviderPath }) }
    return , $data.ToArray()
}

function copyDataSets($sides, $dataSets, [string]$work) {
    # ref ごと・データごとの置き場に TSV を写す。置き場（<Work>\<ref>\<データ>）と、その本文インデックスのフォルダ（Index）を返す
    $places = @{}
    foreach ($side in $sides) {
        foreach ($data in $dataSets) {
            $root = Join-Path $work "$($side.Key)\$($data.Key)"
            if ([System.IO.Directory]::Exists($root)) { [System.IO.Directory]::Delete($root, $true) }
            $index = Join-Path (getToolIndexDir $side.Tool $root) $data.Key
            [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($index))
            # pack を使い回すときは、後の置き場には TSV を写さない（捨ての起動の前に、前が作った pack を写す）
            if (!($ReusePack -and $side.Key -eq "target")) { Copy-Item -LiteralPath $data.Source -Destination $index -Recurse }
            $places["$($side.Key)|$($data.Key)"] = @{ Work = $root; Index = $index }
        }
    }
    return $places
}

function getInfoArgs($info) {
    # 実行の情報の引数。空の値は渡さない（powershell.exe -File は空の引数を落とし、名前だけが残って止まるため）
    $list = New-Object System.Collections.Generic.List[string]
    foreach ($name in @("RunId", "Ref", "Sha", "Scale")) {
        if ($info[$name]) { $list.Add("-$name"); $list.Add([string]$info[$name]) }
    }
    if ($PerfdataSha) { $list.Add("-PerfdataSha"); $list.Add($PerfdataSha.Trim()) }
    return , $list.ToArray()
}

function copyPackToTarget($places, [string]$dataKey) {
    # pack を使い回す: 捨ての起動で前が作った本文インデックス（pack）を、後の置き場に写す
    $from = $places["base|$dataKey"].Index
    $to = $places["target|$dataKey"].Index
    if ([System.IO.Directory]::Exists($to)) { [System.IO.Directory]::Delete($to, $true) }
    Copy-Item -LiteralPath $from -Destination $to -Recurse
    Write-Information "pack を使い回します（${dataKey}: 前が作った本文インデックスを後の置き場に写しました）。" -InformationAction Continue
}

function getRoundSides($sides, [int]$round) {
    # 組の中の順。奇数の組は 前 → 後、偶数の組は 後 → 前（前が無ければ後だけ）
    if ($round % 2 -eq 0) { return , @($sides[($sides.Count - 1)..0]) }
    return , @($sides)
}

function invokeRounds($sides, $dataSets, $places) {
    # 組ごとに、ref ごと・データごとに measure_perf.ps1 を起動し、語ごとの値を集める（キーは「データ|語」、その下に ref ごとの組の並び）。
    # 組 0 は「捨ての起動」: 前 → 後 の順に 1 回ずつ起動し（TSV を pack にするインデックス作成もここで行う）、値は使わない。
    # インデックス作成の直後の起動は、書き出しの後始末や Defender の走査でボリュームの読みが続き、1 組目だけが外れることがあったため。
    # 捨ての起動の後は、作業フォルダのボリュームの読みが落ち着くまで待ってから組 1 を始める（$script:warmupWait）。
    # 捨ての起動で冷えていなかった語があっても、値は使わないので失敗にせず、警告にする（$script:warmupWarnings）
    $records = [ordered]@{}
    for ($r = 0; $r -le $Rounds; $r++) {
        if ($r -eq 1 -and $SettleMaxSeconds -gt 0) { $script:warmupWait = waitVolumeQuiet (getVolumeName $Work) $SettleMaxSeconds }
        foreach ($side in (getRoundSides $sides $(if ($r -eq 0) { 1 } else { $r }))) {
            foreach ($data in $dataSets) {
                $what = $(if ($r -eq 0) { "捨ての起動" } else { "組 $r / $($Rounds)" })
                Write-Information "$($what): $($side.Key) の $($data.Key) を測ります。" -InformationAction Continue
                $place = $places["$($side.Key)|$($data.Key)"]
                $runOut = Join-Path $Out "compare\$r\$($side.Key)\$($data.Key)"
                $label = "$($side.Key) $($data.Key) $(if ($r -eq 0) { 'warm-up' } else { "round $r" }) ($($side.Ref) $($side.Sha))"
                $extra = @()
                if ($data.Key -eq "perfdata" -and $script:wordNamesFile) { $extra += @("-WordNamesFile", $script:wordNamesFile) }
                if ($ReusePack -and $side.Key -eq "target") { $extra += "-PackReused" }
                if ($ColdCache) { $extra += "-ColdCache" }
                if ($FullExport -gt 0 -and $data.Key -eq "perfdata" -and $r -ne 0) { $extra += @("-FullExport", $FullExport) }
                # 大きさとメモリのピークの上限は、後（直した版）の捨ての起動（インデックス作成をした回）だけで合否にする。
                # 前の版は数字を出すだけにする。組 1 からは同じ置き場を測り直すだけなので、同じ理由が組の数だけ並ばないよう判定しない
                if ($side.Key -eq "base" -or $r -ne 0) { $extra += @("-MaxGramRatio", "0", "-MaxIndexPeakMB", "0", "-MaxSearchPeakMB", "0") }
                $runArgs = @("-Tool", $side.Tool, "-Index", $place.Index, "-Work", $place.Work, "-Words", $data.Words, "-Count", $Count, "-Out", $runOut, "-Label", $label) +
                    (getInfoArgs @{ RunId = $RunId; Ref = $side.Ref; Sha = $side.Sha; Scale = $Scale }) + $extra
                # pack を使い回すときは、後の最初（捨ての起動）の直前に、前が作った pack を写す（前と後で、起動の直前の処理をそろえる）
                if ($ReusePack -and $r -eq 0 -and $side.Key -eq "target") { copyPackToTarget $places $data.Key }
                $failed = $false
                try {
                    # 失敗したときは、子（measure_perf.ps1）の出力の全部を、その起動の結果の置き場に残す（artifact に入る）
                    invokeChildScript $MeasureScript $runArgs -failureLog (Join-Path $runOut "child-failure-measure_perf.log")
                } catch {
                    # 子が結果を書いた後に失敗にした（冷えていなかった・期待する値から外れた）ときは、比べを続け、最後に失敗にする。結果が無ければそのまま止める。
                    # 捨ての起動の「冷えていなかった」だけは、値を使わないので警告にする（下）
                    if (![System.IO.File]::Exists((Join-Path $runOut "result.json"))) { throw }
                    $failed = $true
                }
                $result = [System.IO.File]::ReadAllText((Join-Path $runOut "result.json"), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
                $roundName = $(if ($r -eq 0) { "捨ての起動" } else { "組 $r" })
                if ($failed -and $r -eq 0) {
                    # 捨ての起動: 冷えていなかった語は警告、期待する値から外れた語は失敗（どちらも無いのに失敗したときも失敗）
                    $coldProblems = @(getColdProblems @($result.Search))
                    $otherProblems = @(@(@($result.Search) | ForEach-Object { @($_.ExpectationProblems) }) + @(getLimitProblems $result) | Where-Object { $_ })
                    if ($coldProblems.Count -gt 0) { $script:warmupWarnings.Add("捨ての起動の $($side.Key) の $($data.Key) で冷えていなかった語: $($coldProblems -join '、')（値は使わない）") }
                    if ($otherProblems.Count -gt 0) { $script:childFailures.Add("$roundName の $($side.Key) の $($data.Key): $($otherProblems -join '／')") }
                    elseif ($coldProblems.Count -eq 0) { $script:childFailures.Add("$roundName の $($side.Key) の $($data.Key): $(getChildFailureText $result)") }
                } elseif ($failed) { $script:childFailures.Add("$roundName の $($side.Key) の $($data.Key): $(getChildFailureText $result)") }
                if ($r -eq 0) { addWarmupLimits $data.Key $side.Key $result; continue }
                addRoundRecords $records $data.Key $side.Key @($result.Search)
                addFullExportRecords $side.Key $result
                $script:runInfos.Add(@{ Side = $side.Key; Run = $result.Run })
                $script:cpuBySide[$side.Key].Add([string]$result.Run.Cpu)
            }
        }
    }
    return $records
}

function addRoundRecords($records, [string]$data, [string]$side, $search) {
    # 1 回の起動の結果（result.json の Search）から、語ごとの TotalMs の中央値・件数・GC を足す
    foreach ($s in $search) {
        $key = "$data|$($s.Name)"
        if (!$records.Contains($key)) { $records[$key] = @{ Data = $data; Name = [string]$s.Name; base = (New-Object System.Collections.Generic.List[object]); target = (New-Object System.Collections.Generic.List[object]) } }
        $records[$key][$side].Add(@{ Ms = [double]$s.TotalMs.Median; ColdMs = $(if ($s.Cold) { $s.Cold.TotalMs }); ColdListMs = $(if ($s.Cold) { $s.Cold.ListMs }); ColdReadyMs = $(if ($s.Cold) { $s.Cold.ReadyMs }); VolumeBytes = $s.FirstVolumeReadBytes; HitTotal = $s.HitTotal; Truncated = $s.Truncated; Hits = $s.Hits; Gc0 = $s.Gc0; Gc1 = $s.Gc1; Gc2 = $s.Gc2 })
    }
}

function addFullExportRecords([string]$side, $result) {
    # 1 回の起動の結果（result.json の FullExport）から、形式ごとの時間の中央値と書いた件数を足す（全件の出力を測らなかった起動なら何もしない）
    if (!$result.PSObject.Properties["FullExport"] -or $null -eq $result.FullExport -or !$result.FullExport.PSObject.Properties["Formats"]) { return }
    foreach ($f in @($result.FullExport.Formats)) {
        $key = [string]$f.Format
        if (!$script:fullExportRecords.Contains($key)) { $script:fullExportRecords[$key] = @{ base = (New-Object System.Collections.Generic.List[object]); target = (New-Object System.Collections.Generic.List[object]) } }
        $script:fullExportRecords[$key][$side].Add(@{ Ms = $(if ($f.Ms) { [double]$f.Ms.Median }); Written = $f.Written; Failures = $f.Failures })
    }
}

function newFullExportResults($records) {
    # 形式ごとの、全件の出力の比べた結果（compare.json の FullExport）。値は組ごとの中央値を並べた、その中央値。比は 後 ÷ 前
    $formats = New-Object System.Collections.Generic.List[object]
    foreach ($key in $records.Keys) {
        $rec = $records[$key]
        $baseMs = getMedianOf $rec.base "Ms"
        $targetMs = getMedianOf $rec.target "Ms"
        # List[object] を @() に渡すと 5.1 で落ちるので、配列にしてからつなぐ
        $written = @(($rec.base.ToArray() + $rec.target.ToArray()) | ForEach-Object { [string]$_.Written } | Select-Object -Unique)
        $formats.Add([ordered]@{
            Format = $key; BaseMs = $baseMs; TargetMs = $targetMs
            Ratio = $(if ($null -ne $baseMs -and $baseMs -gt 0 -and $null -ne $targetMs) { [Math]::Round($targetMs / $baseMs, 3) })
            BaseRounds = [double[]]@($rec.base | ForEach-Object { $_.Ms } | Where-Object { $null -ne $_ }); TargetRounds = [double[]]@($rec.target | ForEach-Object { $_.Ms } | Where-Object { $null -ne $_ })
            BaseWritten = $(if ($rec.base.Count) { $rec.base[0].Written }); TargetWritten = $(if ($rec.target.Count) { $rec.target[0].Written }); WrittenMatch = ($written.Count -le 1)
        })
    }
    return , $formats.ToArray()
}

function getFullExportCompareProblems($formats) {
    # 全件の出力の書いた件数が、前と後・組をまたいで違えば、その説明の一覧（同じデータを書くので、同じはず）
    foreach ($f in $formats) {
        if (!$f.WrittenMatch) { "全件の出力 $($f.Format): 書いた件数が前と後・組で違う（前 $($f.BaseWritten)・後 $($f.TargetWritten) など）" }
    }
}

function getFullExportLines($formats) {
    # compare.md の「全件の出力」の節（測らなかったときは空）
    if (@($formats).Count -eq 0) { return , @() }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("")
    $lines.Add("### 全件の出力")
    $lines.Add("")
    $lines.Add("組ごとに、検索の後（温まった状態）で全件の出力（表に入らなかった分の照合し直しを含む）を形式ごとに測った（捨ての起動では測らない）。値は、組ごとの中央値を並べた、その中央値。比は 後 ÷ 前。")
    $lines.Add("")
    $lines.Add("| 形式 | 前 | 後 | 比 | 前の組ごと | 後の組ごと | 書いた件数（前／後） |")
    $lines.Add("|---|---|---|---|---|---|---|")
    foreach ($f in $formats) {
        $written = "$(formatPlain $f.BaseWritten)／$(formatPlain $f.TargetWritten)$(if (!$f.WrittenMatch) { '（違う）' })"
        $lines.Add("| $($f.Format) | $(formatMs $f.BaseMs) | $(formatMs $f.TargetMs) | $(formatPlain $f.Ratio) | $(formatRounds $f.BaseRounds) | $(formatRounds $f.TargetRounds) | $written |")
    }
    return , $lines.ToArray()
}

function getMedianOf($rows, [string]$key) {
    $values = [double[]]@($rows | ForEach-Object { $_[$key] } | Where-Object { $null -ne $_ })
    $stats = getStats $values
    if ($null -eq $stats) { return $null }
    return $stats.Median
}

# 外れの起動: 1 回目の検索の間のボリュームの読みが、同じ ref のほかの組の中央値の この倍 を超え、1 MB 以上の起動
$volumeOutlierFactor = 3

function getVolumeOutliers($values) {
    # 組ごとのボリュームの読み（1 回目）から、外れの組の番号（1 から）を返す
    $list = @($values)
    $outliers = New-Object System.Collections.Generic.List[int]
    for ($i = 0; $i -lt $list.Count; $i++) {
        if ($null -eq $list[$i]) { continue }
        $others = [double[]]@(for ($j = 0; $j -lt $list.Count; $j++) { if ($j -ne $i -and $null -ne $list[$j]) { $list[$j] } })
        $stats = getStats $others
        if ($null -eq $stats) { continue }
        if ([double]$list[$i] -ge 1MB -and [double]$list[$i] -gt $volumeOutlierFactor * [Math]::Max($stats.Median, 1)) { $outliers.Add($i + 1) }
    }
    return , $outliers.ToArray()
}

function getSideSummary($rows) {
    # ref 1 つの組の並びから、その ref の値（中央値）・揺れ・件数・GC を返す。組が無ければ $null
    if ($rows.Count -eq 0) { return $null }
    $ms = [double[]]@($rows | ForEach-Object { $_.Ms })
    $stats = getStats $ms
    $spread = $(if ($stats.Median -gt 0) { [Math]::Round(($stats.Max - $stats.Min) / $stats.Median, 3) } else { $null })
    return @{
        Ms = $stats.Median; Spread = $spread; Rounds = $ms; Hits = @($rows | ForEach-Object { $_.Hits })
        HitTotals = @($rows | ForEach-Object { $_.HitTotal }); Truncated = (@($rows | Where-Object { "$($_.Truncated)" -eq "True" }).Count -gt 0)
        VolumeOutliers = (getVolumeOutliers @($rows | ForEach-Object { $_.VolumeBytes }))
        ColdMs = (getMedianOf $rows "ColdMs"); ColdListMs = (getMedianOf $rows "ColdListMs"); ColdReadyMs = (getMedianOf $rows "ColdReadyMs"); ColdRounds = $(if ($ColdCache) { [double[]]@($rows | ForEach-Object { $_.ColdMs } | Where-Object { $null -ne $_ }) })
        Gc = [ordered]@{ Gc0 = (getMedianOf $rows "Gc0"); Gc1 = (getMedianOf $rows "Gc1"); Gc2 = (getMedianOf $rows "Gc2") }
    }
}

function newWordResults($records) {
    # 語ごとの比べた結果（compare.json の Words）
    $words = New-Object System.Collections.Generic.List[object]
    foreach ($rec in $records.Values) {
        $base = getSideSummary $rec.base
        $target = getSideSummary $rec.target
        $allHits = @((@($(if ($base) { $base.Hits })) + @($target.Hits)) | ForEach-Object { [string]$_ } | Select-Object -Unique)
        $words.Add([ordered]@{
            Data = $rec.Data; Name = $rec.Name
            BaseMs = $(if ($base) { $base.Ms }); TargetMs = $target.Ms
            Ratio = $(if ($base -and $base.Ms -gt 0) { [Math]::Round($target.Ms / $base.Ms, 3) })
            BaseSpread = $(if ($base) { $base.Spread }); TargetSpread = $target.Spread
            BaseRounds = $(if ($base) { $base.Rounds }); TargetRounds = $target.Rounds
            BaseHits = $(if ($base) { $base.Hits[0] }); TargetHits = $target.Hits[0]; HitsMatch = ($allHits.Count -eq 1)
            Truncated = ($target.Truncated -or ($base -and $base.Truncated))
            BaseHitTotal = $(if ($base) { $base.HitTotals[0] }); TargetHitTotal = $target.HitTotals[0]
            HitTotalMatch = (@(@($(if ($base) { $base.HitTotals })) + @($target.HitTotals) | Where-Object { $null -ne $_ -and "$_" -ne "" } | ForEach-Object { [string]$_ } | Select-Object -Unique).Count -le 1)
            BaseGc = $(if ($base) { $base.Gc }); TargetGc = $target.Gc
            BaseColdMs = $(if ($base) { $base.ColdMs }); TargetColdMs = $target.ColdMs
            ColdMsRatio = $(if ($base -and $base.ColdMs -gt 0 -and $null -ne $target.ColdMs) { [Math]::Round($target.ColdMs / $base.ColdMs, 3) })
            BaseColdListMs = $(if ($base) { $base.ColdListMs }); TargetColdListMs = $target.ColdListMs
            BaseColdReadyMs = $(if ($base) { $base.ColdReadyMs }); TargetColdReadyMs = $target.ColdReadyMs
            BaseVolumeOutliers = $(if ($base) { $base.VolumeOutliers }); TargetVolumeOutliers = $target.VolumeOutliers
            BaseColdRounds = $(if ($base) { $base.ColdRounds }); TargetColdRounds = $target.ColdRounds
        })
    }
    return , $words.ToArray()
}

function getDefenderConditions($runs) {
    # 起動ごとの結果（result.json の Run）にある Defender の状態を、ref ごとに重ねずに並べる（同じジョブなので、ふつうは 1 つ）
    $bySide = [ordered]@{}
    foreach ($key in @("base", "target")) {
        $mine = @($runs | Where-Object { $_.Side -eq $key })
        if ($mine.Count -eq 0) { continue }
        $bySide[$key] = @(@($mine | ForEach-Object { formatDefenderCondition ([string]$_.Run.DefenderRealtime) $_.Run.DefenderWorkExcluded $_.Run.DefenderLikeDefault }) | Select-Object -Unique)
    }
    return $bySide
}

function getDefenderProblem($bySide) {
    # 前と後で Defender の状態が違えば、その説明を返す（同じなら空）。前が無いときは比べない
    if (!$bySide.Contains("base") -or !$bySide.Contains("target")) { return "" }
    $base = @($bySide["base"] | Sort-Object) -join "・"
    $target = @($bySide["target"] | Sort-Object) -join "・"
    if (@($bySide["base"]).Count -eq 1 -and $base -eq $target) { return "" }
    return "前と後で Defender の状態が違います（前: $base・後: $target）。条件が違う数字どうしは比べません。"
}

function getHitTotalProblems($words) {
    # 上限で打ち切った語の総数（HitTotal）が、前と後・組をまたいで違えば、その説明の一覧（同じデータを数えるので、同じはず）
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($w in $words) {
        if ($w.Truncated -and !$w.HitTotalMatch) { $problems.Add("$($w.Data) の $($w.Name): 上限で打ち切った語の総数（HitTotal）が前と後・組で違う（前 $($w.BaseHitTotal)・後 $($w.TargetHitTotal) など）") }
    }
    return $problems.ToArray()
}

function addWarmupLimits([string]$data, [string]$side, $result) {
    # 捨ての起動（インデックス作成をした回）の、大きさとメモリのピーク（result.json の Limits）を控える。上限の判定が無い版の結果なら控えない
    if (!$result.PSObject.Properties["Limits"] -or $null -eq $result.Limits) { return }
    $script:warmupLimits.Add([ordered]@{ Data = $data; Side = $side; Limits = $result.Limits })
}

function getLimitLines($limitRows) {
    # compare.md の「大きさとメモリのピーク」の節（捨ての起動の値。控えが無ければ空）
    if (@($limitRows).Count -eq 0) { return , @() }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("")
    $lines.Add("### 大きさとメモリのピーク")
    $lines.Add("")
    $lines.Add("捨ての起動（インデックス作成をした回）の値。索引 ÷ 本文は gram 索引の合計 ÷ 本文インデックスの合計。メモリはプロセスのワーキングセットのピーク（検索は語ごとのプロセスのうち最大）。上限の合否は後だけで行い、超えた起動は「失敗した起動」に出る。")
    $lines.Add("")
    $lines.Add("| データ | ref | 本文インデックス | gram 索引 | 索引 ÷ 本文 | インデックス作成のピーク | 検索のピーク |")
    $lines.Add("|---|---|---|---|---|---|---|")
    foreach ($row in $limitRows) {
        $l = $row.Limits
        $lines.Add(("| {0} | {1} | {2} | {3} | {4} | {5} | {6} |" -f $row.Data, $(if ($row.Side -eq "base") { "前" } else { "後" }),
            $(if ($null -ne $l.ContentMB) { "{0:N1} MB" -f [double]$l.ContentMB } else { "–" }), $(if ($null -ne $l.GramMB) { "{0:N1} MB" -f [double]$l.GramMB } else { "–" }),
            $(if ($null -ne $l.GramRatio) { "{0:N3}" -f [double]$l.GramRatio } else { "–" }),
            $(if ($null -ne $l.IndexPeakWorkingSetMB) { "{0:N0} MB" -f [double]$l.IndexPeakWorkingSetMB } else { "–" }),
            $(if ($null -ne $l.SearchPeakWorkingSetMB) { "{0:N0} MB" -f [double]$l.SearchPeakWorkingSetMB } else { "–" })))
    }
    return , $lines.ToArray()
}

function getLimitProblems($result) {
    # 子が上限（大きさ・メモリのピーク）を超えたとして失敗にした理由（result.json の Limits.Problems。上限の判定が無い版の結果なら空）
    # 呼ぶ側は @() で受ける
    if (!$result.PSObject.Properties["Limits"] -or $null -eq $result.Limits) { return }
    @($result.Limits.Problems) | Where-Object { $_ } | ForEach-Object { [string]$_ }
}

function getChildFailureText($result) {
    # 子が結果を書いた後に失敗にした理由を、結果（result.json）から組み立てる（子の出力の文字は崩れうるので使わない）
    $reasons = New-Object System.Collections.Generic.List[string]
    foreach ($s in @($result.Search)) {
        foreach ($p in @($s.ExpectationProblems)) { if ($p) { $reasons.Add([string]$p) } }
        if ($s.Cold -and $s.Cold.Ok -eq $false) { $reasons.Add("検索 $($s.Name): 冷えていなかった（割合 $($s.Cold.ColdRatio)・線 $($s.Cold.MinRatio)）") }
    }
    foreach ($p in @(getLimitProblems $result)) { $reasons.Add($p) }
    if ($reasons.Count -eq 0) { return "measure_perf.ps1 が失敗した（理由は結果に無い）" }
    return ($reasons -join "／")
}

function getCpuTypes($cpuBySide) {
    # ref ごとの CPU の型（重ねずに）
    $types = [ordered]@{}
    foreach ($key in @("base", "target")) {
        if ($cpuBySide.Contains($key) -and $cpuBySide[$key].Count -gt 0) { $types[$key] = @($cpuBySide[$key] | Select-Object -Unique) }
    }
    return $types
}

function getCpuProblem($types) {
    # 前と後で CPU の型が違えば、その説明を返す（同じなら空）。前が無いときは比べない
    if (!$types.Contains("base") -or !$types.Contains("target")) { return "" }
    $base = @($types["base"] | Sort-Object) -join "・"
    $target = @($types["target"] | Sort-Object) -join "・"
    if (@($types["base"]).Count -eq 1 -and $base -eq $target) { return "" }
    return "前と後で CPU の型が違います（前: $base・後: $target）。CPU の型が違う数字どうしは比べません。"
}

function formatWarmupWait($wait) {
    # 捨ての起動の後の待ちの 1 行
    if ($null -eq $wait) { return "- 捨ての起動の後の待ち: 無し" }
    if ($null -eq $wait.Settled) { return ("- 捨ての起動の後、ボリュームの読みの数えが読めなかったので {0:N0} 秒待った" -f $wait.Seconds) }
    if ($wait.Settled) { return ("- 捨ての起動の後、ボリュームの読みが落ち着くまで {0:N0} 秒待った" -f $wait.Seconds) }
    return ("- 捨ての起動の後、上限の {0:N0} 秒待っても、ボリュームの読みが落ち着かなかった" -f $wait.Seconds)
}

function formatMs($value) { if ($null -eq $value) { return "–" }; return ("{0:N0} ms" -f $value) }
function formatPlain($value) { if ($null -eq $value) { return "–" }; return [string]$value }
function formatGc($gc) { if ($null -eq $gc) { return "–" }; return "$(formatPlain $gc.Gc0)/$(formatPlain $gc.Gc1)/$(formatPlain $gc.Gc2)" }
function formatRounds($values, $outliers = @()) {
    # 組ごとの値を ・ で並べる。外れの組（ボリュームの読みがほかの組の中央値の 3 倍超）には「（外れ）」を付ける
    if ($null -eq $values) { return "–" }
    $list = @($values)
    return (@(for ($i = 0; $i -lt $list.Count; $i++) { ("{0:N0}" -f $list[$i]) + $(if (@($outliers) -contains ($i + 1)) { "（外れ）" } else { "" }) }) -join "・")
}

function newCompareMarkdown($sides, $words, $selectedNames, $defender, [string]$defenderProblem, $cpuTypes, [string]$cpuProblem) {
    # compare.md（Summary に足す節）
    $base = @($sides | Where-Object { $_.Key -eq "base" })
    $target = @($sides | Where-Object { $_.Key -eq "target" })[0]
    $md = New-Object System.Collections.Generic.List[string]
    if ($base.Count) {
        $md.Add("## 前と後の比べ（前: $($base[0].Ref) ($($base[0].Sha))・後: $($target.Ref) ($($target.Sha))）")
        $md.Add("")
        $md.Add("同じジョブの中で $Rounds 組、交互に測った（奇数の組は 前 → 後、偶数の組は 後 → 前。データごと・ref ごとに measure_perf.ps1 を起動。1 組の中の検索は $Count 回）。値は、組ごとの「数え終わるまで」（TotalMs）の中央値を $Rounds 個並べた、その中央値。揺れは (最大 − 最小) ÷ 中央値（後の揺れは、後の組に外れ値が混ざっていないかを見る参考）、比は 後 ÷ 前。組 1 の前に、前と後それぞれ「捨ての起動」を 1 回入れ（インデックス作成もここで行う）、その値は使わない。GC 回数は検索の間の 0/1/2 世代の、組ごとの値の中央値。判断に使う比べは rounds 4 以上で流す。")
    } else {
        $md.Add("## 散らばる語の検索（$($target.Ref) ($($target.Sha))）")
        $md.Add("")
        $md.Add("場所ごとに 1 件ずつ散らばる語のデータを、ほかの計測と別の置き場に作って測った（measure_perf.ps1 を、捨ての起動 1 回と $Rounds 回の、合わせて $($Rounds + 1) 回起動。値は捨ての起動を除く $Rounds 回から。1 回の中の検索は $Count 回）。値は「数え終わるまで」（TotalMs）の中央値。GC 回数は検索の間の 0/1/2 世代。")
    }
    $md.Add("")
    $allCpu = @(@($cpuTypes.Values | ForEach-Object { $_ }) | Where-Object { $_ } | Select-Object -Unique)
    if ($allCpu.Count -gt 0) { $md.Add("- CPU: $($allCpu -join '・')") }
    foreach ($cpu in $allCpu) { $note = getGoalCpuNote ([string]$cpu); if ($note) { $md.Add("- **$note**") } }
    if ($cpuProblem) { $md.Add("- **$cpuProblem**") }
    foreach ($p in @(getHitTotalProblems $words)) { $md.Add("- **$p**") }
    foreach ($f in $script:childFailures) { $md.Add("- **失敗した起動: $f**") }
    if ($defender.Count -gt 0) { $md.Add("- Defender のリアルタイム保護: $($defender -join '・')") }
    $md.Add((formatWarmupWait $script:warmupWait))
    foreach ($w in $script:warmupWarnings) { $md.Add("- 警告: $w") }
    if ($defenderProblem) { $md.Add("- **$defenderProblem**") }
    if ($selectedNames.Count -gt 0) { $md.Add("- 測る語を絞った（perfdata）: $($selectedNames -join '・')") }
    if ($ReusePack) { $md.Add("- 本文インデックス（pack）を使い回した: 前が作った pack を後に写し、後は pack を作らず gram 索引だけを作った。pack の形が前と後で違うと結果が誤るので、流す人が明示して選んだ（後のインデックス作成は pack を測っていない）。") }
    $md.Add("")
    $md.Add("| データ | 語 | 前 | 後 | 比 | 前の揺れ | 後の揺れ | 前の組ごと | 後の組ごと | 件数（前／後） | GC（前／後） |")
    $md.Add("|---|---|---|---|---|---|---|---|---|---|---|")
    foreach ($w in $words) {
        $hits = "$(formatPlain $w.BaseHits)／$(formatPlain $w.TargetHits)$(if (!$w.HitsMatch) { '（違う）' })"
        $md.Add("| $($w.Data) | $($w.Name) | $(formatMs $w.BaseMs) | $(formatMs $w.TargetMs) | $(formatPlain $w.Ratio) | $(formatPlain $w.BaseSpread) | $(formatPlain $w.TargetSpread) | $(formatRounds $w.BaseRounds) | $(formatRounds $w.TargetRounds) | $hits | $(formatGc $w.BaseGc)／$(formatGc $w.TargetGc) |")
    }
    foreach ($l in (getLimitLines $script:warmupLimits.ToArray())) { $md.Add($l) }
    foreach ($l in (getFullExportLines $script:fullExportResults)) { $md.Add($l) }
    if ($ColdCache) {
        $md.Add("")
        $md.Add("### 冷えた 1 回目")
        $md.Add("")
        $md.Add("語ごとのプロセスで、司令のスレッドを作る直前に OS のファイルキャッシュを空にした。上の表は温まった 3 回目以降の値。下の表は冷えた 1 回目の「数え終わるまで」（TotalMs）の、組ごとの値とその中央値。「（外れ）」は、1 回目の検索の間のボリュームの読みが、同じ ref のほかの組の中央値の $volumeOutlierFactor 倍を超えた組（値は使うが、読むときに気を付ける）。")
        $md.Add("")
        $md.Add("| データ | 語 | 前 | 後 | 比 | 前の組ごと | 後の組ごと |")
        $md.Add("|---|---|---|---|---|---|---|")
        foreach ($w in $words) {
            $md.Add("| $($w.Data) | $($w.Name) | $(formatMs $w.BaseColdMs) | $(formatMs $w.TargetColdMs) | $(formatPlain $w.ColdMsRatio) | $(formatRounds $w.BaseColdRounds $w.BaseVolumeOutliers) | $(formatRounds $w.TargetColdRounds $w.TargetVolumeOutliers) |")
        }
        $md.Add("")
        $md.Add("冷えた 1 回目の「列挙が終わるまで」（ListMs。要求を送ってから、照合するファイルの一覧がそろうまで）と、司令のスレッドを作り始めてから用意が済むまで（ReadyMs。1 回目の要求は、用意が済むのを待ってから送る。済んだことが分からない版は待たず、–）の、組ごとの値の中央値。")
        $md.Add("")
        $md.Add("| データ | 語 | 列挙が終わるまで（前） | 列挙が終わるまで（後） | 用意が済むまで（前） | 用意が済むまで（後） |")
        $md.Add("|---|---|---|---|---|---|")
        foreach ($w in $words) {
            $md.Add("| $($w.Data) | $($w.Name) | $(formatMs $w.BaseColdListMs) | $(formatMs $w.TargetColdListMs) | $(formatMs $w.BaseColdReadyMs) | $(formatMs $w.TargetColdReadyMs) |")
        }
    }
    return (($md -join "`n") + "`n")
}

$Work = resolvePsPath $Work
$Out = resolvePsPath $Out
[void][System.IO.Directory]::CreateDirectory($Work)
[void][System.IO.Directory]::CreateDirectory($Out)
$sides = newSides
if ($ReusePack) { assertSamePackFormat $sides[0].Tool $sides[-1].Tool }
$dataSets = newDataSets
$script:wordNamesFile = $null
$selectedNames = @(getSelectedWordNames $WordNames)
if ($selectedNames.Count -gt 0) {
    $script:wordNamesFile = Join-Path $Work "word_names.json"
    [System.IO.File]::WriteAllText($script:wordNamesFile, (ConvertTo-Json -InputObject @($selectedNames)), (New-Object System.Text.UTF8Encoding($false)))
}
$places = copyDataSets $sides $dataSets $Work
$script:runInfos = New-Object System.Collections.Generic.List[object]
$script:childFailures = New-Object System.Collections.Generic.List[string]
$script:cpuBySide = @{ base = (New-Object System.Collections.Generic.List[string]); target = (New-Object System.Collections.Generic.List[string]) }
$script:warmupWait = $null
$script:warmupWarnings = New-Object System.Collections.Generic.List[string]
$script:warmupLimits = New-Object System.Collections.Generic.List[object]
$script:fullExportRecords = [ordered]@{}
$records = invokeRounds $sides $dataSets $places
$words = newWordResults $records
$script:fullExportResults = newFullExportResults $script:fullExportRecords
$defenderBySide = getDefenderConditions $script:runInfos.ToArray()
$defender = @(@($defenderBySide.Values | ForEach-Object { $_ }) | Select-Object -Unique)
$defenderProblem = getDefenderProblem $defenderBySide
$cpuTypes = getCpuTypes $script:cpuBySide
$cpuProblem = getCpuProblem $cpuTypes
$compare = [ordered]@{
    Rounds = $Rounds; Count = $Count; RunId = $RunId; Scale = $Scale; Scattered = [bool]$ScatteredIndex
    WordNames = $(if ($selectedNames.Count -gt 0) { $selectedNames } else { $null }); ReusePack = [bool]$ReusePack; Defender = $defender; DefenderBySide = $defenderBySide; DefenderMatch = !$defenderProblem; ColdCache = [bool]$ColdCache; Cpu = $cpuTypes; CpuMatch = !$cpuProblem; ChildFailures = $script:childFailures.ToArray(); WarmupWait = $script:warmupWait; WarmupWarnings = $script:warmupWarnings.ToArray(); WarmupLimits = $script:warmupLimits.ToArray()
    Base = $(if ($BaseTool) { [ordered]@{ Ref = $sides[0].Ref; Sha = $sides[0].Sha } }); Target = [ordered]@{ Ref = $sides[-1].Ref; Sha = $sides[-1].Sha }
    Words = $words
    FullExport = $(if ($script:fullExportResults.Count -gt 0) { , $script:fullExportResults })
}
if ($PerfdataSha) { $compare.PerfdataSha = $PerfdataSha.Trim() }
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "compare.json"), ($compare | ConvertTo-Json -Depth 6), $utf8)
[System.IO.File]::WriteAllText((Join-Path $Out "compare.md"), (newCompareMarkdown $sides $words $selectedNames $defender $defenderProblem $cpuTypes $cpuProblem), $utf8)
Write-Information "前と後の比べを書きました（語 $($words.Count)・組 $Rounds）。" -InformationAction Continue
$failures = @(@($cpuProblem, $defenderProblem) | Where-Object { $_ }) + @(getHitTotalProblems $words) + @(getFullExportCompareProblems $script:fullExportResults) + @($script:childFailures | ForEach-Object { "失敗した起動: $_" })
if ($failures.Count -gt 0) { throw ($failures -join " ") }
