# 画面のもっさりの場面（tests\gui\sluggish.Tests.ps1。タグ GuiPerf）の結果の JSON を集めて、回ごとの最小〜最大の表（Markdown）を作る。
#
#   .\tools\perf\summarize_gui_perf.ps1 -Dir <JSON を置いたフォルダ（下のフォルダも読む）> [-Out <書き足すファイル>]
#
# gui.yml の gui-perf-summary が、5 本の結果を集めて Summary に書く（docs\design\testing\gui-smoke.md「画面のもっさりの場面」）。
# 場面のテストは、処理の記録（shared\core\trace.ps1 の trace\*.tsv）から内訳を作る getGuiPerfBreakdown を、このファイルから使う。
# 合否は決めない（値を並べるだけ）。gui-perf-summary は ubuntu の pwsh で動かすので、5.1 と 7 の両方で動くように書く。

param (
    [string]$Dir,
    # 表を書き足すファイル（GITHUB_STEP_SUMMARY）。省略すると表を出力する
    [string]$Out
)

# 内訳を Summary に出す操作の種類（場面の Kind）。この順に節を作る
${guiPerfKinds} = @("流し込み", "並べ替え", "すべて開く", "見出しを開く", "出力")

function splitGuiPerfName {
    # 区切りの名前を、括弧の前（Label）・括弧の中（Note。件数など）・コロンの前（Op。どの処理の区切りか）に分ける。
    # 括弧は全角（画面の区切り）と、半角の空白つき（検索の司令の「終わり (done)」）の両方を読む
    param (
        [string]$Name
    )

    $label = $Name
    $note = ""
    $match = [regex]::Match($Name, '^(?<label>.*?)\s*(（(?<note>.*)）| \((?<note>.*)\))$')
    if ($match.Success) {
        $label = $match.Groups["label"].Value
        $note = $match.Groups["note"].Value
    }
    $colon = $label.IndexOf(":")
    $op = if ($colon -ge 0) { $label.Substring(0, $colon) } else { $label }
    return @{ Label = $label; Note = $note; Op = $op }
}

function getGuiPerfWindow {
    # 記録の行（readTraceRows の形）を経過の順に並べ、区切り Start（括弧の前の名前）の Occurrence 回目から、次の同じ区切りの手前までの行を返す。
    # Start が無ければ空
    param (
        [object[]]$Rows,
        [string]$Start,
        [int]$Occurrence = 1
    )

    $index = 0
    $ordered = @($Rows | ForEach-Object { [pscustomobject]@{ Index = $index; Row = $_ }; $index++ } |
        Sort-Object @{ Expression = { [double]$_.Row.ElapsedMs } }, @{ Expression = { $_.Index } } | ForEach-Object { $_.Row })
    $starts = @(for ($i = 0; $i -lt $ordered.Count; $i++) { if ((splitGuiPerfName $ordered[$i].Name).Label -eq $Start) { $i } })
    if ($starts.Count -lt $Occurrence -or $Occurrence -lt 1) {
        return @()
    }
    $first = $starts[$Occurrence - 1]
    $last = if ($starts.Count -gt $Occurrence) { $starts[$Occurrence] - 1 } else { $ordered.Count - 1 }
    return @($ordered[$first..$last])
}

function getGuiPerfBreakdown {
    # 操作 1 回分の内訳。区間は、同じスレッド・同じ区分・同じ処理（Op）の 1 つ前の区切りから、その区切りまで（「始め」で始め直す）。
    # 入れ子の処理（並べ替えの中の rebuildResults など）は、それぞれの処理の区間になり、外の処理の区間にも含まれる。
    # 戻り値は、区切り（区分と括弧の前の名前）ごとの @{ Key; Calls（区間の数）; SumMs; MaxMs; Note（最初の 1 回の括弧の中） } を最初に出た順に並べたもの
    param (
        [object[]]$Rows,
        [string]$Start,
        [int]$Occurrence = 1
    )

    $entries = [ordered]@{}
    $last = @{}
    foreach ($row in @(getGuiPerfWindow $Rows $Start $Occurrence)) {
        $name = splitGuiPerfName $row.Name
        $slot = "$($row.Thread)|$($row.Category)|$($name.Op)"
        $elapsed = [double]$row.ElapsedMs
        if (!$name.Label.EndsWith("始め") -and $last.ContainsKey($slot)) {
            $key = "$($row.Category) $($name.Label)"
            if (!$entries.Contains($key)) {
                $entries[$key] = [ordered]@{ Key = $key; Calls = 0; SumMs = 0.0; MaxMs = 0.0; Note = $name.Note }
            }
            $entry = $entries[$key]
            $length = $elapsed - $last[$slot]
            $entry.Calls++
            $entry.SumMs = [Math]::Round($entry.SumMs + $length, 3)
            $entry.MaxMs = [Math]::Max($entry.MaxMs, [Math]::Round($length, 3))
        }
        $last[$slot] = $elapsed
    }
    return @($entries.Values)
}

function readGuiPerfRecords {
    # フォルダ（下のフォルダも）の *.json を、場面 1 つ分の結果として読む。読めないファイルは注意を出して飛ばす
    param (
        [string]$Dir
    )

    $records = New-Object System.Collections.Generic.List[object]
    if (!(Test-Path -LiteralPath $Dir)) {
        return @()
    }
    foreach ($file in @(Get-ChildItem -LiteralPath $Dir -Filter "*.json" -File -Recurse | Sort-Object FullName)) {
        try {
            $records.Add(([System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8) | ConvertFrom-Json))
        } catch {
            Write-Warning "結果の JSON を読めなかった（飛ばす）: $($file.Name): $($_.Exception.Message)"
        }
    }
    return @($records.ToArray())
}

function formatGuiPerfRange {
    # 値の最小〜最大（同じなら 1 つ）。値が無ければ「–」。Digits は小数点以下の桁
    param (
        [object[]]$Values,
        [int]$Digits = 0
    )

    $numbers = @($Values | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ })
    if ($numbers.Count -eq 0) {
        return "–"
    }
    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $format = "N$Digits"
    $min = ($numbers | Measure-Object -Minimum).Minimum.ToString($format, $culture)
    $max = ($numbers | Measure-Object -Maximum).Maximum.ToString($format, $culture)
    if ($min -eq $max) {
        return $min
    }
    return "$min〜$max"
}

function getGuiPerfSceneGroups {
    # 結果を場面（Order）ごとにまとめ、Order の順に並べる
    param (
        [object[]]$Records
    )

    return @($Records | Group-Object { [int]$_.Order } | Sort-Object { [int]$_.Name })
}

function getGuiPerfSceneTable {
    # 場面ごとの最長停止・窓の応答（窓のメッセージの待ち。無い記録は「–」）・そろうまでの最小〜最大の表
    param (
        [object[]]$Records
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("| # | 場面 | 最長停止 (秒) | 窓の応答 (秒) | そろうまで (秒) | 回数 |")
    $lines.Add("|---:|---|---:|---:|---:|---:|")
    foreach ($group in @(getGuiPerfSceneGroups $Records)) {
        $items = @($group.Group)
        $lines.Add(("| {0} | {1} | {2} | {3} | {4} | {5} |" -f $group.Name, $items[0].Scene,
            (formatGuiPerfRange @($items | ForEach-Object { $_.Longest }) 2), (formatGuiPerfRange @($items | ForEach-Object { if ($_.Pump) { $_.Pump.Longest } }) 2), (formatGuiPerfRange @($items | ForEach-Object { $_.Total }) 1), $items.Count))
    }
    return $lines.ToArray()
}

function getGuiPerfBreakdownTable {
    # 1 つの場面の内訳の表。区切りは、どれかの回に出たものを最初に出た順に並べる
    param (
        [object[]]$Items
    )

    $keys = New-Object System.Collections.Generic.List[string]
    $notes = @{}
    foreach ($item in $Items) {
        foreach ($entry in @($item.Breakdown)) {
            if ($null -eq $entry -or $keys.Contains([string]$entry.Key)) { continue }
            $keys.Add([string]$entry.Key)
            $notes[[string]$entry.Key] = [string]$entry.Note
        }
    }
    if ($keys.Count -eq 0) {
        return @("内訳の区切りが記録に無かった。")
    }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("| 区切り | 回数 | 合計 (ms) | 1 回の最長 (ms) | 件数（1 回目の例） |")
    $lines.Add("|---|---:|---:|---:|---|")
    foreach ($key in $keys) {
        $found = @($Items | ForEach-Object { @($_.Breakdown) | Where-Object { $null -ne $_ -and [string]$_.Key -eq $key } | Select-Object -First 1 })
        $lines.Add(("| {0} | {1} | {2} | {3} | {4} |" -f $key, (formatGuiPerfRange @($found | ForEach-Object { $_.Calls })),
            (formatGuiPerfRange @($found | ForEach-Object { $_.SumMs })), (formatGuiPerfRange @($found | ForEach-Object { $_.MaxMs })), $notes[$key]))
    }
    return $lines.ToArray()
}

function getGuiPerfSummary {
    # Summary に書く Markdown（場面の表と、操作の種類ごとの内訳の節）
    param (
        [object[]]$Records
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("## 画面のもっさりの場面（gui-perf）")
    $lines.Add("")
    if (@($Records).Count -eq 0) {
        $lines.Add("結果の JSON が 1 つも無かった（どの回も、場面を測り終える前に落ちた）。")
        return ($lines -join "`n")
    }
    $runs = @($Records | ForEach-Object { [string]$_.Run } | Sort-Object -Unique)
    $cpus = @($Records | Group-Object { [string]$_.Cpu } | Sort-Object Name | ForEach-Object {
        "$($_.Name)（$(@($_.Group | ForEach-Object { [string]$_.Run } | Sort-Object -Unique).Count) 回）" })
    $lines.Add("$($runs.Count) 回の最小〜最大。合否の上限は置かず、値を並べるだけ。実行機の CPU: $($cpus -join '・')")
    $lines.Add("")
    foreach ($line in @(getGuiPerfSceneTable $Records)) { $lines.Add($line) }
    foreach ($kind in ${guiPerfKinds}) {
        $lines.Add("")
        $lines.Add("### 内訳: $kind")
        $groups = @(getGuiPerfSceneGroups @($Records | Where-Object { [string]$_.Kind -eq $kind }))
        if ($groups.Count -eq 0) {
            $lines.Add("")
            $lines.Add("この種類の場面の結果が無かった。")
            continue
        }
        foreach ($group in $groups) {
            $lines.Add("")
            $lines.Add("#### $($group.Name). $(@($group.Group)[0].Scene)")
            $lines.Add("")
            foreach ($line in @(getGuiPerfBreakdownTable @($group.Group))) { $lines.Add($line) }
        }
    }
    return ($lines -join "`n")
}

if ($Dir) {
    $summary = getGuiPerfSummary @(readGuiPerfRecords $Dir)
    if ($Out) {
        [System.IO.File]::AppendAllText($Out, $summary + "`n", (New-Object System.Text.UTF8Encoding($false)))
    } else {
        $summary
    }
}
