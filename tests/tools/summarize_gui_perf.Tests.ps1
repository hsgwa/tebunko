# 画面のもっさりの場面の集計（tools\perf\summarize_gui_perf.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\tools\perf\summarize_gui_perf.ps1"

    # readTraceRows と同じ形の記録の行
    function newRow {
        param ([double]$Ms, [string]$Name, [string]$Category = "result", [int]$Thread = 1)
        return [pscustomobject]@{ Run = "r"; Process = 1; Thread = $Thread; ElapsedMs = $Ms; Category = $Category; Name = $Name }
    }

    # 場面 1 つ分の結果（JSON を読んだ形と同じく、プロパティで読む）
    function newRecord {
        param ([string]$Run, [int]$Order, [string]$Scene, [double]$Longest, [double]$Total, [string]$Kind = "", [object[]]$Breakdown = @(), [string]$Cpu = "CPU A")
        return [pscustomobject]@{ Run = $Run; Cpu = $Cpu; Order = $Order; Scene = $Scene; Kind = $Kind; Longest = $Longest; Total = $Total; Queries = 3; Breakdown = $Breakdown }
    }
}

Describe "区切りの名前の分け方" -Tag Unit {
    It "<name> → <label> / <note> / <op>" -TestCases @(
        @{ Name = "並べ替え: 始め（Location・降順 0）"; Label = "並べ替え: 始め"; Note = "Location・降順 0"; Op = "並べ替え" }
        @{ Name = "司令: 終わり (done)"; Label = "司令: 終わり"; Note = "done"; Op = "司令" }
        @{ Name = "画面: flush の終わり"; Label = "画面: flush の終わり"; Note = ""; Op = "画面" }
        @{ Name = "コロンなし"; Label = "コロンなし"; Note = ""; Op = "コロンなし" }
    ) {
        $parts = splitGuiPerfName $Name
        $parts.Label | Should -Be $Label
        $parts.Note | Should -Be $Note
        $parts.Op | Should -Be $Op
    }
}

Describe "操作 1 回分の内訳（getGuiPerfBreakdown）" -Tag Unit {
    It "同じ処理の 1 つ前の区切りからの長さを、区切りごとに数え・足し・最長を取る。入れ子の処理は別の区間になる" {
        $rows = @(
            newRow 100 "並べ替え: 始め（Location）"
            newRow 130 "並べ替え: 鍵と行を作り終え"
            newRow 140 "rebuildResults: 始め（見出しの数 3）"
            newRow 190 "rebuildResults: 終わり"
            newRow 200 "並べ替え: 終わり（見出しの数 3）"
        )
        $result = @(getGuiPerfBreakdown $rows "並べ替え: 始め")
        @($result | ForEach-Object { $_.Key }) -join "|" | Should -Be "result 並べ替え: 鍵と行を作り終え|result rebuildResults: 終わり|result 並べ替え: 終わり"
        $result[0].SumMs | Should -Be 30
        $result[1].SumMs | Should -Be 50
        $result[2].SumMs | Should -Be 70
        $result[2].Note | Should -Be "見出しの数 3"
    }

    It "同じ区切りが何度も出たら、回数・合計・1 回の最長にまとめる（スレッドの違う区切りとは混ぜない）" {
        $rows = @(
            newRow 0 "画面: 送り" "search"
            newRow 50 "画面: 取り出し終わり（見出しの数 2）" "search"
            newRow 60 "画面: flush の終わり" "search"
            newRow 5 "司令: 受け取り" "search" 9
            newRow 160 "画面: 取り出し終わり（見出しの数 4）" "search"
            newRow 185 "画面: flush の終わり" "search"
            newRow 300 "司令: 終わり (done)" "search" 9
        )
        $result = @(getGuiPerfBreakdown $rows "画面: 送り")
        $flush = $result | Where-Object { $_.Key -eq "search 画面: flush の終わり" }
        $flush.Calls | Should -Be 2
        $flush.SumMs | Should -Be 35
        $flush.MaxMs | Should -Be 25
        ($result | Where-Object { $_.Key -eq "search 画面: 取り出し終わり" }).Note | Should -Be "見出しの数 2"
        ($result | Where-Object { $_.Key -eq "search 司令: 終わり" }).SumMs | Should -Be 295
    }

    It "Occurrence 回目の始めから、次の同じ始めの手前までだけを読む" {
        $rows = @(
            newRow 0 "すべて開く・折りたたむ: 始め（開く 1）"
            newRow 40 "すべて開く・折りたたむ: 終わり"
            newRow 100 "すべて開く・折りたたむ: 始め（開く 0）"
            newRow 110 "すべて開く・折りたたむ: 終わり"
        )
        (@(getGuiPerfBreakdown $rows "すべて開く・折りたたむ: 始め"))[0].SumMs | Should -Be 40
        (@(getGuiPerfBreakdown $rows "すべて開く・折りたたむ: 始め" 2))[0].SumMs | Should -Be 10
        @(getGuiPerfBreakdown $rows "すべて開く・折りたたむ: 始め" 3).Count | Should -Be 0
    }

    It "始めの区切りが記録に無ければ空" {
        @(getGuiPerfBreakdown @(newRow 0 "並べ替え: 終わり") "見出しの開閉: 始め").Count | Should -Be 0
    }
}

Describe "値の範囲の書き方（formatGuiPerfRange）" -Tag Unit {
    It "<case>" -TestCases @(
        @{ Case = "最小〜最大"; Values = @(0.5, 1.234, 0.75); Digits = 2; Expected = "0.50〜1.23" }
        @{ Case = "同じ値は 1 つ"; Values = @(3, 3); Digits = 0; Expected = "3" }
        @{ Case = "桁区切り"; Values = @(1500, 12000); Digits = 0; Expected = "1,500〜12,000" }
        @{ Case = "値が無い"; Values = @(); Digits = 0; Expected = "–" }
    ) {
        formatGuiPerfRange $Values $Digits | Should -Be $Expected
    }
}

Describe "Summary の表（getGuiPerfSummary）" -Tag Unit {
    It "場面を番号の順に、回ごとの最長停止・窓の応答・そろうまでの最小〜最大と回数で並べ、CPU の型ごとの回数を出す" {
        $records = @(
            newRecord "1" 2 "並べ替え" 3.5 12.0 "並べ替え"
            newRecord "1" 1 "検索" 0.4 33.0
            newRecord "2" 1 "検索" 0.6 45.5 "" @() "CPU B"
        )
        # 窓の応答が無い前の形の記録（1 件目）も、並べて読める
        $records[1] | Add-Member -NotePropertyName Pump -NotePropertyValue ([pscustomobject]@{ Longest = 0.12 })
        $records[2] | Add-Member -NotePropertyName Pump -NotePropertyValue ([pscustomobject]@{ Longest = 0.2 })
        $text = getGuiPerfSummary $records
        $text | Should -Match "2 回の最小〜最大"
        $text | Should -Match "CPU A（1 回）・CPU B（1 回）"
        $lines = @($text -split "`n")
        $first = [array]::IndexOf($lines, "| 1 | 検索 | 0.40〜0.60 | 0.12〜0.20 | 33.0〜45.5 | 2 |")
        $second = [array]::IndexOf($lines, "| 2 | 並べ替え | 3.50 | – | 12.0 | 1 |")
        $first | Should -BeGreaterThan 0
        $second | Should -BeGreaterThan $first
    }

    It "内訳は 5 つの種類の節に分け、場面ごとに区切りの回数・合計・最長の範囲を出す。結果の無い種類はそう書く" {
        $breakdown1 = @([pscustomobject]@{ Key = "result 並べ替え: 終わり"; Calls = 1; SumMs = 1200; MaxMs = 1200; Note = "見出しの数 9,500" })
        $breakdown2 = @([pscustomobject]@{ Key = "result 並べ替え: 終わり"; Calls = 1; SumMs = 1800; MaxMs = 1800; Note = "見出しの数 9,500" })
        $records = @(
            newRecord "1" 2 "並べ替え" 3.5 12.0 "並べ替え" $breakdown1
            newRecord "2" 2 "並べ替え" 4.0 13.0 "並べ替え" $breakdown2
        )
        $text = getGuiPerfSummary $records
        foreach ($kind in "流し込み", "並べ替え", "すべて開く", "見出しを開く", "出力") {
            $text | Should -Match "### 内訳: $kind"
        }
        $text | Should -Match "#### 2\. 並べ替え"
        $text | Should -Match ([regex]::Escape("| result 並べ替え: 終わり | 1 | 1,200〜1,800 | 1,200〜1,800 | 見出しの数 9,500 |"))
        $text | Should -Match "この種類の場面の結果が無かった"
    }

    It "結果が 1 つも無ければ、そう書く" {
        getGuiPerfSummary @() | Should -Match "結果の JSON が 1 つも無かった"
    }
}

Describe "結果の JSON の読み込みと書き出し" -Tag Io {
    It "下のフォルダの JSON も読み、読めないファイルは飛ばし、-Out のファイルに表を書き足す" {
        $dir = Join-Path $TestDrive "perf"
        [void][IO.Directory]::CreateDirectory("$dir\gui-perf-1")
        $record = [ordered]@{ Run = "1"; Cpu = "CPU A"; Order = 1; Scene = "検索"; Kind = "流し込み"; Longest = 0.5; Total = 30.0; Queries = 3
            Breakdown = @([ordered]@{ Key = "search 画面: flush の終わり"; Calls = 2; SumMs = 35.0; MaxMs = 25.0; Note = "" }) }
        [IO.File]::WriteAllText("$dir\gui-perf-1\1_01.json", (ConvertTo-Json -InputObject $record -Depth 6), (New-Object Text.UTF8Encoding($false)))
        [IO.File]::WriteAllText("$dir\broken.json", "{", (New-Object Text.UTF8Encoding($false)))
        $out = Join-Path $TestDrive "summary.md"
        & "$PSScriptRoot\..\..\tools\perf\summarize_gui_perf.ps1" -Dir $dir -Out $out 3>$null
        $text = [IO.File]::ReadAllText($out)
        $text | Should -Match ([regex]::Escape("| 1 | 検索 | 0.50 | – | 30.0 | 1 |"))
        $text | Should -Match ([regex]::Escape("| search 画面: flush の終わり | 2 | 35 | 25 |  |"))
    }
}
