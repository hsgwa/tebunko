# perf.yml の計測で、索引と本文インデックスの大きさ・メモリのピークを上限と比べる部品（tools\perf\perf_limits.ps1）を確かめる。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\perf_limits.ps1")

    # result.json の Index と同じ項目（大きさはバイトと MB。gram 索引を作らなかったときは Gram.Skipped に理由）
    function script:newIndex($contentBytes, $gramBytes, $peakMB = 300, [string]$skipped = $null) {
        $gram = $(if ($skipped) { [pscustomobject]@{ Skipped = $skipped } } else { [pscustomobject]@{ Skipped = $null; Bytes = $gramBytes; MB = [Math]::Round($gramBytes / 1MB, 1) } })
        return [pscustomobject]@{ ContentBytes = $contentBytes; ContentMB = $(if ($null -ne $contentBytes) { [Math]::Round($contentBytes / 1MB, 1) } else { $null }); Gram = $gram; PeakWorkingSetMB = $peakMB }
    }
    function script:newSearch([string]$name, $peakMB) { return [pscustomobject]@{ Name = $name; PeakWorkingSetMB = $peakMB } }
}

Describe "大きさとメモリのピークを上限と比べる（getPerfLimitResult）" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "どれも上限の中なら、失敗にしない"; index = { newIndex 1000MB 40MB 500 }; search = { @((newSearch "まれ" 200), (newSearch "大量" 400)) }; ratio = 1.0; indexMax = 1000; searchMax = 1000; expect = @() }
        @{ name = "索引が本文と同じ大きさなら、上限の中"; index = { newIndex 100MB 100MB }; search = { @() }; ratio = 1.0; indexMax = 0; searchMax = 0; expect = @() }
        @{ name = "丸めると 1.000 倍でも、バイトで本文より大きければ失敗にする"; index = { newIndex 1000000 1000400 }; search = { @() }; ratio = 1.0; indexMax = 0; searchMax = 0; expect = @("索引の大きさ:*1.000 倍*上限 1 倍を超える") }
        @{ name = "索引が本文より大きければ、失敗にする"; index = { newIndex 100MB 101MB }; search = { @() }; ratio = 1.0; indexMax = 0; searchMax = 0; expect = @("索引の大きさ:*1.010 倍*上限 1 倍を超える") }
        @{ name = "インデックス作成のピークが上限を超えれば、失敗にする"; index = { newIndex 100MB 10MB 1500 }; search = { @() }; ratio = 1.0; indexMax = 1024; searchMax = 0; expect = @("インデックス作成のメモリのピーク: 1,500.0 MB が上限 1,024 MB を超える") }
        @{ name = "検索のピークは語ごとのうち最大を比べ、その語を書く"; index = { newIndex 100MB 10MB }; search = { @((newSearch "まれ" 300), (newSearch "大量" 1300)) }; ratio = 1.0; indexMax = 0; searchMax = 1024; expect = @("検索のメモリのピーク: 1,300.0 MB（語 大量）が上限 1,024 MB を超える") }
        @{ name = "上限が 0 以下の項目は判定しない"; index = { newIndex 100MB 500MB 9000 }; search = { @((newSearch "大量" 9000)) }; ratio = 0; indexMax = 0; searchMax = -1; expect = @() }
        @{ name = "gram 索引を作らなかったときは、索引の大きさを判定しない"; index = { newIndex 100MB 0 300 "置き場の形" }; search = { @() }; ratio = 1.0; indexMax = 0; searchMax = 0; expect = @() }
    ) {
        param($name, $index, $search, $ratio, $indexMax, $searchMax, $expect)
        $result = getPerfLimitResult (& $index) (& $search) $ratio $indexMax $searchMax
        @($result.Problems).Count | Should -Be $expect.Count
        for ($i = 0; $i -lt $expect.Count; $i++) { $result.Problems[$i] | Should -BeLike $expect[$i] }
    }

    It "比はバイトで求める（MB に丸めると 0 になる小さな置き場でも出す）" {
        $result = getPerfLimitResult (newIndex 2000 3000) @() 1.0 0 0
        $result.GramRatio | Should -Be 1.5
        $result.ContentMB | Should -Be 0
        @($result.Problems).Count | Should -Be 1
    }

    It "判定しなかった項目は、理由を Notes に書く" -TestCases @(
        @{ index = { newIndex 100MB 0 300 "置き場の形" }; ratio = 1.0; note = "索引の大きさは判定しない（gram 索引を作っていない）" }
        @{ index = { newIndex 0 10 }; ratio = 1.0; note = "索引の大きさは判定しない（本文インデックスの大きさが測れない）" }
        @{ index = { newIndex 100MB 10MB }; ratio = 0; note = "索引の大きさは判定しない（上限を指定していない）" }
    ) {
        param($index, $ratio, $note)
        $result = getPerfLimitResult (& $index) @() $ratio 0 0
        @($result.Notes) | Should -Contain $note
        @($result.Notes) | Should -Contain "インデックス作成のメモリのピークは判定しない（上限を指定していない）"
    }

    It "検索を測っていなければ、検索のピークは空にし、判定しない" {
        $result = getPerfLimitResult (newIndex 100MB 10MB) @() 1.0 0 1024
        $result.SearchPeakWorkingSetMB | Should -BeNullOrEmpty
        @($result.Notes) | Should -Contain "検索のメモリのピークは判定しない（測っていない）"
    }

    It "インデックス作成を測っていなければ（Index が null）、大きさもインデックス作成のピークも判定しない" {
        $result = getPerfLimitResult $null @((newSearch "まれ" 100)) 1.0 1024 1024
        @($result.Problems).Count | Should -Be 0
        $result.SearchPeakWorkingSetMB | Should -Be 100
        @($result.Notes) | Should -Contain "インデックス作成のメモリのピークは判定しない（測っていない）"
    }
}

Describe "Summary の大きさとメモリの上限の節（getPerfLimitLines）" -Tag Unit {
    It "値・上限・判定を表にし、超えた項目を太字で、判定しなかった項目を理由つきで書く" {
        $limits = getPerfLimitResult (newIndex 100MB 120MB 1500) @((newSearch "大量" 400)) 1.0 1024 0
        $md = (getPerfLimitLines $limits) -join "`n"
        $md | Should -Match "## 大きさとメモリの上限"
        $md | Should -Match "\| 索引 ÷ 本文 \| 1\.200 倍 \| 1 倍 \| \*\*超える\*\* \|"
        $md | Should -Match "\| インデックス作成のメモリのピーク \| 1,500 MB \| 1,024 MB \| \*\*超える\*\* \|"
        $md | Should -Match "\| 検索のメモリのピーク（大量） \| 400 MB \| 判定しない \| – \|"
        $md | Should -Match "- \*\*索引の大きさ:"
        $md | Should -Match "- 検索のメモリのピークは判定しない（上限を指定していない）"
    }

    It "表の判定は丸めた比でなく合否（GramOver）を見る（丸めると 1.000 倍でも、バイトで超えれば「超える」）" {
        $limits = getPerfLimitResult (newIndex 1000000 1000400) @() 1.0 0 0
        $limits.GramOver | Should -BeTrue
        $md = (getPerfLimitLines $limits) -join "`n"
        $md | Should -Match "\| 索引 ÷ 本文 \| 1\.000 倍 \| 1 倍 \| \*\*超える\*\* \|"
    }

    It "上限の中なら「内」と書き、失敗の行を書かない" {
        $md = (getPerfLimitLines (getPerfLimitResult (newIndex 100MB 4MB 300) @((newSearch "まれ" 200)) 1.0 1024 1024)) -join "`n"
        $md | Should -Match "\| 索引 ÷ 本文 \| 0\.040 倍 \| 1 倍 \| 内 \|"
        $md | Should -Not -Match "\*\*"
    }
}
