# 共有フォルダの条件（perf.yml の入力 share）の部品（tools\perf\share.ps1・new_share.ps1）と、measure_perf.ps1 -ShareIndex を確かめる。
# この PC には共有を作らない（new_share.ps1 は CI の実行機の外では止まる）。-ShareIndex には、同じ本文インデックスのローカルのパスを渡して、測り方と結果の形を確かめる。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\perf_common.ps1")
    . (Join-Path $script:repo "tools\perf\defender.ps1")
    . (Join-Path $script:repo "tools\perf\volume_io.ps1")
    . (Join-Path $script:repo "tools\perf\cold_cache.ps1")
    . (Join-Path $script:repo "tools\perf\share.ps1")
    $script:measure = Join-Path $script:repo "tools\measure_perf.ps1"

    function writeTsv([string]$path, [string[]]$lines) {
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        [System.IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($true)))
    }
    function newSearchRaw([string]$name, [object[]]$rows, $peak = 50) {
        return [pscustomobject]@{ Name = $name; PeakWorkingSetMB = $peak; Searches = @($rows | ForEach-Object { [pscustomobject]$_ }) }
    }
}

Describe "share.ps1 の比べ" -Tag Unit {
    It "比は 共有 ÷ ローカル（<name>）" -TestCases @(
        @{ name = "2 倍"; local = 100; share = 200; expect = 2 }
        @{ name = "小数 2 桁に丸める"; local = 300; share = 100; expect = 0.33 }
        @{ name = "ローカルが 0 なら出さない"; local = 0; share = 10; expect = $null }
        @{ name = "共有が無ければ出さない"; local = 10; share = $null; expect = $null }
    ) {
        param ($name, $local, $share, $expect)
        getShareRatio $local $share | Should -Be $expect
    }

    It "検索は 1 回目と 2 回目を、表がそろうまでと数え終わるまでで比べる" {
        $local = newSearchRaw "まれ" @(@{ ShownMs = 100; TotalMs = 120; Hits = 3; Truncated = $false; Route = "gram"; ProcessReadBytes = 2MB; ColdRatio = 1.0 }, @{ ShownMs = 10; TotalMs = 12; Hits = 3; Route = "gram"; ColdRatio = 0 })
        $share = newSearchRaw "まれ" @(@{ ShownMs = 300; TotalMs = 360; Hits = 3; Truncated = $false; Route = "gram"; ProcessReadBytes = 2MB; ColdRatio = 0.9 }, @{ ShownMs = 15; TotalMs = 24; Hits = 3; Route = "gram"; ColdRatio = 0 })
        $r = newShareSearchResult $local $share $false 0.5
        $r.Name | Should -Be "まれ"
        $r.FirstShownMs.Local | Should -Be 100
        $r.FirstShownMs.Share | Should -Be 300
        $r.FirstShownMs.Ratio | Should -Be 3
        $r.SecondShownMs.Ratio | Should -Be 1.5
        $r.FirstTotalMs.Ratio | Should -Be 3
        $r.SecondTotalMs.Ratio | Should -Be 2
        $r.ShareCold | Should -BeNullOrEmpty
    }

    It "比べる総数は、1 回目から順に数え終えた最初の回（<name>）" -TestCases @(
        @{ name = "1 回目が数え終えていれば 1 回目"; totals = @(30, 31); expect = 30 }
        @{ name = "1 回目が時間切れなら、2 回目以降に数え終えた回"; totals = @(-1, -1, 30); expect = 30 }
        @{ name = "どの回も時間切れなら -1"; totals = @(-1, -1); expect = -1 }
        @{ name = "数えない版なら null"; totals = @($null, $null); expect = $null }
    ) {
        param ($name, $totals, $expect)
        getShareHitTotal @($totals | ForEach-Object { [pscustomobject]@{ HitTotal = $_ } }) | Should -Be $expect
    }

    It "上限で打ち切った語は、両方の側に + を付け、総数（HitTotal）を並べる" {
        $local = newSearchRaw "大量" @(@{ ShownMs = 100; TotalMs = 120; Hits = 2; HitTotal = 30; Truncated = $true; Route = "all" })
        $share = newSearchRaw "大量" @(@{ ShownMs = 200; TotalMs = 240; Hits = 2; HitTotal = -1; Truncated = $true; Route = "all" })
        $r = newShareSearchResult $local $share $false 0.5
        $r.HitTotal | Should -Be 30
        $r.ShareHitTotal | Should -Be -1
        $md = (getShareLines ([ordered]@{ Words = @($r); FullExport = $null; Problems = @() }) $false) -join "`n"
        $md | Should -Match ([regex]::Escape("| 大量 | 2+／2+ | 30／時間切れ | all／all |"))
    }

    It "1 回しか測っていなければ 2 回目は出さない。冷えた 1 回目を測ったときは、共有の側の割合も線で判定する" {
        $local = newSearchRaw "大量" @(@{ ShownMs = 100; TotalMs = 120; Hits = 9; Route = "all"; ProcessReadBytes = 5MB; ColdRatio = 1.0 })
        $share = newSearchRaw "大量" @(@{ ShownMs = 200; TotalMs = 240; Hits = 9; Route = "all"; ProcessReadBytes = 5MB; ColdRatio = 0.1 })
        $r = newShareSearchResult $local $share $true 0.5
        $r.SecondShownMs.Local | Should -BeNullOrEmpty
        $r.SecondShownMs.Ratio | Should -BeNullOrEmpty
        $r.ShareCold.Ok | Should -Be $false
        @(getShareColdProblems @($r)) | Should -Be @("共有 大量（割合 0.1・線 0.5）")
    }

    It "全件の出力は、形式ごとに中央値と 1 回目を比べる" {
        $local = [ordered]@{ Name = "多い"; HitTotal = 5; SearchMs = 50; Formats = @([ordered]@{ Format = "csv"; Ms = @{ Median = 100 }; FirstMs = 110; Written = 5; Failures = 0 }) }
        $share = [ordered]@{ Name = "多い"; HitTotal = 5; SearchMs = 100; Formats = @([ordered]@{ Format = "csv"; Ms = @{ Median = 150 }; FirstMs = 220; Written = 5; Failures = 0 }) }
        $r = newShareFullExportResult $local $share
        $r.SearchMs.Ratio | Should -Be 2
        $r.Formats[0].Ms.Ratio | Should -Be 1.5
        $r.Formats[0].FirstMs.Ratio | Should -Be 2
        $r.Formats[0].ShareWritten | Should -Be 5
        newShareFullExportResult $local $null | Should -BeNullOrEmpty
    }

    It "答えがローカルと違えば外れにする（<name>）" -TestCases @(
        @{ name = "同じなら合格"; shareHits = 3; hitTotal = 30; shareHitTotal = 30; shareTotal = 5; extra = @(); pattern = $null }
        @{ name = "ヒット件数が違う"; shareHits = 2; hitTotal = 30; shareHitTotal = 30; shareTotal = 5; extra = @(); pattern = "*共有の検索 まれ: ヒット件数 2 が、ローカルの 3 と合わない*" }
        @{ name = "ヒット件数（上限で打ち切り）は同じで総数が違う"; shareHits = 3; hitTotal = 30; shareHitTotal = 29; shareTotal = 5; extra = @(); pattern = "*共有の検索 まれ: 総数 29 が、ローカルの 30 と合わない*" }
        @{ name = "総数の時間切れ（-1）の回は比べない"; shareHits = 3; hitTotal = 30; shareHitTotal = -1; shareTotal = 5; extra = @(); pattern = $null }
        @{ name = "総数を数えていない版は比べない"; shareHits = 3; hitTotal = $null; shareHitTotal = $null; shareTotal = 5; extra = @(); pattern = $null }
        @{ name = "全件の出力の総数が違う"; shareHits = 3; hitTotal = 30; shareHitTotal = 30; shareTotal = 4; extra = @(); pattern = "*共有の全件の出力: 総数 4 が、ローカルの 5 と合わない*" }
        @{ name = "共有の側で全件を書けなかった"; shareHits = 3; hitTotal = 30; shareHitTotal = 30; shareTotal = 5; extra = @("csv 1 回目: 書けなかった"); pattern = "*共有の全件の出力: csv 1 回目: 書けなかった*" }
    ) {
        param ($name, $shareHits, $hitTotal, $shareHitTotal, $shareTotal, $extra, $pattern)
        $words = @([ordered]@{ Name = "まれ"; Hits = 3; ShareHits = $shareHits; HitTotal = $hitTotal; ShareHitTotal = $shareHitTotal })
        $fe = [ordered]@{ HitTotal = 5; ShareHitTotal = $shareTotal }
        $problems = @(getShareProblems $words $fe $extra)
        if ($null -eq $pattern) { $problems.Count | Should -Be 0 } else { ($problems -join "／") | Should -BeLike $pattern }
    }

    It "Summary の節に、語ごとの ローカル／共有（比）と全件の出力の表を出す" {
        $local = newSearchRaw "まれ" @(@{ ShownMs = 100; TotalMs = 120; Hits = 3; Route = "gram" }, @{ ShownMs = 10; TotalMs = 12; Hits = 3; Route = "gram" })
        $share = newSearchRaw "まれ" @(@{ ShownMs = 300; TotalMs = 360; Hits = 3; Route = "gram" }, @{ ShownMs = 15; TotalMs = 24; Hits = 3; Route = "gram" })
        $fe = newShareFullExportResult ([ordered]@{ Name = "多い"; HitTotal = 5; SearchMs = 50; Formats = @([ordered]@{ Format = "csv"; Ms = @{ Median = 100 }; FirstMs = 110; Written = 5 }) }) ([ordered]@{ Name = "多い"; HitTotal = 5; SearchMs = 100; Formats = @([ordered]@{ Format = "csv"; Ms = @{ Median = 150 }; FirstMs = 220; Written = 5; Failures = 0 }) })
        $md = (getShareLines ([ordered]@{ Words = @(newShareSearchResult $local $share $false 0.5); FullExport = $fe; Problems = @() }) $false) -join "`n"
        $md | Should -Match "## 共有フォルダ"
        $md | Should -Match ([regex]::Escape("| まれ | 3／3 | –／– | gram／gram | 100／300 ms（3.00 倍） | 10／15 ms（1.50 倍） |"))
        $md | Should -Match ([regex]::Escape("| csv | 5／5 | 0 | 100／150 ms（1.50 倍） | 110／220 ms（2.00 倍） |"))
        $md | Should -Not -Match "冷えた 1 回目（割合"
    }
}

Describe "new_share.ps1" -Tag Unit {
    It "CI の実行機の外では、共有を作らずに止める" {
        $saved = $env:GITHUB_ACTIONS
        try {
            $env:GITHUB_ACTIONS = $null
            { & (Join-Path $script:repo "tools\perf\new_share.ps1") -Path $TestDrive -Out (Join-Path $TestDrive "out") -RootFile (Join-Path $TestDrive "root.txt") } | Should -Throw "*GitHub のホストのランナーの上だけ*"
        } finally { $env:GITHUB_ACTIONS = $saved }
        [System.IO.File]::Exists((Join-Path $TestDrive "root.txt")) | Should -Be $false
    }
}

Describe "perf.yml の入力 share" -Tag Unit {
    BeforeAll {
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $script:repo ".github\workflows\perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
        $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
        $script:steps = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: " })
        $script:names = @($script:steps | ForEach-Object { [regex]::Match($_, "^      - name: (.*)").Groups[1].Value })
    }

    It "入力 share は 0 と 1 で既定は 0。cold の後ろに置く" {
        $def = [regex]::Match($script:yml, "(?ms)^      share:\n(.*?)(?=^      [a-z_]+:\n|^permissions:)")
        $def.Success | Should -BeTrue
        $def.Groups[1].Value | Should -Match '(?m)^        options: \["0", "1"\]$'
        $def.Groups[1].Value | Should -Match '(?m)^        default: "0"$'
        $script:yml | Should -Match "(?m)^      cold:\n(?:        .*\n)+      share:\n"
    }

    It "1 のとき、Defender の後・計測の前に new_share.ps1 で共有を作り、計測に -ShareIndex を渡す" {
        $index = [array]::IndexOf($script:names, "共有フォルダを用意する（実行機の上だけ）")
        $index | Should -BeGreaterThan -1
        $step = $script:steps[$index]
        $step | Should -Match "(?m)^        if: \$\{\{ inputs\.share == '1' && inputs\.base_ref == '' \}\}$"
        $step | Should -Match "new_share\.ps1"
        $step | Should -Match "share\.md"
        $index | Should -BeGreaterThan ([array]::IndexOf($script:names, "Defender を利用者の PC の既定に近づける（実行機の上だけ。弱める方向はしない）"))
        $index | Should -BeLessThan ([array]::IndexOf($script:names, "計測する"))
        $measureStep = $script:steps[[array]::IndexOf($script:names, "計測する")]
        $measureStep | Should -Match "SHARE: \$\{\{ inputs\.share \}\}"
        $measureStep | Should -Match "ShareIndex"
        $measureStep | Should -Match "@share"
        foreach ($s in @($step, $measureStep)) {
            [regex]::Match($s, "(?ms)^        run: \|\n(.*)$").Groups[1].Value | Should -Not -Match "[^\x00-\x7F]" -Because "run は ASCII だけ"
        }
    }

    It "ジョブの終わりに、失敗した run でも共有を外す（計測の後）" {
        $index = [array]::IndexOf($script:names, "共有フォルダを外す")
        $index | Should -BeGreaterThan -1
        $step = $script:steps[$index]
        $step | Should -Match "(?m)^        if: \$\{\{ always\(\) && inputs\.share == '1' && inputs\.base_ref == '' \}\}$"
        $step | Should -Match "Remove-SmbShare -Name `"tebunko-perf`" -Force"
        [regex]::Match($step, "(?ms)^        run: \|\n(.*)$").Groups[1].Value | Should -Not -Match "[^\x00-\x7F]" -Because "run は ASCII だけ"
        $index | Should -BeGreaterThan ([array]::IndexOf($script:names, "計測する"))
    }

    It "前と後の比べでは測らず、0 以外なら警告を出す" {
        $compare = $script:steps[[array]::IndexOf($script:names, "前と後を比べて測る")]
        $compare | Should -Match '"SHARE"\)\)'
    }
}

Describe "measure_perf.ps1 -ShareIndex" -Tag Io {
    # 同じ本文インデックスを、ローカルのパスのまま -ShareIndex にも渡して、共有の側を測る流れと結果の形を確かめる（この PC に共有は作らない）。
    # 通しは、全件の出力を含めた 1 回と、答えが違うときに失敗することを見る軽い 1 回（語 1 つ・1 回）。答えの比べの細かい場面は、上の部品のテスト（getShareProblems）で確かめる
    BeforeAll {
        $ws = Join-Path $TestDrive "share"
        $index = Join-Path $ws "store\content\perfdata"
        writeTsv "$index\営業\見積.xlsx\シート1.tsv" @("1`t注文の山田`t山田", "2`t注文の佐藤`t佐藤")
        writeTsv "$index\総務\名簿.xlsx\シート1.tsv" @("10`t注文の鈴木`t総務", "11`tみかんの田中`t総務", "12`t注文の田中`t総務")
        $words = Join-Path $TestDrive "share_words.tsv"
        writeTsv $words @("名前`t語`t正規表現`t件数", "無い`t該当無し`tfalse`t0", "まれ`tみかん`tfalse`t1", "多い（行の 5%）`t注文`tfalse`t2+")
        $out = Join-Path $ws "result"
        & $script:measure -Index $index -ShareIndex $index -Work $ws -Words $words -WordNames "無い,まれ" -Count 2 -SearchLimit 2 -FullExport 1 -MaxGramRatio 0 -SampleMs 50 -RunId "8" -Sha "abc1234" 6>$null | Out-Null
        $result = [System.IO.File]::ReadAllText("$out\result.json") | ConvertFrom-Json
    }

    It "語ごとに、共有の側でも 1 回目と 2 回目を測り、ヒット件数がローカルと同じ" {
        $result.Run.Share | Should -BeTrue
        @($result.Share.Words | ForEach-Object { $_.Name }) -join "," | Should -Be "無い,まれ"
        foreach ($w in @($result.Share.Words)) {
            $w.ShareHits | Should -Be $w.Hits
            $w.ShareHitTotal | Should -Be $w.HitTotal
            $w.FirstShownMs.Share | Should -Not -BeNullOrEmpty
            $w.SecondShownMs.Share | Should -Not -BeNullOrEmpty
            $w.FirstTotalMs.Local | Should -Be (@($result.Search | Where-Object { $_.Name -eq $w.Name }))[0].FirstTotalMs
        }
        @($result.Share.Problems).Count | Should -Be 0
    }

    It "全件の出力も共有の側で測り、形式ごとの比を出す" {
        $fe = $result.Share.FullExport
        $fe.HitTotal | Should -Be 4
        $fe.ShareHitTotal | Should -Be 4
        @($fe.Formats | ForEach-Object { $_.Format }) -join "," | Should -Be "xlsx,csv,tsv"
        foreach ($f in @($fe.Formats)) {
            $f.ShareWritten | Should -Be 4
            $f.ShareFailures | Should -Be 0
            $f.Ms.Share | Should -Not -BeNullOrEmpty
        }
    }

    It "metrics.csv・summary.md・share-searches.csv に書き、パスを書かない" {
        $metrics = @(Import-Csv "$out\metrics.csv")
        @($metrics | Where-Object { $_.metric -eq "share_search_shown_ratio" -and $_.word -eq "まれ" -and $_.stat -eq "second" }).Count | Should -Be 1
        @($metrics | Where-Object { $_.metric -eq "share_full_export_csv_ratio" -and $_.stat -eq "median" }).Count | Should -Be 1
        @($metrics | Where-Object { $_.metric -eq "share_problems" }).value | Should -Be "0"
        $md = [System.IO.File]::ReadAllText("$out\summary.md")
        $md | Should -Match "## 共有フォルダ"
        $md.Contains($TestDrive) | Should -Be $false
        [System.IO.File]::ReadAllText("$out\result.json").Contains($TestDrive.Replace("\", "\\")) | Should -Be $false
        @(Import-Csv "$out\share-searches.csv").Count | Should -Be 4
    }

    It "共有の側の答えがローカルと違えば、result.json を書いた後に失敗にする" {
        # 共有の側に、中身の違う置き場（インデックスを作っていない TSV だけの置き場）を渡す。語 1 つ・1 回・全件の出力なし
        $other = Join-Path $TestDrive "share-other\store\content\perfdata"
        writeTsv "$other\総務\名簿.xlsx\シート1.tsv" @("11`tみかんの田中`t総務")
        $ws3 = Join-Path $TestDrive "share-local"
        $local = Join-Path $ws3 "store\content\perfdata"
        writeTsv "$local\総務\名簿.xlsx\シート1.tsv" @("11`tみかんの田中`t総務")
        { & $script:measure -Index $local -ShareIndex $other -Work $ws3 -Words $words -WordNames "まれ" -Count 1 -MaxGramRatio 0 -SampleMs 50 6>$null } | Should -Throw "*共有フォルダの結果がローカルと合いません*共有の検索 まれ:*"
        $r = [System.IO.File]::ReadAllText("$ws3\result\result.json") | ConvertFrom-Json
        @($r.Share.Problems).Count | Should -BeGreaterThan 0
    }

    It "-Index が無ければ止める" {
        { & $script:measure -ShareIndex $index -Export 1 -Work (Join-Path $TestDrive "share-bad") 6>$null } | Should -Throw "*-ShareIndex は -Index と一緒に*"
    }
}
