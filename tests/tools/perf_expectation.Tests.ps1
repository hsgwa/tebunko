# perf.yml の計測で、検索の結果を期待する値と比べる部品（tools\perf\perf_common.ps1 の getHitCountProblems・getSearchExpectationProblems）を確かめる。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\perf_common.ps1")

    # 検索 1 回ごとの記録（searches.csv の行と同じ項目）
    function script:newRow([int]$hits, [string]$route = "gram", [int]$after = 0, [int]$hitPacks = 0, [string]$truncated = "False", $hitTotal = $null) {
        return [pscustomobject]@{ Hits = $hits; HitTotal = $(if ($null -ne $hitTotal) { $hitTotal } else { $hits }); Truncated = $truncated; Route = $route; PacksBeforeNarrow = 521; PacksAfterNarrow = $after; HitPacks = $hitPacks }
    }
}

Describe "期待する値との比べ（getSearchExpectationProblems）" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "0 件の語で、照合する pack が 0 なら合う"; want = "0"; rows = { @((newRow 0 "gram" 0 0), (newRow 0 "gram" 0 0)) }; expect = @() }
        @{ name = "0 件の語で、索引で絞った後も照合した pack が 0 でなくても、正しさとしては合う（警告に出す）"; want = "0"; rows = { @((newRow 0 "gram" 2 0)) }; expect = @() }
        @{ name = "まれな語で、照合した pack が語のある pack の数と同じなら合う"; want = "3"; rows = { @((newRow 3 "gram" 3 3)) }; expect = @() }
        @{ name = "照合した pack が語のある pack より多いだけなら合否にしない（今のファイル単位の索引の正しい動きでもある）"; want = "3"; rows = { @((newRow 3 "gram" 208 3)) }; expect = @() }
        @{ name = "照合した pack がヒットのあった pack より少なければ外れ（結果が欠けうる）"; want = "3"; rows = { @((newRow 3 "gram" 2 3)) }; expect = @("検索 x: 照合した pack（絞った後）がヒットのあった pack より少ない回が 1 回（最初は照合 2・ヒットのあった 3。結果が欠けうる）") }
        @{ name = "件数が期待と違えば外れ"; want = "3"; rows = { @((newRow 2 "gram" 2 2)) }; expect = @("検索 x: 件数が期待の 3 と違う回が 1 回（最初は 2 件）") }
        @{ name = "全部を照合した回（経路 all）は、pack の数を比べない"; want = "3"; rows = { @((newRow 3 "all" 521 3)) }; expect = @() }
        @{ name = "上限で打ち切った回は、pack の数を比べない"; want = "10000+"; rows = { @((newRow 10000 "gram" 400 120 "True" 25000)) }; expect = @() }
        @{ name = "N+ なのに打ち切りでなければ外れ"; want = "10000+"; rows = { @((newRow 9000 "all" 521 100 "False" 9000)) }; expect = @("検索 x: 件数が期待の 10000+ と違う回が 1 回（最初は 9000 件）", "検索 x: 総数（HitTotal）が 10000 より大きくない回が 1 回（最初は 9000）") }
        @{ name = "期待が空なら比べない"; want = ""; rows = { @((newRow 5 "gram" 9 1)) }; expect = @() }
    ) {
        param ($name, $want, $rows, $expect)
        $problems = @(getSearchExpectationProblems "x" $want (& $rows) 10000)
        ($problems -join "／") | Should -BeExactly ($expect -join "／")
    }

    It "警告は、絞り切れていない回と、0 件の語で索引で絞っても照合した pack が 0 でない回に出す（<name>）" -TestCases @(
        @{ name = "絞り切れていない"; want = "3"; rows = { @((newRow 3 "gram" 208 3)) }; expect = "検索 x: 照合した pack（絞った後）がヒットのあった pack より多い回が 1 回（最初は照合 208・ヒットのあった 3）" }
        @{ name = "語のある pack だけ"; want = "3"; rows = { @((newRow 3 "gram" 3 3)) }; expect = "" }
        @{ name = "全部を照合した回"; want = "3"; rows = { @((newRow 3 "all" 521 3)) }; expect = "" }
        @{ name = "上限で打ち切った回"; want = "10000+"; rows = { @((newRow 10000 "gram" 400 120 "True" 25000)) }; expect = "" }
        @{ name = "0 件の語で照合した pack が 0 でない"; want = "0"; rows = { @((newRow 0 "gram" 2 0)) }; expect = "検索 x: 0 件の語なのに、索引で絞った後も照合した pack が 0 でない回が 1 回（最初は 2）" }
        @{ name = "0 件の語で照合した pack が 0"; want = "0"; rows = { @((newRow 0 "gram" 0 0)) }; expect = "" }
        @{ name = "0 件の語で索引が使えない回（all）"; want = "0"; rows = { @((newRow 0 "all" 521 0)) }; expect = "" }
    ) {
        param ($name, $want, $rows, $expect)
        (@(getSearchExpectationWarnings "x" (& $rows) $want) -join "／") | Should -BeExactly $expect
    }

    It "CPU の型が AMD EPYC 7763 でなければ、目標の判定に使わない断り書きを出す" {
        getGoalCpuNote "AMD EPYC 7763 64-Core Processor" | Should -BeExactly ""
        getGoalCpuNote "AMD EPYC 9V74 80-Core Processor" | Should -Match "目標の判定には使わない"
    }

    It "絞れた比は 照合した pack ÷ ヒットのあった pack（<expect>）" -TestCases @(
        @{ row = { newRow 3 "gram" 208 3 }; expect = 69.33 }
        @{ row = { newRow 3 "gram" 3 3 }; expect = 1 }
        @{ row = { newRow 0 "gram" 0 0 }; expect = $null }
        @{ row = { newRow 10000 "all" 521 3 "True" 25000 }; expect = $null }
    ) {
        param ($row, $expect)
        getSearchNarrowRatio (& $row) | Should -Be $expect
    }

    It "期待の件数が上限より多ければ、上限で打ち切って総数が上限を超えれば合う" {
        @(getHitCountProblems "x" "3" @((newRow 2 "gram" 1 1 "True" 3)) 2).Count | Should -Be 0
        @(getHitCountProblems "x" "3" @((newRow 2 "gram" 1 1 "False" 2)) 2).Count | Should -Be 2
    }

    It "上限なし（limit 0）では、N+ は N 件以上で合う" {
        @(getHitCountProblems "x" "10000+" @((newRow 25000 "all" 521 300 "False" 25000)) 0).Count | Should -Be 0
        @(getHitCountProblems "x" "10000+" @((newRow 9999 "all" 521 300 "False" 9999)) 0).Count | Should -Be 1
    }
}
