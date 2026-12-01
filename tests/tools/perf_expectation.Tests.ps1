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
        @{ name = "0 件の語で、照合した pack が 0 でなければ外れ（gram 索引が語の無い pack を候補に残した）"; want = "0"; rows = { @((newRow 0 "gram" 2 0)) }; expect = @("検索 x: 照合した pack（絞った後）がヒットのあった pack の数と違う回が 1 回（最初は照合 2・ヒットのあった 0）") }
        @{ name = "まれな語で、照合した pack が語のある pack の数と同じなら合う"; want = "3"; rows = { @((newRow 3 "gram" 3 3)) }; expect = @() }
        @{ name = "まれな語で、照合した pack が語のある pack より多ければ外れ"; want = "3"; rows = { @((newRow 3 "gram" 5 3)) }; expect = @("検索 x: 照合した pack（絞った後）がヒットのあった pack の数と違う回が 1 回（最初は照合 5・ヒットのあった 3）") }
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

    It "期待の件数が上限より多ければ、上限で打ち切って総数が上限を超えれば合う" {
        @(getHitCountProblems "x" "3" @((newRow 2 "gram" 1 1 "True" 3)) 2).Count | Should -Be 0
        @(getHitCountProblems "x" "3" @((newRow 2 "gram" 1 1 "False" 2)) 2).Count | Should -Be 2
    }

    It "上限なし（limit 0）では、N+ は N 件以上で合う" {
        @(getHitCountProblems "x" "10000+" @((newRow 25000 "all" 521 300 "False" 25000)) 0).Count | Should -Be 0
        @(getHitCountProblems "x" "10000+" @((newRow 9999 "all" 521 300 "False" 9999)) 0).Count | Should -Be 1
    }
}
