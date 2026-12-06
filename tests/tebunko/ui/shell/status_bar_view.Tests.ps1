# ステータスバーの更新中の 1 行（tebunko\ui\shell\status_bar_view.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\status_bar_view.ps1"
}

Describe "getIndexingStatusLine" -Tag Unit {
    It "名前・件数・失敗・残り時間をつなげる" {
        (getIndexingStatusLine "営業部2025" 205 455 1 "残り約 3 分") | Should -Be "更新中: 営業部2025　205 / 455 件（失敗 1 件）・残り約 3 分"
    }

    It "<case>" -TestCases @(
        @{ case = "失敗が無ければ失敗を出さない"; name = "営業部"; processed = 10; total = 20; failed = 0; eta = "残り約 2 分"; expected = "更新中: 営業部　10 / 20 件・残り約 2 分" }
        @{ case = "残り時間がまだ無ければ出さない"; name = "営業部"; processed = 10; total = 20; failed = 2; eta = ""; expected = "更新中: 営業部　10 / 20 件（失敗 2 件）" }
        @{ case = "1,000 以上は桁区切りにする"; name = "営業部"; processed = 1200; total = 2530; failed = 0; eta = ""; expected = "更新中: 営業部　1,200 / 2,530 件" }
        @{ case = "名前が取れないときは名前を出さない"; name = ""; processed = 5; total = 9; failed = 0; eta = ""; expected = "更新中　5 / 9 件" }
        @{ case = "1 件も終わっていない間は件数を出さない"; name = "営業部"; processed = 0; total = 20; failed = 0; eta = ""; expected = "更新中: 営業部　準備しています" }
        @{ case = "全体の件数が分からない間は件数を出さない"; name = ""; processed = 0; total = 0; failed = 0; eta = ""; expected = "更新中　準備しています" }
    ) {
        (getIndexingStatusLine $name $processed $total $failed $eta) | Should -Be $expected
    }
}

Describe "getStatusBarView" -Tag Unit {
    It "<case>" -TestCases @(
        @{ case = "更新中は更新中の行が、いつもの文に代わる"; indexing = $true; line = "更新中: 営業部　1 / 2 件"; status = "名前を変えました"; source = "Indexing"; text = "更新中: 営業部　1 / 2 件" }
        @{ case = "更新中で、いつもの文が無くても更新中の行"; indexing = $true; line = "更新中　準備しています"; status = ""; source = "Indexing"; text = "更新中　準備しています" }
        @{ case = "更新中でなければ、直前の操作の結果"; indexing = $false; line = "更新中: 営業部　1 / 2 件"; status = "名前を変えました"; source = "Status"; text = "名前を変えました" }
        @{ case = "出すものが無ければ空"; indexing = $false; line = ""; status = ""; source = "Empty"; text = "" }
    ) {
        param ($case, $indexing, $line, $status, $source, $text)
        $view = getStatusBarView $indexing $line $status
        $view.Source | Should -Be $source
        $view.Text | Should -Be $text
    }
}

Describe "getNativeShortReason" -Tag Unit {
    It "使えない理由の短い文（<reason>）" -TestCases @(
        @{ reason = "disabled"; expected = "切り替えで無効" }
        @{ reason = "language-mode"; expected = "制限言語モード" }
        @{ reason = "single-script"; expected = "単一 .ps1 版では使用不可" }
        @{ reason = "stale"; expected = "再ビルドが必要" }
        @{ reason = "contract"; expected = "再ビルドが必要" }
        @{ reason = "blocked"; expected = "Windows がブロック" }
        @{ reason = "policy-blocked"; expected = "Windows がブロック" }
        @{ reason = "load-failed"; expected = "読み込みエラー" }
        @{ reason = "no-source"; expected = "ソースファイルなし" }
        @{ reason = "source-unreadable"; expected = "ソースファイル読み取り不可" }
        @{ reason = "loaded"; expected = "" }
        @{ reason = "no-dll"; expected = "" }
        @{ reason = "unknown"; expected = "" }
    ) {
        param ($reason, $expected)
        getNativeShortReason $reason | Should -Be $expected
    }
}

Describe "getNativeStatusView" -Tag Unit {
    It "DLL が置いてあるのに使えないときだけ出す（<case>）" -TestCases @(
        @{ case = "使っている"; used = $true; reason = "loaded"; placed = $true; show = $false }
        @{ case = "DLL を置いていない"; used = $false; reason = "no-dll"; placed = $false; show = $false }
        @{ case = "制限言語モード"; used = $false; reason = "language-mode"; placed = $false; show = $false }
        @{ case = "単一 .ps1 版"; used = $false; reason = "single-script"; placed = $false; show = $false }
        @{ case = "PowerShell の道に倒す切り替え"; used = $false; reason = "disabled"; placed = $true; show = $false }
        @{ case = "知らない理由"; used = $false; reason = "unknown"; placed = $true; show = $false }
        @{ case = "版の印が違う"; used = $false; reason = "stale"; placed = $true; show = $true }
        @{ case = "ブロックされている"; used = $false; reason = "blocked"; placed = $true; show = $true }
    ) {
        param ($case, $used, $reason, $placed, $show)
        $view = getNativeStatusView @{ Used = $used; Reason = $reason; Detail = ""; Placed = $placed }
        $view.Show | Should -Be $show
        if (!$show) {
            $view.Text | Should -Be ""
            @($view.LogLines).Count | Should -Be 0
        }
    }

    It "状態が無いときは出さない" {
        (getNativeStatusView $null).Show | Should -Be $false
    }

    It "理由ごとの短い文（<reason>）" -TestCases @(
        @{ reason = "stale"; short = "再ビルドが必要"; cause = "*更新後に*再ビルドされていません*build.ps1*"; detailShown = $false }
        @{ reason = "contract"; short = "再ビルドが必要"; cause = "*版が、この tebunko と一致しません*"; detailShown = $false }
        @{ reason = "blocked"; short = "Windows がブロック"; cause = "*ブロックしました（0x80131515）*Mark-of-the-Web*IP アドレス*"; detailShown = $true }
        @{ reason = "policy-blocked"; short = "Windows がブロック"; cause = "*WDAC（App Control for Business）*ブロックしました（0x800711C7）*許可*"; detailShown = $true }
        @{ reason = "load-failed"; short = "読み込みエラー"; cause = "*読み込めませんでした*"; detailShown = $true }
        @{ reason = "no-source"; short = "ソースファイルなし"; cause = "*scripts\native\*.cs*見つかりません*"; detailShown = $false }
        @{ reason = "source-unreadable"; short = "ソースファイル読み取り不可"; cause = "*読み取れません（権限・ロック）*"; detailShown = $true }
    ) {
        param ($reason, $short, $cause, $detailShown)
        $view = getNativeStatusView @{ Used = $false; Reason = $reason; Detail = "例外の文"; Placed = $true }
        $view.Text | Should -Be "高速化モジュール: 無効（$short）"
        $lines = @($view.ToolTip -split "`n")
        $lines[0] | Should -BeLike $cause
        $lines[1] | Should -Be "現在は PowerShell のみで動作しています（検索結果は同じで、速度が低下します）。"
        $lines[2] | Should -Be "管理者に連絡してください。"
        # 例外の文は読み込み・ソースの読み取りの失敗のときだけツールチップに出し、記録にはいつも書く
        if ($detailShown) {
            $lines[3] | Should -Be "詳細: 例外の文"
        } else {
            $lines.Count | Should -Be 3
        }
        $view.LogLines[0] | Should -Be "理由: $reason"
        $view.LogLines[1] | Should -Be "詳細: 例外の文"
        $view.LogLines[2] | Should -Be $lines[0]
    }

    It "詳細（例外の文）が無ければ、ツールチップにも記録にも詳細の行を出さない" {
        $view = getNativeStatusView @{ Used = $false; Reason = "load-failed"; Detail = ""; Placed = $true }
        @($view.ToolTip -split "`n").Count | Should -Be 3
        @($view.LogLines).Count | Should -Be 3
        $view.LogLines[0] | Should -Be "理由: load-failed"
        @($view.LogLines | Where-Object { $_ -like "詳細*" }).Count | Should -Be 0
    }
}
