# 高速化モジュールの状態の文言（tebunko\ui\native_view.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\native_view.ps1"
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

Describe "getAboutNativeText" -Tag Unit {
    It "<case>" -TestCases @(
        @{ case = "使っているときは、版（ソースの SHA-256 の先頭 12 文字）を添える"; used = $true; reason = "loaded"; mark = ("0123456789ab" + "c" * 52); expected = "有効（版 0123456789ab）" }
        @{ case = "使っていて版の印が無いときは、版を添えない"; used = $true; reason = "loaded"; mark = ""; expected = "有効" }
        @{ case = "版の印が 12 文字より短いときは、そのまま出す"; used = $true; reason = "loaded"; mark = "abc"; expected = "有効（版 abc）" }
        @{ case = "DLL を置いていない"; used = $false; reason = "no-dll"; mark = ""; expected = "未導入" }
        @{ case = "PowerShell の道に倒す切り替え"; used = $false; reason = "disabled"; mark = ""; expected = "無効（切り替えで無効）" }
        @{ case = "制限言語モード"; used = $false; reason = "language-mode"; mark = ""; expected = "無効（制限言語モード）" }
        @{ case = "単一 .ps1 版"; used = $false; reason = "single-script"; mark = ""; expected = "無効（単一 .ps1 版では使用不可）" }
        @{ case = "版の印が違う"; used = $false; reason = "stale"; mark = ""; expected = "無効（再ビルドが必要）" }
        @{ case = "口の版が違う"; used = $false; reason = "contract"; mark = ""; expected = "無効（再ビルドが必要）" }
        @{ case = "ブロックされている"; used = $false; reason = "blocked"; mark = ""; expected = "無効（Windows がブロック）" }
        @{ case = "アプリケーション制御の方針で止められた"; used = $false; reason = "policy-blocked"; mark = ""; expected = "無効（Windows がブロック）" }
        @{ case = "そのほかの読み込みの失敗"; used = $false; reason = "load-failed"; mark = ""; expected = "無効（読み込みエラー）" }
        @{ case = "ソースが無い"; used = $false; reason = "no-source"; mark = ""; expected = "無効（ソースファイルなし）" }
        @{ case = "ソースを読めない"; used = $false; reason = "source-unreadable"; mark = ""; expected = "無効（ソースファイル読み取り不可）" }
        @{ case = "知らない理由は、理由の名前をそのまま出す"; used = $false; reason = "unknown"; mark = ""; expected = "無効（unknown）" }
    ) {
        param ($case, $used, $reason, $mark, $expected)
        getAboutNativeText @{ Used = $used; Reason = $reason; Detail = "例外の文"; Placed = $true; Mark = $mark } | Should -Be $expected
    }

    It "まだ決まっていない（起動時の裏の仕事が終わっていない）ときは、確認中と出す" {
        getAboutNativeText $null | Should -Be "確認中…"
    }

    It "決める裏の仕事が失敗したときは、不明と出す" {
        getAboutNativeText $null $true | Should -Be "不明（確認に失敗）"
    }
}
