# 「バージョン情報」の表示（tebunko\ui\about_view.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\about_view.ps1"
    # 使えない理由の短い文（getNativeShortReason）は、ステータスバーと共通
    . "${scriptsDir}\tebunko\ui\shell\status_bar_view.ps1"
}

Describe "getAboutView" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "版があれば、その版と先頭7桁のコミットを出す"; info = @{ Tag = "v1.2.3"; Sha = "0123456789abcdef0123456789abcdef01234567" }; version = "v1.2.3"; commit = "0123456" }
        @{ name = '$null（VERSION.txt が無い・形が違う）なら開発版とし、コミットは出さない'; info = $null; version = "開発版"; commit = "" }
    ) {
        $view = getAboutView $info
        $view.Version | Should -Be $version
        $view.Commit | Should -Be $commit
    }
}

Describe "getAboutLinks・testAboutLinkUrl" -Tag Unit {
    It "リンクは GitHub のリポジトリとリリースの 2 つで、どれも https の GitHub のアドレス" {
        $links = @(getAboutLinks)
        ($links | ForEach-Object { $_.Id }) -join "," | Should -Be "GitHubLink,ReleasesLink"
        ($links | ForEach-Object { $_.Url }) -join "," | Should -Be "https://github.com/hsgwa/tebunko,https://github.com/hsgwa/tebunko/releases"
        foreach ($link in $links) { $link.Text | Should -Not -BeNullOrEmpty }
    }

    It "<name>" -TestCases @(
        @{ name = "載せたアドレスは開いてよい"; url = "https://github.com/hsgwa/tebunko/releases"; expected = $true }
        @{ name = "載せていないアドレスは開かない"; url = "https://example.com/"; expected = $false }
        @{ name = "大文字小文字が違うものは開かない"; url = "https://GitHub.com/hsgwa/tebunko"; expected = $false }
        @{ name = "後ろに足したものは開かない"; url = "https://github.com/hsgwa/tebunko/../x"; expected = $false }
        @{ name = "ファイルのパスや実行ファイルは開かない"; url = "C:\Windows\System32\cmd.exe"; expected = $false }
        @{ name = "空は開かない"; url = ""; expected = $false }
        @{ name = "末尾に / を足したものは開かない"; url = "https://github.com/hsgwa/tebunko/"; expected = $false }
        @{ name = "前後に空白があるものは開かない"; url = " https://github.com/hsgwa/tebunko "; expected = $false }
        @{ name = "クエリを付けたものは開かない"; url = "https://github.com/hsgwa/tebunko?x=1"; expected = $false }
    ) {
        testAboutLinkUrl $url | Should -Be $expected
    }
}

Describe "getAboutLicenses" -Tag Unit {
    It "tebunko の MIT と、同梱するアイコンの形（Lucide）の ISC（一部 MIT）を出す" {
        $lines = @(getAboutLicenses)
        $lines.Count | Should -Be 2
        $lines[0] | Should -BeLike "tebunko*MIT*"
        $lines[1] | Should -BeLike "*Lucide*ISC*一部 MIT*"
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

Describe "getAboutView（開発版）" -Tag Unit {
    It "VERSION.txt が無いときは、渡された開発版の情報（タグ・コミット）を添える" {
        $view = getAboutView $null @{ Tag = "v0.5.0"; AtHead = $true; Sha = ("d79f898" + "0" * 33) }
        $view.Version | Should -Be "開発版（v0.5.0・d79f898）"
        $view.Commit | Should -Be ""
    }
}