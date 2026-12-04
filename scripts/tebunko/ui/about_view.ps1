# 「バージョン情報」ダイアログ（ナビ下の「バージョン情報」）に出す文字列の組み立て（判断層）。
# scripts/shared/core/version.ps1 の readVersionFile の結果から、画面に出す版・コミットの文字列を決める。
# 速くする部品（DLL）の状態の文（getAboutNativeText）もここで決める。
# 画面に触らないため、そのままテストできる（tests/tebunko/ui/about_view.Tests.ps1）。

function getAboutView {
    # 版・コミットの表示: @{ Version; Commit（出さないときは空） }
    #   versionInfo: readVersionFile の戻り値（$null なら開発中に git から直接起動したときの表示にする）
    #   devInfo: readDevVersion の戻り値（versionInfo が $null のとき、「開発版」にタグ・コミットを添える。省くと「開発版」だけ）
    param (
        $versionInfo,
        $devInfo = $null
    )

    return getVersionLabel $versionInfo $devInfo
}

${aboutRepositoryUrl} = "https://github.com/hsgwa/tebunko"  # 公開のリポジトリ

function getAboutLinks {
    # ダイアログに出すリンク: @{ Id（ボタンの名前）; Text; Url } の配列。ブラウザで開けるのは、ここに載せた 2 つだけ
    return @(
        @{ Id = "GitHubLink"; Text = "GitHub"; Url = ${aboutRepositoryUrl} }
        @{ Id = "ReleasesLink"; Text = "リリース"; Url = "${aboutRepositoryUrl}/releases" })
}

function testAboutLinkUrl {
    # 開いてよいアドレスか（getAboutLinks に載せたものと、一字一句同じ）
    param (
        [string]$url
    )

    return @(getAboutLinks | Where-Object { $_.Url -ceq $url }).Count -gt 0
}

function getAboutNativeText {
    # 速くする部品（DLL）の状態の 1 行（ダイアログの「速くする部品（DLL）：」の右）。使っているときも、使えないときも出す。
    # 使えない理由の言い方は、ステータスバーの知らせ（DLL が置いてあるのに使えないとき）とそろえる。
    #   status: getNativeCoreStatus の @{ Used; Reason; Detail; Placed; Mark }（scripts\tebunko\core\native.ps1）。
    #           $null はまだ決まっていない（起動時の裏の仕事が終わっていない）
    #   failed: 決める裏の仕事そのものが失敗した
    param (
        $status,
        [bool]$failed = $false
    )

    if ($failed) {
        return "分かりません（調べられませんでした）"
    }
    if ($null -eq $status) {
        return "調べています…"
    }
    if ($status.Used) {
        $mark = [string]$status.Mark
        if ($mark -eq "") {
            return "使っています"
        }
        # 版はソースの SHA-256 の先頭 12 文字（scripts\native\build.ps1 が DLL に書く印と同じもの）
        return "使っています（版 $($mark.Substring(0, [Math]::Min(12, $mark.Length)))）"
    }
    $reason = [string]$status.Reason
    switch ($reason) {
        "no-dll" { return "置いていません" }
        "disabled" { return "使っていません（PowerShell だけで動かす切り替え）" }
        "language-mode" { return "使えません（制限言語モードのため）" }
        "single-script" { return "使えません（単一 .ps1 版のため）" }
        "stale" { return "使えません（ビルドし直しが要ります）" }
        "contract" { return "使えません（ビルドし直しが要ります）" }
        "blocked" { return "使えません（読み込みを止められています）" }
        "load-failed" { return "使えません（読み込めません）" }
        "no-source" { return "使えません（ソースがありません）" }
        "source-unreadable" { return "使えません（ソースを読めません）" }
    }
    return "使えません（$reason）"
}

function getAboutLicenses {
    # ダイアログに出すライセンス: 1 行ずつの文字の配列（tebunko 自身と、同梱するアイコンの形）
    return @(
        "tebunko：MIT ライセンス"
        "アイコンの形（Lucide）：ISC ライセンス（一部 MIT）")
}
