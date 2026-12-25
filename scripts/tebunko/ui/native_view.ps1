# 高速化モジュール（DLL）の状態の文言（判断層）。画面に出す文は、ステータスバーの短い文・ツールチップの原因の文・
# バージョン情報の「高速化モジュール：」の行のどれも、ここから取る（言い方をそろえるため、1 か所にまとめる）。
# 何を出すか・出すかどうかの判定は、ステータスバーが ui/shell/status_bar_view.ps1 の getNativeStatusView、
# バージョン情報がこのファイルの getAboutNativeText。画面に触らないため、そのままテストできる（tests/tebunko/ui/native_view.Tests.ps1）。

function getNativeShortReason {
    # 高速化モジュールを使えない理由の短い文。ステータスバーの知らせとバージョン情報の両方がここから取る。
    #   reason: getNativeCoreStatus の Reason。使えない理由でなければ（loaded・no-dll・知らない理由）空文字
    param (
        [string]$reason
    )

    # 「無効（<短い理由>）」の形で出すので、短い名詞の形にする
    switch ($reason) {
        # テストと調べ物のための切り替え（setNativeCoreEnabled）。利用者が変えられる設定は無い
        "disabled" { return "切り替えで無効" }
        "language-mode" { return "制限言語モード" }
        "single-script" { return "単一 .ps1 版では使用不可" }
        "stale" { return "版の不一致" }
        "contract" { return "版の不一致" }
        "blocked" { return "Windows がブロック" }
        "policy-blocked" { return "Windows がブロック" }
        "load-failed" { return "読み込みエラー" }
        "no-source" { return "ソースファイルなし" }
        "source-unreadable" { return "ソースファイル読み取り不可" }
    }
    return ""
}

function getNativeCauseText {
    # ツールチップの先頭に出す、使えない原因の文（画面エラーの記録にも同じ文を書く）。
    #   reason: getNativeCoreStatus の Reason。ステータスバーで知らせる理由でなければ（知らない理由を含む）空文字
    param (
        [string]$reason
    )

    # DLL は公式の zip・インストーラーに入っているので、直し方は配布物の入れ直しを先に書く。ビルドし直すのは、自分でビルドした DLL を置いた人だけ
    $reinstall = "tebunko をすべて閉じてから、zip を新しいフォルダに展開し直すか、インストーラーを実行し直してください。自分でビルドした DLL の場合は、scripts\native\build.ps1 でビルドし直してください。"
    switch ($reason) {
        "stale" { return "高速化モジュールが、この tebunko と別の版のものです。前の版のファイルが残っている可能性があります。$reinstall" }
        "contract" { return "高速化モジュールの版が、この tebunko と一致しません。$reinstall" }
        "blocked" {
            return "Windows が高速化モジュールの読み込みをブロックしました（0x80131515）。インターネットから取得した印（Mark-of-the-Web）が付いているか、IP アドレスで指定した共有フォルダに置かれている可能性があります。"
        }
        "policy-blocked" {
            return "Windows の WDAC（App Control for Business）の方針が、高速化モジュールの読み込みをブロックしました（0x800711C7）。使うには、方針で scripts\native のフォルダか DLL を許可する必要があります。"
        }
        "load-failed" { return "高速化モジュールを読み込めませんでした。ファイルの破損、または別の環境向けのビルドの可能性があります。$reinstall" }
        "no-source" { return "高速化モジュールの版の確認に使う C# のソースファイル（scripts\native\*.cs）が見つかりません。配布物を展開し直してください。" }
        "source-unreadable" { return "高速化モジュールの版の確認に使う C# のソースファイル（scripts\native\*.cs）を読み取れません（権限・ロック）。" }
    }
    return ""
}

function getNativeFallbackText {
    # 原因の文の次に出す、使えないときの動作の文
    return "現在は PowerShell のみで動作しています（検索結果は同じで、速度が低下します）。"
}

function getNativeContactText {
    # ツールチップの終わりに出す、連絡先の文
    return "社内で配布された tebunko の場合は、管理者に連絡してください。"
}

function getNativeStatusBarText {
    # ステータスバーの右に出す短い文
    #   short: getNativeShortReason の結果
    param (
        [string]$short
    )

    return "高速化モジュール: 無効（$short）"
}

function getAboutNativeText {
    # 高速化モジュールの状態の 1 行（ダイアログの「高速化モジュール：」の右）。使っているときも、使えないときも出す。
    #   status: getNativeCoreStatus の @{ Used; Reason; Detail; Placed; Mark }（scripts\tebunko\core\native.ps1）。
    #           $null はまだ決まっていない（起動時の裏の仕事が終わっていない）
    #   failed: 決める裏の仕事そのものが失敗した
    param (
        $status,
        [bool]$failed = $false
    )

    if ($failed) {
        return "不明（確認に失敗）"
    }
    if ($null -eq $status) {
        return "確認中…"
    }
    if ($status.Used) {
        $mark = [string]$status.Mark
        if ($mark -eq "") {
            return "有効"
        }
        # 版はソースの SHA-256 の先頭 12 文字（scripts\native\build.ps1 が DLL に書く印と同じもの）
        return "有効（版 $($mark.Substring(0, [Math]::Min(12, $mark.Length)))）"
    }
    $reason = [string]$status.Reason
    if ($reason -eq "no-dll") {
        return "未導入"
    }
    # 無効の理由の短い文は、ステータスバーの知らせと同じ関数から取る。知らない理由は名前をそのまま出す
    $short = getNativeShortReason $reason
    if (!$short) {
        $short = $reason
    }
    return "無効（$short）"
}
