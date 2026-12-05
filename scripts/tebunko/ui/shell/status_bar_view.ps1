# ステータスバーの更新中の 1 行と、高速化モジュールを使えないときの知らせの文言（判断層）。使えない理由の短い文（getNativeShortReason）はバージョン情報も使う。画面に触らないため、そのままテストできる
# （tests/tebunko/ui/shell/status_bar_view.Tests.ps1）。

function getStatusBarView {
    # ステータスバーの左に出す 1 行を決める。更新中は更新中の行が、いつもの文（直前の操作の結果）に代わる（更新が終われば、いつもの文に戻る）。
    # 長くて切れたときの全文は、画面層が切れているときだけツールチップで見せる（addTrimmedToolTip）。
    #   Source: Indexing（更新中の行）/ Status（直前の操作の結果）/ Empty（出すものが無い）
    param (
        [bool]$indexing,
        [string]$indexingLine,
        [string]$statusText
    )

    if ($indexing) {
        return @{ Source = "Indexing"; Text = $indexingLine }
    }
    if ($statusText) {
        return @{ Source = "Status"; Text = $statusText }
    }
    return @{ Source = "Empty"; Text = "" }
}

function getIndexingStatusLine {
    # 更新中にステータスバーの左に出す 1 行。件数・失敗は更新全体のもの（インデックスごとではない）
    #   例: 更新中: 営業部2025　205 / 455 件（失敗 1 件）・残り約 3 分
    param (
        [string]$name,      # 更新しているインデックスの名前（取れないときは空）
        [int]$processed,
        [int]$total,
        [int]$failed,
        [string]$etaText    # 残り時間の文言（「残り約 3 分」。まだ分からなければ空）
    )

    $head = if ($name) { "更新中: $name" } else { "更新中" }
    if ($total -le 0 -or $processed -le 0) {
        # 1 件も終わっていない間は、件数を出さない
        return "$head　準備しています"
    }
    $text = "$head　$($processed.ToString('N0')) / $($total.ToString('N0')) 件"
    if ($failed -gt 0) {
        $text += "（失敗 $failed 件）"
    }
    if ($etaText) {
        $text += "・$etaText"
    }
    return $text
}

function getNativeShortReason {
    # 高速化モジュールを使えない理由の短い文。ステータスバーの知らせ（getNativeStatusView）と、
    # バージョン情報（ui/about_view.ps1 の getAboutNativeText）の両方がここから取り、言い方をそろえる。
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
        "stale" { return "再ビルドが必要" }
        "contract" { return "再ビルドが必要" }
        "blocked" { return "Windows がブロック" }
        "policy-blocked" { return "Windows がブロック" }
        "load-failed" { return "読み込みエラー" }
        "no-source" { return "ソースファイルなし" }
        "source-unreadable" { return "ソースファイル読み取り不可" }
    }
    return ""
}

function getNativeStatusView {
    # 高速化モジュールを使えないことを、ステータスバーの右に出すか・その文言と、画面エラーの記録に書く行を決める。
    # 出すのは DLL が置いてあるのに使えないときだけ（DLL を置いていない・制限言語モード・単一 .ps1 版・PowerShell の道に倒す切り替えでは出さない）。
    #   status: getNativeCoreStatus の @{ Used; Reason; Detail; Placed; Mark }（Mark はここでは使わない。scripts\tebunko\core\native.ps1）
    # 戻り値: @{ Show; Text（ステータスバーの短い文）; ToolTip（理由と直し方）; LogLines（記録に書く行）}
    param (
        $status
    )

    $hidden = @{ Show = $false; Text = ""; ToolTip = ""; LogLines = @() }
    if ($null -eq $status -or $status.Used -or !$status.Placed) {
        return $hidden
    }
    $reason = [string]$status.Reason
    $detail = [string]$status.Detail
    $rebuild = "管理者が scripts\native\build.ps1 で再ビルドすると有効になります。"
    switch ($reason) {
        "stale" { $cause = "tebunko の更新後に、高速化モジュールが再ビルドされていません。$rebuild" }
        "contract" { $cause = "高速化モジュールの版が、この tebunko と一致しません。$rebuild" }
        "blocked" {
            $cause = "Windows が高速化モジュールの読み込みをブロックしました（0x80131515）。インターネットから取得した印（Mark-of-the-Web）が付いているか、IP アドレスで指定した共有フォルダに置かれている可能性があります。"
        }
        "policy-blocked" {
            $cause = "Windows のアプリケーション制御（App Control for Business・WDAC）の方針が、高速化モジュールの読み込みをブロックしました（0x800711C7）。使うには、方針で scripts\native のフォルダか DLL を許可する必要があります。"
        }
        "load-failed" { $cause = "高速化モジュールを読み込めませんでした。ファイルの破損、または別の環境向けのビルドの可能性があります。$rebuild" }
        "no-source" { $cause = "高速化モジュールの版の確認に使う C# のソースファイル（scripts\native\*.cs）が見つかりません。配布物を展開し直してください。" }
        "source-unreadable" { $cause = "高速化モジュールの版の確認に使う C# のソースファイル（scripts\native\*.cs）を読み取れません（権限・ロック）。" }
        default { return $hidden }
    }
    $short = getNativeShortReason $reason
    $fallback = "現在は PowerShell のみで動作しています（検索結果は同じで、速度が低下します）。"
    $tooltipLines = @($cause, $fallback, "管理者に連絡してください。")
    # 例外の文は、読み込み・ソースの読み取りの失敗のときだけ見せる（版の印の違いでは、印の値そのものは利用者の役に立たないので記録にだけ書く）
    if ($detail -and $reason -in @("blocked", "policy-blocked", "load-failed", "source-unreadable")) {
        $tooltipLines += "詳細: $detail"
    }
    return @{
        Show = $true
        Text = "高速化モジュール: 無効（$short）"
        ToolTip = ($tooltipLines -join "`n")
        LogLines = @(@("理由: $reason") + @(if ($detail) { "詳細: $detail" }) + @($cause, $fallback))
    }
}
