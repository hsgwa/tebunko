# ステータスバーの更新中の 1 行と、速くする部品（DLL）を使えないときの知らせの文言（判断層）。画面に触らないため、そのままテストできる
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

function getNativeStatusView {
    # 速くする部品（DLL）を使えないことを、ステータスバーの右に出すか・その文言と、画面エラーの記録に書く行を決める。
    # 出すのは DLL が置いてあるのに使えないときだけ（DLL を置いていない・制限言語モード・単一 .ps1 版・PowerShell の道に倒す切り替えでは出さない）。
    #   status: getNativeCoreStatus の @{ Used; Reason; Detail; Placed }（scripts\tebunko\core\native.ps1）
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
    $rebuild = "管理者が scripts\native\build.ps1 でビルドし直すと使えるようになります。"
    switch ($reason) {
        "stale" { $short = "ビルドし直しが要ります"; $cause = "tebunko の版が変わった後に、DLL をビルドし直していません。$rebuild" }
        "contract" { $short = "ビルドし直しが要ります"; $cause = "DLL の版が、この tebunko と合いません。$rebuild" }
        "blocked" {
            $short = "読み込みを止められています"
            $cause = "Windows が DLL の読み込みを断りました（0x80131515）。インターネットから来た印（Mark-of-the-Web）が付いているか、IP アドレスで指した共有フォルダに置いていると起きます。"
        }
        "load-failed" { $short = "読み込めません"; $cause = "DLL を読み込めませんでした。壊れているか、別の PC 向けのものかもしれません。$rebuild" }
        "no-source" { $short = "ソースがありません"; $cause = "DLL の版を確かめる C# のソース（scripts\native\*.cs）がありません。配布物を展開し直してください。" }
        "source-unreadable" { $short = "ソースを読めません"; $cause = "DLL の版を確かめる C# のソース（scripts\native\*.cs）を読めません（権限・ロック）。" }
        default { return $hidden }
    }
    $fallback = "今は PowerShell だけで動いています（検索の結果は同じで、遅くなります）。"
    $tooltipLines = @($cause, $fallback, "管理者に知らせてください。")
    # 例外の文は、読み込み・ソースの読み取りの失敗のときだけ見せる（版の印の違いでは、印の値そのものは利用者の役に立たないので記録にだけ書く）
    if ($detail -and $reason -in @("blocked", "load-failed", "source-unreadable")) {
        $tooltipLines += "詳しく: $detail"
    }
    return @{
        Show = $true
        Text = "速くする部品（DLL）を使えません: $short"
        ToolTip = ($tooltipLines -join "`n")
        LogLines = @(@("理由: $reason") + @(if ($detail) { "詳しく: $detail" }) + @($cause, $fallback))
    }
}
