# ステータスバーの更新中の 1 行と、高速化モジュールを使えないときの知らせの文言（判断層）。文言は ui/native_view.ps1 から引く。画面に触らないため、そのままテストできる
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
    $cause = getNativeCauseText $reason
    if (!$cause) {
        return $hidden
    }
    $short = getNativeShortReason $reason
    $fallback = getNativeFallbackText
    $tooltipLines = @($cause, $fallback, (getNativeContactText))
    # 例外の文は、読み込み・ソースの読み取りの失敗のときだけ見せる（版の印の違いでは、印の値そのものは利用者の役に立たないので記録にだけ書く）
    if ($detail -and $reason -in @("blocked", "policy-blocked", "load-failed", "source-unreadable")) {
        $tooltipLines += "詳細: $detail"
    }
    return @{
        Show = $true
        Text = (getNativeStatusBarText $short)
        ToolTip = ($tooltipLines -join "`n")
        LogLines = @(@("理由: $reason") + @(if ($detail) { "詳細: $detail" }) + @($cause, $fallback))
    }
}
