# ステータスバーの 1 行（画面層）。gui_main.ps1 が読み込む。
# 更新中だけ、左に「更新中: <インデックス名>　205 / 455 件（失敗 1 件）・残り約 3 分」を出し、いつもの文（StatusText）は隠す。
# 件数は更新全体の進み（getIndexingProgress）、残り時間は［インデックス管理］の進み表示と同じ値（$script:indexingView）を読む。
# 右の端には、高速化モジュールが置いてあるのに使えないときだけ、その知らせを出す（startNativeStatusCheck）。
# 何をいつ出すかは判断層（getStatusBarView・getIndexingStatusLine・getNativeStatusView）。文が長くて切れたときは、切れているときだけツールチップで全文を見せる。

addTrimmedToolTip $ui.StatusText
addTrimmedToolTip $ui.IndexingStatusText

function updateIndexingStatusLine {
    $line = ""
    if (isIndexing) {
        # 名前・件数・残り時間は、更新の進みの更新が値で持つ $script:indexingView から読む（最初の進みが来るまでは名前・残り時間なし）
        $view = $script:indexingView
        if ($null -eq $view) {
            $progress = getIndexingProgress
            $view = @{ Name = ""; Processed = $progress.Processed; Total = $progress.Processed + $progress.Remaining; Failed = $progress.Failed; Eta = "" }
        }
        $line = getIndexingStatusLine ([string]$view.Name) $view.Processed $view.Total $view.Failed ([string]$view.Eta)
    }
    $statusView = getStatusBarView (isIndexing) $line ([string]$ui.StatusText.Text)
    if ($statusView.Source -ne "Indexing") {
        $ui.IndexingStatusText.Visibility = "Collapsed"
        $ui.StatusText.Visibility = "Visible"
        return
    }
    $ui.IndexingStatusText.Text = $statusView.Text
    $ui.IndexingStatusText.Visibility = "Visible"
    $ui.StatusText.Visibility = "Hidden"
}

function startNativeStatusCheck {
    # 高速化モジュールを使えるかを、起動時の読み込みの終わりに裏の仕事で決める（ソースのハッシュ・DLL の読み込みを画面のスレッドでしない。
    # ツールのフォルダが共有にあるときは、ネットワークを調べる列で行う）。置いてあるのに使えないときだけ、ステータスバーの右に出して記録に残す。
    # 結果はバージョン情報にも渡す（ui/about_dialog.ps1 の setAboutNativeStatus。決めるのはこの 1 か所だけ）
    # 決めた結果は画面のスレッドでも使う（結果の表の見出し分け。ui/result_list.ps1 の newResultGrouping）ので、渡す形にして受け取る
    startJob {
        @{ Status = getNativeCoreStatus; Core = exportNativeCoreState }
    } @() {
        param ($output, $errorText)
        if ($errorText) {
            # 決める仕事そのものが失敗した（DLL を使うかは分からない）。ステータスバーには出さない
            # （例外は、裏の仕事の列が型・場所・スタックつきで記録に残す。startJob）
            setAboutNativeStatus $null $true
            return
        }
        if ($null -ne $output -and @($output).Count -gt 0) {
            importNativeCoreState $output[0].Core
            setAboutNativeStatus $output[0].Status
            showNativeStatus $output[0].Status
        } else {
            # 結果が返らなかった（決められなかった）。バージョン情報が「確認中…」のまま残らないようにする
            setAboutNativeStatus $null $true
        }
    } (getWorkspaceJobQueue @(${rootDir}))
}

function showNativeStatus {
    # getNativeCoreStatus の結果を、ステータスバーの右の 1 語と画面エラーの記録（gui_error_log.txt）に出す。出すかと文言は getNativeStatusView
    param (
        $status
    )

    $view = getNativeStatusView $status
    if (!$view.Show) {
        $ui.NativeStatusText.Visibility = "Collapsed"
        return
    }
    $ui.NativeStatusText.Text = $view.Text
    $ui.NativeStatusText.ToolTip = $view.ToolTip
    $ui.NativeStatusText.Visibility = "Visible"
    writeErrorLog "高速化モジュールが無効です（起動時）" $null $view.LogLines -kind 注意
}

$script:statusLineTimer = newTimer 1000 { safeQuiet { updateIndexingStatusLine } }
$script:statusLineTimer.Start()
