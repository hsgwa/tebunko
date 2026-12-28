# ナビ（左の欄）と画面の切り替え（画面層）。gui_main.ps1 が読み込む。
# 画面は、ナビの項目（SearchTab・IndexTab・SettingsTab）の名前で呼ぶ。ナビのクリック・キー操作・ほかの画面からの切り替えは、
# すべて selectScreen を通す（ナビの部品から直に中身を差し替えない）。
# 画面の中身は起動のときに読み込んで $script:screenContents に持ち、選んだものを ContentHost に差す。

$script:currentScreen = $null

function getCurrentScreen {
    # いま出している画面の名前（まだ選んでいなければ $null）
    return $script:currentScreen
}

function selectScreen {
    param (
        [string]$name
    )

    if (!(isScreenName $name) -or $script:currentScreen -eq $name) {
        return
    }
    $script:currentScreen = $name
    $ui.ContentHost.Content = $script:screenContents[$name]
    $ui.ContentHost.Margin = getScreenMargin $name
    updateNavPane
    # 登録のフォルダ数・ファイルの合計は、インデックス管理の画面のときだけ、窓の下のステータスバーに出す
    $ui.IndexFooterFolders.Visibility = if ($name -eq "IndexTab") { "Visible" } else { "Collapsed" }
    $ui.IndexFooterFiles.Visibility = $ui.IndexFooterFolders.Visibility
    if ($ui.NavList.SelectedItem -ne $ui[$name]) {
        $ui.NavList.SelectedItem = $ui[$name]
    }
    # 起動時の読み込み（loadStartupData）が済むまでは、切り替えたときの読み直しをしない
    # （起動時の画面を選んだときにも呼ばれ、同じ読み込みが重なるため）
    if (!$script:startupLoaded) {
        return
    }
    safe {
        if ($name -eq "IndexTab") {
            refreshIndexingState
        }
    }
}

function updateNavPane {
    # 左の欄の検索対象のツリーは、検索の画面のときだけ出す。検索できるものが無く、空の画面を出している間は隠す（empty_state.ps1）
    $ui.NavPaneHost.Visibility = if ($script:currentScreen -eq "SearchTab" -and !(testSearchEmptyShown)) { "Visible" } else { "Collapsed" }
}

# キー操作の振り分け（getShortcutAction が決めた動作を実行する）。キーを受けたら $true（呼び出し側が Handled にする）、
# 何もしなければ $false を返す。窓の PreviewKeyDown から呼ぶ
function invokeShortcutAction {
    param (
        $action
    )

    switch ($action.Action) {
        "FocusSearchWord" {
            selectScreen $action.Screen
            if (testSearchEmptyShown) { return $true }   # 検索バーを隠しているので、画面を切り替えるだけにする
            # 切り替えた直後は、検索の画面がまだ表示の木に入っていないことがあるため、配置を済ませてからフォーカスする
            $ui.ContentHost.UpdateLayout()
            $ui.WordBox.Focus() | Out-Null
            $ui.WordBox.SelectAll()
            return $true
        }
        "FocusFilter" {
            selectScreen $action.Screen
            if ((testSearchEmptyShown) -or (testNoResultShown)) { return $true }   # 絞り込みの欄を隠しているので、画面を切り替えるだけにする
            $ui.ContentHost.UpdateLayout()
            $ui.FilterBox.Focus() | Out-Null
            return $true
        }
        "SwitchScreen" {
            # Ctrl+Tab・Ctrl+Shift+Tab: ナビの項目を順に切り替える
            selectScreen $action.Screen
            return $true
        }
        "Refresh" {
            if (!(testIndexReadAllowed (testJobFlag "Moving"))) {
                return $true
            }
            safe {
                refreshIndexingState
                refreshIndexSummary
                loadIndexTree
            }
            return $true
        }
        "CancelSearch" {
            # 検索中だけ止める（検索中でなければキーを渡す）
            if ($script:search) {
                cancelSearch
                return $true
            }
        }
    }
    return $false
}

$ui.NavList.Add_SelectionChanged({
    param ($sender, $e)
    # 中の項目の選択変更だけを扱う
    $item = $sender.SelectedItem
    if ($null -ne $item) {
        selectScreen $item.Name
    }
})
