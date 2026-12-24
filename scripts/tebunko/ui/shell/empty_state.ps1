# 検索できるものが無いときの空の画面（画面層・枠の領域。関数だけ）。shell\screens.ps1 が読み込み、init → register の順に呼ぶ。
# 検索の画面とインデックス管理の画面は互いを呼べないため、両方の状態を集めて出し分けるのと、
# 検索の画面からインデックス管理の操作を始めるのは、枠のここで行う。何を出すかは判断層（getSearchEmptyState）が決める。

function initEmptyStateState {
    $script:searchEmptyState = ""   # 検索の画面に出している空の画面の種類（getSearchEmptyState の値。出していなければ空）
}

function registerEmptyStateEvents {
    $ui.SearchAddFolderButton.Add_Click({ safe { startFromSearchEmptyState "AddFolder" } })
    $ui.SearchImportIndexButton.Add_Click({ safe { startFromSearchEmptyState "ImportIndex" } })
    $ui.IndexAddFolderButton.Add_Click({ safe { newIndex } })
    $ui.IndexImportIndexButton.Add_Click({ safe { newImportIndex } })
}

function testSearchEmptyShown {
    # 検索の画面に空の画面を出しているか（出している間は、検索バーと検索対象の欄を隠す）
    return ($script:searchEmptyState -ne "")
}

function updateEmptyState {
    # 検索の画面の空の画面を、いまの登録・検索できるもの・読み込みの状態に合わせる。
    # 検索対象の表示（updateSearchTarget）と、インデックスの一覧（updateIndexListView）が変わったときに呼ぶ
    $counts = getIndexCounts
    $tree = getIndexTreeState
    $loading = $tree.Loading -or (testJobFlag "Naming")   # 名前を割り当てている間は、一覧が一時的に空になる
    $script:searchEmptyState = getSearchEmptyState $counts.Folders $counts.Searchable $loading $tree.ConnectError $script:searchEmptyState

    $shown = testSearchEmptyShown
    $ui.ResultEmptyState.Visibility = if ($shown) { "Visible" } else { "Collapsed" }
    $ui.SearchEmptyHost.Visibility = if ($script:searchEmptyState -eq "NoFolder") { "Visible" } else { "Collapsed" }
    $ui.NoIndexPanel.Visibility = if ($script:searchEmptyState -eq "NoIndex") { "Visible" } else { "Collapsed" }
    $ui.SearchBarHost.Visibility = if ($shown) { "Collapsed" } else { "Visible" }
    updateNavPane
}

function setEmptyStateButtonsEnabled {
    # 空の画面のボタンの可否。上の［＋ フォルダを追加］・［インポート…］と同じにする（updateIndexingButton が決める）
    param (
        [bool]$addFolder,
        [bool]$importIndex
    )

    foreach ($prefix in @("Search", "Index")) {
        $ui["${prefix}AddFolderButton"].IsEnabled = $addFolder
        $ui["${prefix}ImportIndexButton"].IsEnabled = $importIndex
    }
}

function startFromSearchEmptyState {
    # 検索の空の画面のボタン。追加・インポートのあとの表示はインデックス管理にあるので、先に切り替える
    param (
        [string]$action
    )

    selectScreen "IndexTab"
    if ($action -eq "ImportIndex") {
        newImportIndex
    } else {
        newIndex
    }
}
