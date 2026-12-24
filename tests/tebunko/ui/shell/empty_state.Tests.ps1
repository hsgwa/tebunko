# 検索できるものが無いときの空の画面（tebunko\ui\shell\empty_state.ps1）のテスト。
# 画面のコントロールは偽のもの、両方の画面の関数は、呼ばれた順を $script:calls に残す偽のものに差し替える。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState
    . "${scriptsDir}\tebunko\ui\search\search_bar_view.ps1"
    . "${scriptsDir}\tebunko\ui\shell\empty_state.ps1"

    function safe { param ([scriptblock]$block) & $block }
    function getIndexCounts { return $script:counts }
    function getIndexTreeState { return $script:tree }
    function updateNavPane { $script:calls.Add("updateNavPane") }
    function selectScreen { param ($name) $script:calls.Add("selectScreen $name") }
    function newIndex { $script:calls.Add("newIndex") }
    function newImportIndex { $script:calls.Add("newImportIndex") }

    function newFakeButton {
        $button = [pscustomobject]@{ IsEnabled = $true; Handler = $null }
        $button | Add-Member ScriptMethod Add_Click { param ($handler) $this.Handler = $handler }
        return $button
    }
}

Describe "updateEmptyState" -Tag Unit {
    BeforeEach {
        $script:calls = New-Object System.Collections.Generic.List[string]
        $script:ui = @{}
        foreach ($name in "ResultEmptyState", "SearchEmptyHost", "NoIndexPanel", "SearchBarHost") {
            $script:ui[$name] = [pscustomobject]@{ Visibility = $null }
        }
        $script:tree = @{ Loading = $false; ConnectError = "" }
        setJobFlag "Naming" $false
        initEmptyStateState
    }

    It "空の画面を出す間は、検索バーと検索対象の欄を隠し、無くなれば戻す" {
        $script:counts = @{ Folders = 0; Searchable = 0 }
        updateEmptyState
        testSearchEmptyShown | Should -BeTrue
        $ui.ResultEmptyState.Visibility | Should -Be "Visible"
        $ui.SearchEmptyHost.Visibility | Should -Be "Visible"
        $ui.NoIndexPanel.Visibility | Should -Be "Collapsed"
        $ui.SearchBarHost.Visibility | Should -Be "Collapsed"

        # フォルダを追加すると、作成を案内する画面に変わる
        $script:counts = @{ Folders = 1; Searchable = 0 }
        updateEmptyState
        $ui.SearchEmptyHost.Visibility | Should -Be "Collapsed"
        $ui.NoIndexPanel.Visibility | Should -Be "Visible"
        $ui.SearchBarHost.Visibility | Should -Be "Collapsed"

        # 検索できるようになると、元に戻る
        $script:counts = @{ Folders = 1; Searchable = 1 }
        updateEmptyState
        testSearchEmptyShown | Should -BeFalse
        $ui.ResultEmptyState.Visibility | Should -Be "Collapsed"
        $ui.SearchBarHost.Visibility | Should -Be "Visible"
        $script:calls.Count | Should -Be 3 -Because "左の欄は、変わるたびに合わせ直す"
    }

    It "読み直している間（F5）は、出している空の画面をそのまま残す" {
        $script:counts = @{ Folders = 0; Searchable = 0 }
        updateEmptyState
        $script:tree = @{ Loading = $true; ConnectError = "" }
        updateEmptyState
        $ui.SearchEmptyHost.Visibility | Should -Be "Visible"
        $ui.SearchBarHost.Visibility | Should -Be "Collapsed"
    }

    It "インデックス名を割り当てている間は、一覧が空でも出さない" {
        $script:counts = @{ Folders = 0; Searchable = 0 }
        setJobFlag "Naming" $true
        updateEmptyState
        testSearchEmptyShown | Should -BeFalse
    }
}

Describe "空の画面のボタン" -Tag Unit {
    BeforeEach {
        $script:calls = New-Object System.Collections.Generic.List[string]
        $script:ui = @{}
        foreach ($name in "SearchAddFolderButton", "SearchImportIndexButton", "IndexAddFolderButton", "IndexImportIndexButton") {
            $script:ui[$name] = newFakeButton
        }
        registerEmptyStateEvents
    }

    It "検索の画面のボタンは、インデックス管理に切り替えてから始める（<Button>）" -TestCases @(
        @{ Button = "SearchAddFolderButton"; Expected = @("selectScreen IndexTab", "newIndex") }
        @{ Button = "SearchImportIndexButton"; Expected = @("selectScreen IndexTab", "newImportIndex") }
        @{ Button = "IndexAddFolderButton"; Expected = @("newIndex") }
        @{ Button = "IndexImportIndexButton"; Expected = @("newImportIndex") }
    ) {
        param ($Button, $Expected)
        & $ui[$Button].Handler
        @($script:calls) | Should -Be $Expected
    }

    It "押せるかどうかは、2 つの画面で同じにする" {
        setEmptyStateButtonsEnabled $true $false
        $ui.SearchAddFolderButton.IsEnabled | Should -BeTrue
        $ui.IndexAddFolderButton.IsEnabled | Should -BeTrue
        $ui.SearchImportIndexButton.IsEnabled | Should -BeFalse
        $ui.IndexImportIndexButton.IsEnabled | Should -BeFalse
    }

    It "検索とインデックス管理の空の画面は、同じ文とボタンを出す" {
        # 同じ XAML を 2 か所に差す（片方だけを直して食い違わせない）
        $regions = [System.IO.File]::ReadAllText("${scriptsDir}\tebunko\ui\shell\regions.ps1")
        foreach ($slot in "SearchEmptyHost", "IndexGridPlaceholder") {
            $regions | Should -Match ([regex]::Escape("File = `"shell\empty_state.xaml`"; Slot = `"$slot`""))
        }
    }
}
