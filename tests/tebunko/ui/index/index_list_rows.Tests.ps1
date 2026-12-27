# インデックス一覧の行の置き直し（tebunko\ui\index\index_list.ps1 の updateIndexingButton・updateIndexRowsProgress・updateIndexListView など）のテスト。
# 画面は偽物にする。置き直す回数を数えて、変わらないときは行に触らないことを確かめる。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState   # 仕事の旗の入れ物（どれも下りた状態）
    . "${scriptsDir}\shared\ui\types.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_types.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_detail_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"

    $script:calls = New-Object System.Collections.Generic.List[string]
    function updateIndexFooter { }
    function updateIndexDetailPanel { param ([object[]]$checkedItems) $script:calls.Add("updateIndexDetailPanel") }
    function refreshFolderStatus { }
    function refreshIndexingState { }
    function updateIndexSourceFile { }
    function saveTargets { param ([switch]$Quiet) }
    function setStatus { param ([string]$text) }
    function getIndexAddedStatus { param ($name) "" }
    function refreshLeftoverIndexes { }
    function testIndexSubfoldersPending { param ($a, $b) $false }
    function testIndexItemTextExcludesPending { param ($item) $false }
    function loadTheme { @{} }
    function getTargetFolders { @() }
    function getTargetsKey { param ($folders) "" }
    function newFolderItem {
        param ([string]$path, [bool]$enabled, [string]$name, [bool]$subfolders = $true, [bool]$ingestedSubfolders = $true)
        $item = [FolderItem]::new(); $item.Path = $path; $item.Enabled = $enabled; $item.Name = $name; $item
    }

    # 画面の型を使うファイルは読み込まず、必要な関数だけを取り出す（dot-source は、この場の scope で行う）
    foreach ($source in @(
            @{ File = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Names = @("isIndexing", "isIndexingOrPreparing", "getCurrentIndexJobBlocker", "testIndexInRound", "testIndexExporting", "getIndexRowActionsKey", "setIndexRowActions", "resolveIndexCheckedItems", "updateIndexSelectionView", "updateIndexRowsProgress", "updateIndexListView", "fillTargetItems", "applyIndexStats", "setExportingRows", "toggleAllIndexRows") }
            @{ File = "${scriptsDir}\tebunko\ui\index\index_detail.ps1"; Names = @("updateIndexingButton", "getIndexingRatio", "setIndexDetailEditable", "setIndexTextExtChangeable") }
            @{ File = "${scriptsDir}\tebunko\ui\index\index_store.ps1"; Names = @("addIndexItem") }
        )) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($source.File, [ref]$null, [ref]$null)
        foreach ($functionName in $source.Names) {
            $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $functionName }, $true)
            . ([scriptblock]::Create($node.Extent.Text))
        }
    }

    # 画面のスレッドの分割（startUiWork ほか）。タイマーは偽物で、結果を見る前に completeUiWork で終わらせる
    . "$PSScriptRoot\..\..\..\helpers\ui_work.ps1"
    function updateIndexingResume { }
    function updateIndexTabBadge { }
    function updateEmptyState { $script:emptyStateUpdates++ }
    function setEmptyStateButtonsEnabled { param ($addFolder, $importIndex) $script:emptyButtons = "$addFolder/$importIndex" }
    function syncIngestedSubfolders { }
    function syncIndexTextExtensions { }

    function newFakeUi {
        $ui = @{}
        foreach ($name in @("IndexingButton", "IndexingHint", "NewIndexButton", "IndexDetailPathButton", "IndexDetailName", "IndexDetailPath", "IndexDetailSubfolders", "ChangeIndexTextExtensionsButton", "RowMenuUpdate", "RowMenuOpenFolder", "ExportIndexButton", "RemoveIndexButton", "ActionsButton", "ActionUpdate", "ActionExport", "ActionImport", "ActionDelete", "SelectionCountText", "SelectAllCheckBox", "IndexGridPlaceholder", "IndexListHeader", "IndexListTable", "IndexDetailHost", "IndexSplitter", "IndexingProgress")) {
            $ui[$name] = [pscustomobject]@{ Content = $null; IsEnabled = $true; ToolTip = $null; Text = $null; Visibility = $null; IsChecked = $null; IsIndeterminate = $false; Value = 0.0 }
        }
        $ui.IndexGrid = [pscustomobject]@{ SelectedItem = $null; ItemsSource = $null }
        $ui.IndexDetailRow = [pscustomobject]@{ Height = $null; MinHeight = 0 }
        return $ui
    }

    function newFakeRow {
        # SetRowActions・SetIndexProgress を数える偽物の行
        param ([string]$name, [string]$level = "Ok", [bool]$enabled = $true)
        $row = [pscustomobject]@{ Name = $name; IndexLevel = $level; Enabled = $enabled; Checked = $false; IndexSub = "旧"; IndexPercent = -1.0; IndexText = "旧"; FailedCount = 0; PendingCount = 0; Subfolders = $true; IngestedSubfolders = $true; RowActionCalls = 0; ProgressCalls = 0 }
        $row | Add-Member ScriptMethod SetRowActions { param ($action, $updateEnabled) $this.RowActionCalls++ }
        $row | Add-Member ScriptMethod SetIndexProgress { param ($sub, $percent) $this.ProgressCalls++; $this.IndexSub = $sub; $this.IndexPercent = $percent }
        $row | Add-Member ScriptMethod SetStats { param ($a, $b, $c) }
        $row | Add-Member ScriptMethod SetIndexState { param ($text, $toolTip, $level, $sub, $percent) }
        return $row
    }
}

Describe "行のボタンの置き直し" -Tag Unit {
    BeforeEach {
        $script:ui = newFakeUi
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        $script:exportingNames = @()
        $script:indexingSession = $null
        $script:indexingState = $null
        setJobFlag "IndexStore" $false; setJobFlag "Archive" $false; setJobFlag "Naming" $false; setJobFlag "Moving" $false; setJobFlag "Preparing" $false
        $script:indexRowsVersion = 0
        $script:indexRowActionsKey = $null
        $script:targetItems.Add((newFakeRow "営業"))
        $script:targetItems.Add((newFakeRow "技術"))
        Mock getIndexCheckedItems { @() }
    }

    It "動いている処理・エクスポート中の名前・行が前回と同じなら、updateIndexingButton は行の SetRowActions を呼ばない" {
        updateIndexingButton
        $script:targetItems[0].RowActionCalls | Should -Be 1
        $script:targetItems[1].RowActionCalls | Should -Be 1

        updateIndexingButton

        $script:targetItems[0].RowActionCalls | Should -Be 1
        $script:targetItems[1].RowActionCalls | Should -Be 1
    }

    It "空の画面のボタンは、ほかの処理が動いている間は押せない" {
        updateIndexingButton
        $script:emptyButtons | Should -Be "True/True"

        setJobFlag "IndexStore" $true
        updateIndexingButton
        $script:emptyButtons | Should -Be "False/False"
    }

    It "<case> が変わったら、全行に呼ぶ" -TestCases @(
        @{ case = "動いている処理"; change = { setJobFlag "IndexStore" $true } }
        @{ case = "エクスポート中の名前"; change = { $script:exportingNames = @("営業") } }
    ) {
        updateIndexingButton
        & $change

        updateIndexingButton

        $script:targetItems[0].RowActionCalls | Should -Be 2
        $script:targetItems[1].RowActionCalls | Should -Be 2
    }

    It "行を足したら、動いている処理が同じでも、新しい行に SetRowActions を呼び、ボタンの値が getIndexRowActions の値になる" {
        $script:ui.IndexGrid | Add-Member ScriptMethod ScrollIntoView { param ($i) }
        $script:indexingState = $null
        Mock updateIndexListView { }
        updateIndexingButton

        addIndexItem "C:\共有\営業部" "総務"
        $newItem = $script:targetItems[2]
        $newItem.IndexLevel = "Ok"
        updateIndexingButton

        $expected = getIndexRowActions "Ok" "" $false
        $newItem.RowAction | Should -Be $expected.Action
        $newItem.RowUpdateEnabled | Should -Be $expected.UpdateEnabled
        $script:indexRowsVersion | Should -Be 1
    }

    It "fillTargetItems で行を置き換えたら（数が同じでも）、次の updateIndexingButton で新しい行に呼ぶ" {
        $script:targetItems.Clear()
        $first = newFakeRow "営業"
        $script:targetItems.Add($first)
        Mock updateIndexListView { }
        updateIndexingButton
        $first.RowActionCalls | Should -Be 1
        Mock getTargetFolders { @() }
        Mock newFolderItem { newFakeRow $name }

        fillTargetItems @([pscustomobject]@{ Name = "営業"; Path = "C:\共有\営業部"; Enabled = $true; Subfolders = $true }) @()
        $replaced = $script:targetItems[0]
        updateIndexingButton

        $replaced | Should -Not -Be $first
        $replaced.RowActionCalls | Should -Be 1
    }

    It "SetRowActions は同じ値なら通知しない" {
        $item = [FolderItem]::new()
        $names = New-Object System.Collections.Generic.List[string]
        $item.add_PropertyChanged([System.ComponentModel.PropertyChangedEventHandler]{ param($sender, $e) $names.Add($e.PropertyName) }.GetNewClosure())
        $item.SetRowActions("Stop", $true)
        $item.SetRowActions("Stop", $true)
        @($names) | Should -Be @("RowAction", "RowUpdateEnabled")
    }

    It "setIndexRowActions は、blocker を渡せば求めず、省けば求める" {
        $item = newFakeRow "営業"
        Mock getCurrentIndexJobBlocker { "" }

        setIndexRowActions $item "indexing"
        Should -Invoke getCurrentIndexJobBlocker -Times 0

        setIndexRowActions $item
        Should -Invoke getCurrentIndexJobBlocker -Times 1
    }
}

Describe "updateIndexRowsProgress" -Tag Unit {
    BeforeEach {
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        $script:indexingOnlyNames = @()
        $script:indexRowsPercent = $null
        $script:run1 = newFakeRow "営業" "Run"
        $script:run2 = newFakeRow "技術" "Run"
        $script:idle = newFakeRow "総務" "Ok"
        foreach ($row in @($script:run1, $script:run2, $script:idle)) { $script:targetItems.Add($row) }
        $script:ratio = 0.45
        Mock getIndexingRatio { $script:ratio }
        Mock getIndexRowView { @{ Sub = "$([int]($ratio * 100))%"; Percent = [int]($ratio * 100) } }
        Mock updateIndexDetailPanel { }
    }

    It "割合が同じ 2 回目は、行の文言を求めず、行に置かない" {
        updateIndexRowsProgress
        updateIndexRowsProgress

        Should -Invoke getIndexRowView -Times 1 -Exactly
        $script:run1.ProgressCalls | Should -Be 1
    }

    It "割合が変わったら、文言は 4 回以下で求め、更新中の行の補足と棒だけを置く（更新中でない行は変えない）" {
        updateIndexRowsProgress
        $script:ratio = 0.5

        updateIndexRowsProgress

        Should -Invoke getIndexRowView -Times 2 -Exactly
        $script:run1.IndexSub | Should -Be "50%"
        $script:run1.IndexPercent | Should -Be 50
        $script:run2.IndexSub | Should -Be "50%"
        $script:idle.IndexSub | Should -Be "旧"
        $script:idle.IndexPercent | Should -Be -1
        $script:idle.IndexText | Should -Be "旧"
    }

    It "Enabled・今の回の組が違う行は、組ごとに 1 回ずつ文言を求める" {
        $script:run2.Enabled = $false
        updateIndexRowsProgress

        Should -Invoke getIndexRowView -Times 2 -Exactly
    }

    It "詳細欄は置かない" {
        updateIndexRowsProgress

        Should -Invoke updateIndexDetailPanel -Times 0
    }

    It "控えを消したあと（回の始め・終わり・集計の反映）は、割合が同じでも行に置く" {
        updateIndexRowsProgress
        $script:indexRowsPercent = $null

        updateIndexRowsProgress

        $script:run1.ProgressCalls | Should -Be 2
    }

    It "applyIndexStats は控えた割合を消し、blocker を 1 回だけ求めて全行に渡し、控えのキーを置く" {
        $script:ui = newFakeUi
        $script:indexRowsPercent = 45
        $script:exportingNames = @()
        setJobFlag "IndexStore" $false; setJobFlag "Archive" $false; setJobFlag "Naming" $false; setJobFlag "Moving" $false
        $script:indexRowsVersion = 0
        $script:indexRowActionsKey = $null
        $script:indexFileTotal = 0
        $script:textExtState = @{ Excludes = @{}; Ingested = @{}; Counts = @{} }
        Mock getCurrentIndexJobBlocker { "" }
        Mock getIndexRowView { @{ Text = "最新"; ToolTip = ""; Level = "Ok"; Sub = ""; Percent = 0 } }
        Mock updateIndexFooter { }
        foreach ($row in $script:targetItems) { $row | Add-Member ScriptMethod SetStats { param ($a, $b, $c) } -Force }

        Mock updateIndexingButton { }
        Mock updateIndexingResume { }
        Mock updateIndexTabBadge { }

        applyIndexStats $null $true $null
        completeUiWork indexStats

        Should -Invoke getCurrentIndexJobBlocker -Times 1 -Exactly
        $script:indexRowsPercent | Should -BeNullOrEmpty
        $script:indexRowActionsKey | Should -Be (getIndexRowActionsKey "")
        $script:run1.RowActionCalls | Should -Be 1
    }
}

Describe "applyIndexStats（予算ぶんずつ反映する）" -Tag Unit {
    BeforeEach {
        stopAllUiWork
        $script:ui = newFakeUi
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        foreach ($name in @("営業", "技術")) {
            $row = newFakeRow $name
            $row | Add-Member NoteProperty StateText "" -Force
            $row | Add-Member ScriptMethod SetIndexState { param ($text, $toolTip, $level, $sub, $percent) $this.StateText = $text } -Force
            $script:targetItems.Add($row)
        }
        $script:exportingNames = @()
        setJobFlag "IndexStore" $false; setJobFlag "Archive" $false; setJobFlag "Naming" $false; setJobFlag "Moving" $false
        $script:indexRowsVersion = 0
        $script:indexRowActionsKey = $null
        $script:indexFileTotal = 0
        $script:textExtState = @{ Excludes = @{}; Ingested = @{}; Counts = @{} }
        $script:blocker = ""
        $script:seenBlockers = New-Object System.Collections.Generic.List[string]
        $script:stats = @{
            "営業" = [pscustomobject]@{ Total = 10; Done = 8; Pending = 1; Failed = 1; LastIngested = "" }
            "技術" = [pscustomobject]@{ Total = 20; Done = 20; Pending = 0; Failed = 0; LastIngested = "" }
        }
        $script:clock = 0
        # 1 件回すたびに予算切れにする（1 回の予算で 1 件だけ回る）
        Mock getUiWorkMilliseconds { $script:clock += 100; $script:clock }
        Mock getCurrentIndexJobBlocker { $script:blocker }
        Mock getIndexRowView { @{ Text = "最新"; ToolTip = ""; Level = "Ok"; Sub = ""; Percent = 0 } }
        Mock setIndexRowActions { param ($item, $blocker) $script:seenBlockers.Add([string]$blocker) }
        Mock updateIndexFooter { }
        Mock updateIndexDetailPanel { }
        Mock updateIndexingButton { }
        Mock updateIndexingResume { }
        Mock updateIndexTabBadge { }
    }

    AfterEach {
        stopAllUiWork
    }

    It "予算を超える件数は途中までで、completeUiWork で全行の値と indexFileTotal がそろう" {
        applyIndexStats $script:stats $false $null

        $script:targetItems[0].StateText | Should -Be "最新"
        $script:targetItems[1].StateText | Should -Be ""
        $script:indexFileTotal | Should -Be 0
        completeUiWork indexStats

        $script:targetItems[1].StateText | Should -Be "最新"
        $script:targetItems[0].FailedCount | Should -Be 1
        $script:targetItems[0].PendingCount | Should -Be 1
        $script:indexFileTotal | Should -Be 30
        testUiWorkRunning indexStats | Should -Be $false
    }

    It "OnDone の最後に、後続の表示の置き直しが呼ばれる（回し直しで途中の呼び出しが捨てられても、最後の分のあとに呼ばれる）" {
        applyIndexStats $script:stats $false $null
        applyIndexStats $script:stats $true $null
        completeUiWork indexStats

        Should -Invoke updateIndexingButton -Times 2 -Exactly
        Should -Invoke updateIndexingResume -Times 2 -Exactly
        Should -Invoke updateIndexTabBadge -Times 2 -Exactly
        Should -Invoke updateIndexDetailPanel -Times 2 -Exactly
    }

    It "控えから回し始めるときに blocker を求め直す（2 回目の行は新しい blocker で置かれる）" {
        applyIndexStats $script:stats $false $null
        $script:blocker = "新"
        applyIndexStats $script:stats $false $null
        completeUiWork indexStats

        Should -Invoke getCurrentIndexJobBlocker -Times 2 -Exactly
        ($script:seenBlockers -join ",") | Should -Be ",,新,新"
    }

    It "取り込む拡張子などの設定の読み直しは、作成中でないときだけ、回し始めるたびに 1 回" {
        Mock syncIngestedSubfolders { }
        Mock syncIndexTextExtensions { }

        applyIndexStats $script:stats $true $null
        completeUiWork indexStats
        Should -Invoke syncIngestedSubfolders -Times 0 -Exactly

        applyIndexStats $script:stats $false $null
        completeUiWork indexStats
        Should -Invoke syncIngestedSubfolders -Times 1 -Exactly
        Should -Invoke syncIndexTextExtensions -Times 1 -Exactly
    }

    It "途中で fillTargetItems を呼ぶと、前の反映の OnItem・OnDone は回らない" {
        Mock updateIndexListView { }
        applyIndexStats $script:stats $false $null

        fillTargetItems @() @()
        completeUiWork indexStats

        testUiWorkRunning indexStats | Should -Be $false
        Should -Invoke updateIndexingButton -Times 0 -Exactly
        $script:indexFileTotal | Should -Be 0
    }
}

Describe "updateIndexListView" -Tag Unit {
    It "1 回の操作で getIndexCheckedItems は 1 回だけ呼ばれる" {
        $script:ui = newFakeUi
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        $script:targetItems.Add((newFakeRow "営業"))
        $script:indexListEmpty = $false
        $script:exportingNames = @()
        $script:indexingSession = $null
        setJobFlag "IndexStore" $false; setJobFlag "Archive" $false; setJobFlag "Naming" $false; setJobFlag "Moving" $false; setJobFlag "Preparing" $false
        $script:indexRowsVersion = 0
        $script:indexRowActionsKey = $null
        $script:indexingState = $null
        Mock getIndexCheckedItems { @() }
        Mock updateIndexDetailPanel { }

        updateIndexListView

        Should -Invoke getIndexCheckedItems -Times 1 -Exactly
        Should -Invoke updateIndexDetailPanel -Times 1 -Exactly
    }

    It "1 件も無いときは、上の行と表を隠して空の画面を出す" {
        Add-Type -AssemblyName PresentationFramework   # 詳細の行の高さ（GridLength）
        $script:ui = newFakeUi
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        $script:indexListEmpty = $null
        $script:emptyStateUpdates = 0
        setJobFlag "Naming" $false
        Mock getIndexCheckedItems { @() }
        Mock updateIndexDetailPanel { }
        Mock updateIndexingButton { }

        updateIndexListView
        $script:ui.IndexGridPlaceholder.Visibility | Should -Be "Visible"
        $script:ui.IndexListHeader.Visibility | Should -Be "Collapsed"
        $script:ui.IndexListTable.Visibility | Should -Be "Collapsed"

        # インデックス名を割り当てている間は、登録があっても一覧が空になるので、出さない
        setJobFlag "Naming" $true
        updateIndexListView
        $script:ui.IndexGridPlaceholder.Visibility | Should -Be "Collapsed"
        setJobFlag "Naming" $false

        $script:targetItems.Add((newFakeRow "営業"))
        updateIndexListView
        $script:ui.IndexGridPlaceholder.Visibility | Should -Be "Collapsed"
        $script:ui.IndexListHeader.Visibility | Should -Be "Visible"
        $script:ui.IndexListTable.Visibility | Should -Be "Visible"
        $script:emptyStateUpdates | Should -Be 3 -Because "検索の空の画面も、登録の数に合わせて出し直す"
    }
}

Describe "見出しの全選択（toggleAllIndexRows）" -Tag Unit {
    BeforeEach {
        $script:ui = newFakeUi
        $script:calls.Clear()
        $script:togglingAllRows = $false
        $script:indexListEmpty = $false
        $script:seen = New-Object System.Collections.Generic.List[bool]
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        foreach ($name in "営業", "技術", "総務") {
            $row = newFakeRow $name
            # 付けている間に、行のチェックのイベントが表示を直さないための印（togglingAllRows）が立っているかを控える
            $row | Add-Member ScriptMethod SetRowChecked { param ($value) $this.Checked = $value; $script:seen.Add($script:togglingAllRows) }
            $script:targetItems.Add($row)
        }
        $workspace = [pscustomobject]@{ TraceDir = "" }
        Mock updateIndexingButton { }
    }

    It "一部だけ付いていれば全部付け、全部付いていれば全部外す。表示を直すのは 1 回だけで、終わったら印を下ろす" {
        $script:targetItems[1].Checked = $true

        toggleAllIndexRows

        @($script:targetItems | Where-Object { $_.Checked }).Count | Should -Be 3
        $script:seen -join "," | Should -Be "True,True,True"
        $script:togglingAllRows | Should -Be $false
        $script:calls -join "," | Should -Be "updateIndexDetailPanel"
        $ui.SelectAllCheckBox.IsChecked | Should -Be $true

        toggleAllIndexRows

        @($script:targetItems | Where-Object { $_.Checked }).Count | Should -Be 0
        $ui.SelectAllCheckBox.IsChecked | Should -Be $false
    }
}
