# インデックスの追加・名前と場所の変更・削除（tebunko\ui\index\index_store.ps1 と index_list.ps1 の updateIndexSourceFile）のテスト。
# 画面と裏の列は偽物にする。ワークスペースが共有フォルダにある場面は、実在しない UNC のパスで表す。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState   # 仕事の旗の入れ物（どれも下りた状態）
    . "${scriptsDir}\tebunko\ui\shell\setting_saver.ps1"
    initSettingSaverState

    $script:calls = New-Object System.Collections.Generic.List[string]
    $script:statuses = New-Object System.Collections.Generic.List[string]
    $script:jobs = New-Object System.Collections.Generic.List[object]
    $script:banners = New-Object System.Collections.Generic.List[string]

    function setStatus { param([string]$text) $script:statuses.Add($text) }
    function showNoticeBanner { param($prefix, $kind, $message) $script:banners.Add("$prefix/$kind/$message") }
    function hideNoticeBanner { param($prefix) $script:banners.Add("$prefix/hidden") }
    function startJob {
        # 裏の列には出さず、依頼を取っておく（テストが onDone を呼んで、終わったことにする）
        param ([scriptblock]$scriptBlock, [object[]]$arguments, [scriptblock]$onDone, [string]$queue = "default")
        $script:jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments; OnDone = $onDone; Queue = $queue })
    }
    function updateIndexingButton { $script:calls.Add("updateIndexingButton:$((testJobFlag "IndexStore"))") }
    function saveTargets { $script:calls.Add("saveTargets") }
    function refreshIndexViews { $script:calls.Add("refreshIndexViews") }
    function loadTargets { $script:calls.Add("loadTargets") }
    function requestGramBuild { param($reason) $script:calls.Add("requestGramBuild:$reason") }
    function updateFolderItemStatus { param($item) $script:calls.Add("updateFolderItemStatus") }

    # 裏の仕事が作る IndexCatalog は偽物にする（本物の動きは tests\tebunko\index\index_catalog.Tests.ps1）。
    # 偽物は、呼ばれたことを下の関数に渡す（テストが Mock で受ける。dir はワークスペースの場所）
    function script:catalogRename { param($oldName, $newName, $dir) }
    function script:catalogRemove { param($name, $dir) }
    function script:catalogRemoveMany { param($names, $dir) }
    function script:catalogWriteSourceFile { param($folders, $dir) }
    function newIndexCatalog {
        param ([string]$workspaceDir, [string]$settingsPath)
        $fake = [pscustomobject]@{ Dir = $workspaceDir }
        $fake | Add-Member ScriptMethod AssertReachable { assertWorkspaceReachable "$($this.Dir)\content_index" }
        $fake | Add-Member ScriptMethod RenameIndex { param($oldName, $newName) catalogRename $oldName $newName $this.Dir }
        $fake | Add-Member ScriptMethod RenameIndexWithSource {
            param($oldName, $newName, $folders)
            catalogRename $oldName $newName $this.Dir
            $reason = ""
            try { catalogWriteSourceFile $folders $this.Dir } catch { $reason = $_.Exception.Message }
            @{ SourceFolderError = $reason }
        }
        $fake | Add-Member ScriptMethod RemoveIndex { param($name) catalogRemove $name $this.Dir }
        $fake | Add-Member ScriptMethod RemoveIndexes { param($names) catalogRemoveMany $names $this.Dir }
        $fake | Add-Member ScriptMethod WriteSourceFile { param($folders) catalogWriteSourceFile $folders $this.Dir }
        return $fake
    }

    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_detail_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_archive_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_store.ps1"

    # index_list.ps1・index_tree.ps1・search_bar_view.ps1 は画面の型を使うものを含むため、読み込まずに必要な関数だけを取り出す
    $imports = @(
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "updateIndexSourceFile" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "refreshIndexViewsKeepingStatus" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "getTargetItemRows" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "startAddedIndexUpdate" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "refreshLeftoverIndexes" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "testIndexAutoUpdateReady" }
        @{ Path = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Name = "getUnindexedNames" }
        @{ Path = "${scriptsDir}\tebunko\ui\index_tree.ps1"; Name = "applyIndexTreeData" }
        @{ Path = "${scriptsDir}\tebunko\ui\search\search_bar_view.ps1"; Name = "getWorkspaceUnreachableText" }
    )
    foreach ($import in $imports) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($import.Path, [ref]$null, [ref]$null)
        $importName = $import.Name
        $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $importName }, $true)
        . ([scriptblock]::Create($node.Extent.Text))
    }
    function updateSearchTarget { }
    # 画面のスレッドの分割（startUiWork ほか。タイマーは偽物）
    . "$PSScriptRoot\..\..\..\helpers\ui_work.ps1"
    $script:indexRoots = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'

    function runJob {
        # 裏の仕事の中身を、この場の Mock が効くように作り直して（startJob と同じく文字列から）流す
        param ($job)
        $block = [scriptblock]::Create($job.ScriptBlock.ToString())
        $jobArguments = $job.Arguments
        & $block @jobArguments
    }

    $script:unreachableState = ${pathStateUnreachable}

    function newWindowStub {
        # 閉じる操作は画面のスレッドの次の順番に回す（Dispatcher.BeginInvoke）ので、それを偽物で受けて、すぐ実行する
        $stub = [pscustomobject]@{ Dispatcher = [pscustomobject]@{} }
        $stub | Add-Member ScriptMethod Close { $script:closed++ }
        $stub.Dispatcher | Add-Member ScriptMethod BeginInvoke { param($action) $action.Invoke() }
        return $stub
    }

    function newItem {
        param ([string]$name, [string]$path)
        $item = [pscustomobject]@{ Name = $name; Path = $path; StatusChecked = $true }
        $item | Add-Member ScriptMethod SetName { param($n) $this.Name = $n }
        $item | Add-Member ScriptMethod SetPath { param($p) $this.Path = $p }
        return $item
    }
}

Describe "applyIndexEdit" -Tag Unit {
    BeforeEach {
        $script:calls.Clear()
        $script:statuses.Clear()
        $script:jobs.Clear()
        setJobFlag "IndexStore" $false
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:item = newItem "営業" "\\fileserver\共有\営業"
        $script:other = newItem "技術" "\\fileserver\共有\技術"
        $script:targetItems = New-Object System.Collections.Generic.List[object]
        $script:targetItems.Add($script:item)
        $script:targetItems.Add($script:other)
    }

    It "名前を変えるときは、画面のスレッドで改名せず、裏の列（network）に出して、indexBusy で他の操作を止める" {
        Mock catalogRename { throw "画面のスレッドで改名した" }

        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        Should -Invoke catalogRename -Times 0
        $script:jobs.Count | Should -Be 1
        $script:jobs[0].Queue | Should -Be "network"
        (testJobFlag "IndexStore") | Should -Be $true
        (getIndexJobBlocker $false (testJobFlag "IndexStore") $false) | Should -Not -Be ""
        $script:statuses[0] | Should -Be (getIndexStoreJobStatus "rename" "営業" "営業部")
    }

    It "名前を変える間は行を変えず、検索の画面も読み直さない。結果が届いてから反映する" {
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        $item.Name | Should -Be "営業"
        $script:calls | Should -Not -Contain "refreshIndexViews"
        $script:calls | Should -Not -Contain "saveTargets"

        & $script:jobs[0].OnDone @() ""

        $item.Name | Should -Be "営業部"
        (testJobFlag "IndexStore") | Should -Be $false
        $script:calls | Should -Contain "saveTargets"
        $script:calls | Should -Contain "refreshIndexViews"
        $script:calls | Should -Contain "requestGramBuild:open" -Because "古い名前の gram 索引は消えたので、新しい名前の分を裏で作る"
        $script:statuses[$script:statuses.Count - 1] | Should -Be "インデックスを変更しました（名前 [営業] → [営業部]）"
    }

    It "裏の仕事は、改名のあと、新しい名前と場所で元のフォルダの記録を書き直す" {
        Mock assertWorkspaceReachable { }
        Mock catalogRename { $script:calls.Add("catalogRename") }
        Mock catalogWriteSourceFile { $script:calls.Add("writeSourceFolderFile:" + (($folders | ForEach-Object { "$($_.Name)=$($_.Path)" }) -join ",")) }

        applyIndexEdit $item @{ Path = "\\fileserver\共有\新営業"; Name = "営業部" }
        $script:calls.Clear()
        runJob $script:jobs[0]

        $script:calls[0] | Should -Be "catalogRename"
        $script:calls[1] | Should -Be "writeSourceFolderFile:営業部=\\fileserver\共有\新営業,技術=\\fileserver\共有\技術"
        Should -Invoke catalogRename -Times 1 -Exactly -ParameterFilter { $oldName -eq "営業" -and $newName -eq "営業部" -and $dir -eq "\\fileserver\共有\ws\work" }
    }

    It "名前の変更に失敗したら、理由をステータスに出し、一覧を保存済みの内容に戻す（行は変えない）" {
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        & $script:jobs[0].OnDone @() "届きません"

        $item.Name | Should -Be "営業"
        (testJobFlag "IndexStore") | Should -Be $false
        $script:statuses[$script:statuses.Count - 1] | Should -Be "インデックス [営業] の名前の変更に失敗しました：届きません"
        $script:calls | Should -Contain "loadTargets"
        $script:calls | Should -Contain "refreshIndexViews"
        $script:calls | Should -Not -Contain "saveTargets"
    }

    It "裏の仕事は、元のフォルダの記録だけが書けなくても失敗にせず、書けなかった理由を別に返す" {
        Mock assertWorkspaceReachable { }
        Mock catalogRename { }
        Mock catalogWriteSourceFile { throw "届きません" }

        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }
        $result = @(runJob $script:jobs[0])

        Should -Invoke catalogRename -Times 1 -Exactly
        # 偽物は、元のフォルダの記録で起きた例外の理由をそのまま入れて返す（本物のクラスの返りは index_catalog.Tests.ps1 で確かめる）
        $result[0].SourceFolderError | Should -Be "届きません"
    }

    It "届かないワークスペースでは、裏の仕事は何もせず失敗にし、結果が届いても設定を変えない（名前の変更）" {
        Mock getPathState { @{ State = $script:unreachableState; IsDirectory = $false; Message = "ネットワークに届きません" } }
        Mock catalogRename { }
        Mock catalogWriteSourceFile { }

        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }
        { runJob $script:jobs[0] } | Should -Throw "*ワークスペースに接続できません*"
        $script:calls.Clear()
        & $script:jobs[0].OnDone @() "ワークスペースに接続できません"

        Should -Invoke catalogRename -Times 0
        Should -Invoke catalogWriteSourceFile -Times 0
        $item.Name | Should -Be "営業"
        $script:calls | Should -Not -Contain "saveTargets"
        $script:calls | Should -Contain "loadTargets"
        $script:statuses[$script:statuses.Count - 1] | Should -BeLike "*名前の変更に失敗しました*ワークスペースに接続できません*"
    }

    It "届かないときの失敗の知らせは、そのあとに届くツリーの読み直し（接続できない）で消えない（名前の変更）" {
        $script:indexTreeKeepStatus = $false
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        & $script:jobs[0].OnDone @() "ワークスペースに接続できません：\\fileserver\共有"
        applyIndexTreeData @{ State = $script:unreachableState; Message = "届きません" } @()

        $script:statuses[$script:statuses.Count - 1] | Should -BeLike "*名前の変更に失敗しました*"
        $script:indexTreeKeepStatus | Should -Be $false
        # 一度きり。次に届く結果は、ふつうに接続できない旨を出す
        applyIndexTreeData @{ State = $script:unreachableState; Message = "届きません" } @()
        $script:statuses[$script:statuses.Count - 1] | Should -BeLike "ワークスペースに接続できません*"
    }

    It "記録だけが書けなかったときも、改名は反映して保存し、書けなかったことだけを知らせる（改名の失敗にはしない）" {
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        & $script:jobs[0].OnDone @(@{ SourceFolderError = "届きません" }) ""

        $item.Name | Should -Be "営業部"
        (testJobFlag "IndexStore") | Should -Be $false
        $script:calls | Should -Contain "saveTargets"
        $script:calls | Should -Not -Contain "loadTargets"
        $script:statuses[$script:statuses.Count - 1] | Should -Be (getSourceFolderFileFailedStatus "届きません")
        ($script:statuses -join "`n") | Should -Not -Match "名前の変更に失敗しました"
    }

    It "名前を変えている途中で閉じようとして待っていたなら、反映が終わってから閉じる" {
        $script:closed = 0
        $script:window = newWindowStub
        setCloseState @{ AfterIndexJob = $true }
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }
        $script:calls.Clear()

        & $script:jobs[0].OnDone @() ""

        $script:calls | Should -Contain "saveTargets"
        $script:closed | Should -Be 1
        (getCloseState).AfterIndexJob | Should -Be $false
    }

    It "後始末が例外になっても、待っていた閉じる操作は進める" {
        $script:closed = 0
        $script:window = newWindowStub
        setCloseState @{ AfterIndexJob = $true }
        startIndexStoreJob "delete" "営業" "" @() { throw "後始末の失敗" }

        { & $script:jobs[0].OnDone @() "" } | Should -Throw "*後始末の失敗*"

        $script:closed | Should -Be 1
        (testJobFlag "IndexStore") | Should -Be $false
    }

    It "失敗の結果でも、待っていた閉じる操作は進め、閉じる確認の印は戻す" {
        $script:closed = 0
        $script:window = newWindowStub
        setCloseState @{ AfterIndexJob = $true }
        setCloseState @{ AskedDuringIndexJob = $true }
        startIndexStoreJob "delete" "営業" "" @() { }

        & $script:jobs[0].OnDone @() "届きません"

        $script:closed | Should -Be 1
        (getCloseState).AskedDuringIndexJob | Should -Be $false
    }

    It "待たずに閉じるかの確認を出している間に仕事が終わっても、ここでは閉じない（確認から戻ったときに閉じる）" {
        $script:closed = 0
        $script:window = newWindowStub
        setCloseState @{ AfterIndexJob = $true }
        setCloseState @{ Confirming = $true }
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        & $script:jobs[0].OnDone @() ""

        $script:closed | Should -Be 0
        (getCloseState).AfterIndexJob | Should -Be $true
        (getCloseState).AskedDuringIndexJob | Should -Be $false
        setCloseState @{ Confirming = $false }
    }

    It "待っていなければ閉じない" {
        $script:closed = 0
        $script:window = newWindowStub
        setCloseState @{ AfterIndexJob = $false }
        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        & $script:jobs[0].OnDone @() ""

        $script:closed | Should -Be 0
    }

    It "ローカルのワークスペースの改名も、裏の仕事（default の列）で行う" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"

        applyIndexEdit $item @{ Path = $item.Path; Name = "営業部" }

        $script:jobs.Count | Should -Be 1
        $script:jobs[0].Queue | Should -Be "default"
    }

    It "場所だけを変えるときは、裏の改名はせず、すぐ反映して元のフォルダの記録を書き直す" {
        applyIndexEdit $item @{ Path = "\\fileserver\共有\新営業"; Name = "営業" }

        $item.Path | Should -Be "\\fileserver\共有\新営業"
        $script:calls | Should -Contain "saveTargets"
        $script:calls | Should -Contain "refreshIndexViews"
        # 記録の書き直しだけが裏に出る（改名の仕事ではない）
        $script:jobs.Count | Should -Be 1
        (testJobFlag "IndexStore") | Should -Be $false
    }

    It "変わったところが無ければ、何もしない" {
        applyIndexEdit $item @{ Path = $item.Path; Name = $item.Name }

        $script:jobs.Count | Should -Be 0
        $script:calls.Count | Should -Be 0
    }
}

Describe "startIndexStoreJob（削除）" -Tag Unit {
    BeforeEach {
        $script:calls.Clear()
        $script:statuses.Clear()
        $script:jobs.Clear()
        setJobFlag "IndexStore" $false
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
    }

    It "裏の列に出し、終わったら indexBusy を戻して後始末を呼ぶ" {
        startIndexStoreJob "delete" "営業" "" @() { setStatus "済み" }

        $script:jobs[0].Queue | Should -Be "network"
        (testJobFlag "IndexStore") | Should -Be $true
        $script:statuses[0] | Should -Be (getIndexStoreJobStatus "delete" "営業" "")

        & $script:jobs[0].OnDone @() ""

        (testJobFlag "IndexStore") | Should -Be $false
        $script:statuses[$script:statuses.Count - 1] | Should -Be "済み"
        $script:calls | Should -Contain "refreshIndexViews"
    }

    It "失敗したら、理由をステータスに出す" {
        startIndexStoreJob "delete" "営業" "" @() { setStatus "済み" }

        & $script:jobs[0].OnDone @() "届きません"

        $script:statuses[$script:statuses.Count - 1] | Should -Be "インデックス [営業] の削除に失敗しました：届きません"
        $script:calls | Should -Not -Contain "loadTargets"
    }

    It "失敗したら、同じ文をインデックス管理の上の帯にも出し、次の削除が成功したら帯を消す" {
        $script:banners.Clear()
        startIndexStoreJob "delete" "営業" "" @() { setStatus "済み" }
        & $script:jobs[0].OnDone @() "届きません"

        $message = "インデックス [営業] の削除に失敗しました：届きません"
        $script:statuses[$script:statuses.Count - 1] | Should -Be $message
        $script:banners[$script:banners.Count - 1] | Should -Be "IndexNotice/IndexOpFailed/${message}"

        $script:jobs.Clear()
        startIndexStoreJob "delete" "技術" "" @() { }
        & $script:jobs[0].OnDone @() ""
        $script:banners[$script:banners.Count - 1] | Should -Be "IndexNotice/hidden"
    }

    It "名前の変更の失敗は、帯に出さない" {
        $script:banners.Clear()
        startIndexStoreJob "rename" "営業" "営業部" @() { }
        & $script:jobs[0].OnDone @() "届きません"

        @($script:banners | Where-Object { $_ -like "*IndexOpFailed*" }).Count | Should -Be 0
    }

    It "裏の仕事は IndexCatalog.RemoveIndex を呼ぶ" {
        Mock assertWorkspaceReachable { }
        Mock catalogRemove { }
        startIndexStoreJob "delete" "営業" "" @() { }

        runJob $script:jobs[0]

        Should -Invoke catalogRemove -Times 1 -Exactly -ParameterFilter { $name -eq "営業" }
    }

    It "届かないワークスペースでは、裏の仕事は何もせず失敗にする" {
        Mock getPathState { @{ State = $script:unreachableState; IsDirectory = $false; Message = "ネットワークに届きません" } }
        Mock catalogRemove { }
        startIndexStoreJob "delete" "営業" "" @() { }

        { runJob $script:jobs[0] } | Should -Throw "*ワークスペースに接続できません*"

        Should -Invoke catalogRemove -Times 0
    }
}

Describe "deleteIndex（1 件の削除）" -Tag Unit {
    BeforeEach {
        $script:calls.Clear()
        $script:statuses.Clear()
        $script:jobs.Clear()
        setJobFlag "IndexStore" $false
        setCloseState @{ AfterIndexJob = $false }
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:item = newItem "営業" "\\fileserver\共有\営業"
        $script:other = newItem "技術" "\\fileserver\共有\技術"
        $script:targetItems = New-Object System.Collections.Generic.List[object]
        $script:targetItems.Add($script:item)
        $script:targetItems.Add($script:other)
        function getIndexTargetItem { $script:item }
        function testIndexOperable { param($operation) $true }
        function showConfirm { param($title, $heading, $hint, $choices) "delete" }
        function updateIndexListView { $script:calls.Add("updateIndexListView") }
        function updateIndexSourceFile { $script:calls.Add("updateIndexSourceFile") }
    }

    It "裏の仕事が終わるまでは、一覧からも設定からも消さない" {
        deleteIndex

        $script:jobs.Count | Should -Be 1
        $script:targetItems.Count | Should -Be 2
        $script:calls | Should -Not -Contain "saveTargets"
    }

    It "削除できたら、一覧から外して設定を保存する" {
        deleteIndex
        $script:calls.Clear()

        & $script:jobs[0].OnDone @() ""

        $script:targetItems.Count | Should -Be 1
        $script:targetItems[0].Name | Should -Be "技術"
        $script:calls | Should -Contain "saveTargets"
        $script:calls | Should -Contain "updateIndexSourceFile"
        $script:calls | Should -Contain "refreshIndexViews"
        $script:statuses[$script:statuses.Count - 1] | Should -Be "インデックス [営業] を削除しました"
    }

    It "届かないときの失敗の知らせは、そのあとに届くツリーの読み直し（接続できない）で消えない（削除）" {
        $script:indexTreeKeepStatus = $false
        deleteIndex

        & $script:jobs[0].OnDone @() "ワークスペースに接続できません：\\fileserver\共有"
        applyIndexTreeData @{ State = $script:unreachableState; Message = "届きません" } @()

        $script:statuses[$script:statuses.Count - 1] | Should -BeLike "*削除に失敗しました*"
    }

    It "終わるまでの間に一覧が読み直されて行が別のオブジェクトになっていても、名前で探して外す" {
        deleteIndex
        $reloaded = New-Object System.Collections.Generic.List[object]
        $reloaded.Add((newItem "営業" "\\fileserver\共有\営業"))
        $reloaded.Add((newItem "技術" "\\fileserver\共有\技術"))
        $script:targetItems = $reloaded
        $script:calls.Clear()

        & $script:jobs[0].OnDone @() ""

        $script:targetItems.Count | Should -Be 1
        $script:targetItems[0].Name | Should -Be "技術"
        $script:calls | Should -Contain "saveTargets"
    }

    It "届かないとき、設定を変えず失敗を知らせる（一覧にも残す）" {
        Mock getPathState { @{ State = $script:unreachableState; IsDirectory = $false; Message = "ネットワークに届きません" } }
        Mock catalogRemove { }
        deleteIndex
        { runJob $script:jobs[0] } | Should -Throw "*ワークスペースに接続できません*"
        $script:calls.Clear()

        & $script:jobs[0].OnDone @() "ワークスペースに接続できません"

        Should -Invoke catalogRemove -Times 0
        $script:targetItems.Count | Should -Be 2
        $script:calls | Should -Not -Contain "saveTargets"
        $script:calls | Should -Not -Contain "updateIndexSourceFile"
        $script:statuses[$script:statuses.Count - 1] | Should -Be "インデックス [営業] の削除に失敗しました：ワークスペースに接続できません"
        (testJobFlag "IndexStore") | Should -Be $false
    }
}

Describe "deleteIndexes（複数削除）" -Tag Unit {
    BeforeEach {
        $script:calls.Clear()
        $script:statuses.Clear()
        $script:jobs.Clear()
        setJobFlag "IndexStore" $false
        setCloseState @{ AfterIndexJob = $false }
        $script:targetItems = New-Object System.Collections.Generic.List[object]
        function testIndexOperable { param($operation) $true }
        function showConfirm { param($title, $heading, $hint, $choices) "delete" }
        function showBulkIndexResult { param($operation, $results) $script:calls.Add("showBulkIndexResult") }
        function updateIndexListView { }
        function updateIndexSourceFile { }
    }

    It "<expected> の列に出す" -TestCases @(
        @{ dir = "\\fileserver\共有\ws\work"; expected = "network" }
        @{ dir = "C:\Users\test\tebunko_ws\work"; expected = "default" }
    ) {
        param ($dir, $expected)
        $script:workspace = newTestWorkspace @{} $dir

        deleteIndexes @("営業", "技術")

        $script:jobs.Count | Should -Be 1
        $script:jobs[0].Queue | Should -Be $expected
        (testJobFlag "IndexStore") | Should -Be $true
    }

    It "削除の途中で閉じようとして待っていたなら、終わってから閉じる" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"
        $script:closed = 0
        $script:window = newWindowStub
        deleteIndexes @("営業", "技術")
        setCloseState @{ AfterIndexJob = $true }

        & $script:jobs[0].OnDone @() ""

        $script:closed | Should -Be 1
        (testJobFlag "IndexStore") | Should -Be $false
    }

    It "閉じるのを待っているときは、結果のダイアログを出さずに閉じ、失敗があればステータスに残す" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"
        $script:closed = 0
        $script:window = newWindowStub
        $script:targetItems.Add((newItem "営業" "C:\営業"))
        $script:targetItems.Add((newItem "技術" "C:\技術"))
        deleteIndexes @("営業", "技術")
        setCloseState @{ AfterIndexJob = $true }
        $script:calls.Clear()

        & $script:jobs[0].OnDone @(@{ Name = "営業"; Ok = $true }, @{ Name = "技術"; Ok = $false }) ""

        $script:calls | Should -Not -Contain "showBulkIndexResult"
        $script:closed | Should -Be 1
        $script:targetItems.Count | Should -Be 1
        $script:statuses[$script:statuses.Count - 1] | Should -Be "1 件のインデックスは削除できませんでした"
    }

    It "待たずに閉じるかの確認を出している間に削除が終わっても、結果のダイアログを確認の上に出さず、閉じない（確認から戻ったときに決める）" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"
        $script:closed = 0
        $script:window = newWindowStub
        $script:targetItems.Add((newItem "営業" "C:\営業"))
        deleteIndexes @("営業")
        setCloseState @{ AskedDuringIndexJob = $true; AfterIndexJob = $true; Confirming = $true }
        $script:calls.Clear()

        & $script:jobs[0].OnDone @(@{ Name = "営業"; Ok = $true }) ""

        $script:calls | Should -Not -Contain "showBulkIndexResult"
        $script:closed | Should -Be 0
        (getCloseState).AfterIndexJob | Should -BeTrue
        setCloseState @{ AskedDuringIndexJob = $false; AfterIndexJob = $false; Confirming = $false }
    }

    It "削除の終わりで閉じるときは、Ready を立てずに、次の順番で 1 回だけ閉じる（Closing がふつうの道を通る）" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"
        $script:closed = 0
        $script:window = newWindowStub
        deleteIndexes @("営業")
        setCloseState @{ AfterIndexJob = $true }

        & $script:jobs[0].OnDone @() ""

        $script:closed | Should -Be 1
        (getCloseState).Ready | Should -BeFalse
    }

    It "届かないときの失敗の知らせは、そのあとに届くツリーの読み直し（接続できない）で消えない（複数削除）" {
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:indexTreeKeepStatus = $false
        deleteIndexes @("営業", "技術")

        & $script:jobs[0].OnDone @() "ワークスペースに接続できません：\\fileserver\共有"
        applyIndexTreeData @{ State = $script:unreachableState; Message = "届きません" } @()

        $script:statuses[$script:statuses.Count - 1] | Should -BeLike "削除に失敗しました*"
        ($script:banners -join "`n") | Should -Match "IndexNotice/IndexOpFailed/削除に失敗しました"
    }

    It "まとめての削除が失敗して帯が出ても、次に 1 件ずつ削除して成功すれば帯が消える" {
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:banners.Clear()
        deleteIndexes @("営業", "技術")
        & $script:jobs[0].OnDone @() "届きません"
        $script:banners[$script:banners.Count - 1] | Should -Be "IndexNotice/IndexOpFailed/削除に失敗しました：届きません"

        $script:jobs.Clear()
        startIndexStoreJob "delete" "営業" "" @() { }
        & $script:jobs[0].OnDone @() ""
        $script:banners[$script:banners.Count - 1] | Should -Be "IndexNotice/hidden"
    }

    It "待っていなければ、結果のダイアログを出す" {
        $script:workspace = newTestWorkspace @{} "C:\Users\test\tebunko_ws\work"
        deleteIndexes @("営業", "技術")
        $script:calls.Clear()

        & $script:jobs[0].OnDone @(@{ Name = "営業"; Ok = $true }, @{ Name = "技術"; Ok = $true }) ""

        $script:calls | Should -Contain "showBulkIndexResult"
    }

    It "届かないとき、設定を変えず失敗を知らせる" {
        Mock getPathState { @{ State = $script:unreachableState; IsDirectory = $false; Message = "ネットワークに届きません" } }
        Mock catalogRemoveMany { }
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:targetItems.Add((newItem "営業" "\\fileserver\共有\営業"))
        deleteIndexes @("営業", "技術")
        { runJob $script:jobs[0] } | Should -Throw "*ワークスペースに接続できません*"
        $script:calls.Clear()

        & $script:jobs[0].OnDone @() "ワークスペースに接続できません"

        Should -Invoke catalogRemoveMany -Times 0
        $script:targetItems.Count | Should -Be 1
        $script:calls | Should -Not -Contain "saveTargets"
        $script:calls | Should -Not -Contain "showBulkIndexResult"
        $script:statuses[$script:statuses.Count - 1] | Should -Be "削除に失敗しました：ワークスペースに接続できません"
    }
}

Describe "addDroppedFolders" -Tag Unit {
    It "ドロップしたフォルダを全部加え、イベントを受け取ったことにする" {
        function getDroppedFolders { param($e) @("C:\共有\営業", "C:\共有\技術") }
        Mock addIndexForFolder { }
        $script:targetItems = @()
        $dropped = [pscustomobject]@{ Handled = $false }

        addDroppedFolders $dropped

        $dropped.Handled | Should -BeTrue
        Should -Invoke addIndexForFolder -Times 1 -Exactly -ParameterFilter { $path -eq "C:\共有\営業" }
        Should -Invoke addIndexForFolder -Times 1 -Exactly -ParameterFilter { $path -eq "C:\共有\技術" }
    }
}

Describe "フォルダを追加したあとの自動の更新" -Tag Unit {
    BeforeEach {
        $script:targetItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
        $script:targetItems.Add([pscustomobject]@{ Name = "営業"; Path = "C:\共有\営業" })
        $script:leftoverIndexes = @()
        $script:window = $null
        $script:ui = @{ IndexGrid = [pscustomobject]@{ SelectedItem = $null } }
        function testIndexOperable { param($operation) $true }
        function selectFolder { param($title, $path, $owner, $flag) $script:pickedFolder }
        function testIndexAutoUpdateReady { $script:autoReady }
        function updateSelectedIndexes { param([string[]]$names) $script:calls.Add("update:" + ($names -join ",")) }
        function showMessage { param($message, $buttons, $icon) "OK" }
        Mock addIndexItem { $script:targetItems.Add([pscustomobject]@{ Name = $name; Path = $path }) }
        $script:autoReady = $true
        $script:calls.Clear()
    }

    It "フォルダを追加すると、そのフォルダだけの更新を始める" {
        $script:pickedFolder = "C:\共有\総務"
        newIndex
        @($script:calls) | Should -Be @("update:総務")
    }

    It "追加できなかったときは、更新を始めない（<label>）" -TestCases @(
        @{ label = "選択の取りやめ"; picked = $null }
        @{ label = "既にあるフォルダ"; picked = "C:\共有\営業" }
    ) {
        param ($label, $picked)
        $script:pickedFolder = $picked
        newIndex
        $script:calls.Count | Should -Be 0
    }

    It "既にあるフォルダを落としたときも、更新を始めない" {
        function getDroppedFolders { param($e) @("C:\共有\営業") }
        addDroppedFolders ([pscustomobject]@{ Handled = $false })
        $script:calls.Count | Should -Be 0
    }

    It "何個か落としたときは、更新を 1 回だけ始める（既にあるフォルダは除く）" {
        function getDroppedFolders { param($e) @("C:\共有\総務", "C:\共有\営業", "C:\共有\経理", "C:\共有\技術") }
        addDroppedFolders ([pscustomobject]@{ Handled = $false })
        @($script:calls) | Should -Be @("update:総務,経理,技術")
    }

    It "設定から外したインデックスが残っているときは、更新を始めない（登録だけする）" {
        $script:autoReady = $false
        $script:pickedFolder = "C:\共有\総務"
        newIndex
        $script:targetItems.Count | Should -Be 2
        $script:calls.Count | Should -Be 0
    }
}

Describe "refreshLeftoverIndexes / testIndexAutoUpdateReady" -Tag Unit {
    BeforeEach {
        $script:jobs.Clear()
        $script:workspace = newTestWorkspace @{} "C:\ws\work"
        $script:leftoverJobDir = ""
        $script:leftoverIndexes = @()
        $script:leftoverKnown = $true
        $script:targetItems = @([pscustomobject]@{ Name = "営業"; Path = "C:\共有\営業" })
    }

    It "調べている間は自動で始めず、調べ終えたら残りの有無で決める（<label>）" -TestCases @(
        @{ label = "登録中の名前だけ"; output = @(@{ Name = "営業"; Path = "C:\共有\営業" }); failure = ""; expected = $true }
        @{ label = "設定から外した名前が残っている"; output = @(@{ Name = "経理"; Path = "C:\共有\経理" }); failure = ""; expected = $false }
        @{ label = "調べられなかった"; output = @(); failure = "ネットワークに接続できません"; expected = $false }
    ) {
        param ($label, $output, $failure, $expected)
        refreshLeftoverIndexes
        testIndexAutoUpdateReady | Should -BeFalse
        & $script:jobs[0].OnDone $output $failure
        testIndexAutoUpdateReady | Should -Be $expected
    }

    It "調べている間にワークスペースを替えたら、前の場所の結果では始めない" {
        refreshLeftoverIndexes
        $script:workspace = newTestWorkspace @{} "C:\別\work"
        & $script:jobs[0].OnDone @() ""
        testIndexAutoUpdateReady | Should -BeFalse
    }
}

Describe "getUnindexedNames" -Tag Unit {
    It "更新の記録が無いか 0 件の名前を返す。集計をまだ読んでいなければ空" {
        $script:targetItems = @("営業", "総務", "経理" | ForEach-Object { [pscustomobject]@{ Name = $_ } })
        $script:indexingState = $null
        @(getUnindexedNames).Count | Should -Be 0
        $stats = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $stats["営業"] = @{ Total = 3 }
        $stats["総務"] = @{ Total = 0 }
        $script:indexingState = @{ IndexStats = $stats }
        @(getUnindexedNames) | Should -Be @("総務", "経理")
    }
}

Describe "updateIndexSourceFile" -Tag Unit {
    BeforeEach {
        $script:statuses.Clear()
        $script:jobs.Clear()
        $script:workspace = newTestWorkspace @{} "\\fileserver\共有\ws\work"
        $script:targetItems = New-Object System.Collections.Generic.List[object]
        $script:targetItems.Add((newItem "営業" "\\fileserver\共有\営業"))
    }

    It "場所に触れず、書き直しを裏の列（network）に出す" {
        Mock catalogWriteSourceFile { throw "画面のスレッドで書いた" }

        updateIndexSourceFile

        Should -Invoke catalogWriteSourceFile -Times 0
        $script:jobs.Count | Should -Be 1
        $script:jobs[0].Queue | Should -Be "network"
    }

    It "裏の仕事は、今の一覧とワークスペースの場所を引数で受けて書く" {
        Mock catalogWriteSourceFile { }
        updateIndexSourceFile

        runJob $script:jobs[0]

        Should -Invoke catalogWriteSourceFile -Times 1 -Exactly -ParameterFilter {
            $dir -eq "\\fileserver\共有\ws\work" -and @($folders).Count -eq 1 -and $folders[0].Name -eq "営業"
        }
    }

    It "書けなかったら、理由をステータスに出す" {
        updateIndexSourceFile

        & $script:jobs[0].OnDone @() "届きません"

        $script:statuses | Should -Be @((getSourceFolderFileFailedStatus "届きません"))
    }
}
