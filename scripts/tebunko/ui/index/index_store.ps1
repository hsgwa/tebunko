# インデックス管理の画面の、インデックスの追加・名前と場所の変更・削除。
# 名前と場所は、詳細欄の「基本設定」の欄で直接直す（commitIndexDetailEdit）。

function addIndexItem {
    # インデックスを一覧に加えて保存する
    param (
        [string]$path,
        [string]$name
    )

    $item = newFolderItem $path $true $name
    $script:indexRowsVersion++   # 新しい行のボタンを置かせる
    $script:targetItems.Add($item)
    refreshFolderStatus
    $ui.IndexGrid.SelectedItem = $item
    $ui.IndexGrid.ScrollIntoView($item)
    saveTargets
    updateIndexSourceFile
    updateIndexListView
    refreshIndexingState
    # フォルダの有無は refreshFolderStatus（別スレッド）が調べるので、ここでは Test-Path を呼ばない
    # （届かないネットワークのフォルダで画面のスレッドが止まらないようにする）。有無は一覧の列で分かる
    setStatus (getIndexAddedStatus $name)
}

function newIndex {
    # ［＋ フォルダを追加］。フォルダを選び、フォルダ名からインデックス名を決めて一覧に加え、そのフォルダだけの更新の確認を開く（startAddedIndexUpdate）。
    # 名前は、加えたあとに詳細欄で直せる
    if (!(testIndexOperable "追加")) {
        return
    }
    $path = selectFolder "インデックスにする、ファイル（Excel・PowerPoint・Word・PDF・テキスト）のあるフォルダを選んでください" "" $window $false
    if (!$path) {
        return
    }
    $path = normalizeFolderPath $path
    $name = newIndexName $path (getUsedIndexNames $script:targetItems $null $script:leftoverIndexes $path)
    $message = testIndexEditInput $path $name $script:targetItems $null $script:leftoverIndexes
    if ($message -ne "") {
        showMessage $message "OK" "Warning" | Out-Null
        return
    }
    $before = @(getTargetItemRows)
    addIndexItem $path $name
    startAddedIndexUpdate $before
}

function addIndexForFolder {
    # 一覧へのドラッグ＆ドロップでインデックスを追加する（名前はフォルダ名から自動で決める）
    param (
        [string]$path
    )

    if (!(testIndexOperable "追加")) {
        return
    }
    $path = normalizeFolderPath $path
    if ($path -eq "") {
        return
    }
    foreach ($item in $script:targetItems) {
        # 書き方が違うだけで同じフォルダ（ネットワークドライブと UNC パスなど）も、すでにあるとみなす
        if (testSameFolder $item.Path $path) {
            $ui.IndexGrid.SelectedItem = $item
            setStatus "「$($item.Path)」のインデックス [$($item.Name)] は既にあります"
            return
        }
    }
    addIndexItem $path (newIndexName $path (getUsedIndexNames $script:targetItems $null $script:leftoverIndexes $path))
}

function addDroppedFolders {
    # 一覧・空の画面にドロップしたフォルダを、1 つずつインデックスに加える。更新の確認は、全部を加えてから 1 回だけ開く
    param (
        $e   # ドロップのイベント（DragEventArgs）
    )

    $e.Handled = $true
    $before = @(getTargetItemRows)
    foreach ($folder in (getDroppedFolders $e)) {
        addIndexForFolder $folder
    }
    startAddedIndexUpdate $before
}

function applyIndexEdit {
    # 編集の結果（@{ Path; Name }）を行に反映して保存する。詳細欄の名前・パスの確定（commitIndexDetailEdit）が使う。
    # 変わったところが無ければ何もしない。
    # 名前を変えるときは、インデックスのフォルダ（work\index\<名前>）と取り込み一覧の記録の改名を別スレッドで行い、
    # 終わってから行に反映する（ワークスペースが共有フォルダにあると改名に時間がかかる・届かないことがあるため）
    param (
        $item,
        $result
    )

    # 大文字・小文字だけの変更も改名する（-ne は大文字・小文字を区別しないため -cne で比べる）
    $renamed = !(testSameNameExactly $result.Name $item.Name)
    if (!$renamed -and (testSameName $result.Path $item.Path)) {
        return
    }
    if (!$renamed) {
        completeIndexEdit $item $result
        return
    }

    # 改名と同じ仕事の中で、元のフォルダの記録（source_folder.txt）も新しい名前・場所で書き直す
    $folders = @($script:targetItems | Where-Object { $_.Name } | ForEach-Object {
        if ($_ -eq $item) {
            [pscustomobject]@{ Name = $result.Name; Path = $result.Path }
        } else {
            [pscustomobject]@{ Name = $_.Name; Path = $_.Path }
        }
    })
    $complete = ${function:completeIndexEdit}   # 終わったときの処理は、関数を変数に取って呼ぶ（クロージャからは関数の名前を引けないため）
    startIndexStoreJob "rename" $item.Name $result.Name $folders {
        & $complete $item $result
    }.GetNewClosure()
}

function completeIndexEdit {
    # 編集の結果を行に反映して保存する（名前の変更は、インデックスのフォルダの改名が終わってから呼ぶ）
    param (
        $item,
        $result
    )

    $changes = New-Object System.Collections.Generic.List[string]
    $renamed = !(testSameNameExactly $result.Name $item.Name)
    if ($renamed) {
        $changes.Add("名前 [$($item.Name)] → [$($result.Name)]")
        $item.SetName($result.Name)
    }
    if (!(testSameName $result.Path $item.Path)) {
        $changes.Add("場所 $($item.Path) → $($result.Path)")
        $item.SetPath($result.Path)
        $item.StatusChecked = $false
        updateFolderItemStatus $item
    }

    saveTargets
    if (!$renamed) {
        # 名前を変えたときは、改名の仕事の中で書き直し済み
        updateIndexSourceFile
    }
    refreshIndexViews
    setStatus ("インデックスを変更しました（" + ($changes -join " / ") + "）")
}

function setIndexDetailEditError {
    # 詳細欄の名前・パスの欄の下に、直してほしい内容を出す（空なら隠す）
    param (
        [string]$message
    )

    $ui.IndexDetailEditError.Text = $message
    $ui.IndexDetailEditError.Visibility = if ($message) { "Visible" } else { "Collapsed" }
}

function restoreIndexDetailEdit {
    # 詳細欄の名前・パスの欄を、行の今の値に戻す（Esc）
    $item = $script:detailEditItem
    if ($null -eq $item) {
        return
    }
    $ui.IndexDetailName.Text = $item.Name
    $ui.IndexDetailPath.Text = $item.Path
    setIndexDetailEditError ""
}

function commitIndexDetailEdit {
    # 詳細欄の名前・パスの欄の確定（Enter か、欄から出たとき）。変わっていなければ何もしない。
    # 確かめ（getIndexDetailEditDecision）に通れば、改名・元のフォルダの変更の道（applyIndexEdit）で反映する。
    # 通らないときは、欄の下に理由を出す。欄に残った文字は、Enter のときだけそのままにして直せるようにし、欄から出たときは行の値に戻す
    param (
        [bool]$keepText = $false
    )

    $item = $script:detailEditItem
    if ($null -eq $item -or !(testIndexDetailEditable)) {
        return
    }
    # 更新・削除などが動いている間は反映しない（入力の途中の欄から出たときに割り込まないよう、メッセージは出さず行の値に戻す）
    if ((getCurrentIndexJobBlocker) -ne "") {
        restoreIndexDetailEdit
        return
    }
    $decision = getIndexDetailEditDecision $ui.IndexDetailName.Text $ui.IndexDetailPath.Text $item $script:targetItems $script:leftoverIndexes
    if ($decision.Action -eq "None") {
        setIndexDetailEditError ""
        return
    }
    if ($decision.Action -eq "Invalid") {
        if (!$keepText) {
            restoreIndexDetailEdit
        }
        setIndexDetailEditError $decision.Message
        return
    }
    setIndexDetailEditError ""
    $ui.IndexDetailName.Text = $decision.Name
    $ui.IndexDetailPath.Text = $decision.Path
    applyIndexEdit $item @{ Path = $decision.Path; Name = $decision.Name }
}

$script:indexDetailApplying = $false   # 詳細に値を入れ直している間（updateIndexDetailPanel）。この間のチェックの出来事では設定を書かない

function changeIndexSubfolders {
    # 詳細の『サブフォルダを含める』を付け外ししたとき。行の Subfolders を替え（札も替える）、設定にすぐ書く。
    # ［要更新］は印を持たず、今の設定と前回取り込んだときの設定の差から求める（testIndexSubfoldersPending）ので、行を描き直すだけでよい。
    # 値を入れ直している間・更新中（欄が押せない間）・行の値と同じときは何もしない
    if ($script:indexDetailApplying -or !(testIndexDetailEditable)) {
        return
    }
    $item = getIndexTargetItem
    $value = [bool]$ui.IndexDetailSubfolders.IsChecked
    if ($null -eq $item -or $item.Subfolders -eq $value) {
        return
    }
    $item.SetSubfolders($value, (getIndexTopOnlyTagText $value))
    saveTargets -Quiet
    if ($null -ne $script:indexingState) {
        applyIndexStats $script:indexingState.IndexStats (isIndexing) $script:indexingState.Format
    }
}

function changeIndexFolder {
    # 詳細のパスの［変更…］。フォルダを選ぶ画面を出し、選んだ場所をパスの欄に入れて、欄に直接入力したときと同じ確かめ・同じ反映で変える。
    # 取り消したとき・同じフォルダを選んだときは何も変えない
    $item = getIndexTargetItem
    if ($null -eq $item -or !(testIndexOperable "編集")) {
        return
    }
    $initial = normalizeFolderPath $item.Path
    # 開始フォルダの有無は、直前の refreshFolderStatus の結果がそのまま使えるときだけ調べずに使う
    $knownExisting = $item.StatusChecked -and $item.FolderExists
    $path = selectFolder "インデックスにする、ファイル（Excel・PowerPoint・Word・PDF・テキスト）のあるフォルダを選んでください" $initial $window $knownExisting
    if (!$path) {
        return
    }
    $ui.IndexDetailPath.Text = normalizeFolderPath $path
    commitIndexDetailEdit $true
}

function startIndexStoreJob {
    # インデックス（work\index\<名前>）と取り込み一覧の記録の削除・名前の変更を別スレッドで行う。
    # 数万フォルダの削除は数十秒かかることがあり、共有フォルダでは改名にも時間がかかる・届かないことがある（画面のスレッドで行うと「応答なし」になる）。
    # 終わるまでインデックスの操作・インデックス作成の開始・ワークスペースの変更はできないようにし、何をしているかをステータスに出す
    param (
        [string]$kind,        # "delete"（削除）か "rename"（名前の変更。元のフォルダの記録の書き直しまで行う）
        [string]$name,
        [string]$newName,     # 名前の変更のときの新しい名前
        [object[]]$folders,   # 名前の変更のときに書き直す元のフォルダの記録（@{ Name; Path }）
        [scriptblock]$onDone  # 終わった後に画面のスレッドで行うこと（$script:indexJobName で名前を参照できる）
    )

    completeSettingSaves   # 消した・名前を変えたインデックスの記録を、後から書き戻さないようにする
    setJobFlag "IndexStore" $true
    $script:indexJobName = $name
    $script:indexJobOnDone = $onDone
    $script:indexJobKind = $kind
    updateIndexingButton
    setStatus (getIndexStoreJobStatus $kind $name $newName)
    # 裏のスレッドは lib.ps1 を読み込んだときのワークスペースを覚えているため、場所は渡す。
    # 届かない共有フォルダで他の仕事を巻き込んで待たせないよう、ワークスペースの場所で裏の列を選ぶ
    startJob {
        param ($kind, $name, $newName, $folders, $workspaceDir, $settingsPath)
        # インスタンスは裏のスレッドへ渡せないため、場所から作り直す。
        # 届かない場所では、何もせずに成功にしない（設定だけが変わってしまう）。失敗として返す
        $catalog = newIndexCatalog $workspaceDir $settingsPath
        $catalog.AssertReachable()
        if ($kind -eq "rename") {
            # 元のフォルダの記録の書き直しに失敗しても改名は成功で、理由は SourceFolderError で返る
            $catalog.RenameIndexWithSource($name, $newName, $folders)
        } else {
            $catalog.RemoveIndex($name)
        }
    } (@($kind, $name, $newName) + @(,@($folders)) + @($workspace.Dir, ${settingsFile})) {
        param ($output, $errorText)
        setJobFlag "IndexStore" $false
        updateIndexingButton
        $name = $script:indexJobName
        if ($errorText) {
            try {
                if ($script:indexJobKind -eq "rename") {
                    # 行にはまだ反映していない。一覧を保存済みの内容に戻す
                    loadTargets
                }
                # 読み直しの結果（届かないときの「接続できません」）で、失敗の知らせが消えないようにする
                $failedText = getIndexStoreJobFailedStatus $script:indexJobKind $name $errorText
                refreshIndexViewsKeepingStatus $failedText
                if ($script:indexJobKind -ne "rename") {
                    # 削除の失敗は、まとめての削除と同じ帯でも知らせる（ステータスと同じ文）
                    showNoticeBanner "IndexNotice" "IndexOpFailed" $failedText
                }
            } finally {
                finishIndexJobClose
            }
            return
        }
        try {
            if ($script:indexJobOnDone) {
                & $script:indexJobOnDone
            }
            if ($script:indexJobKind -ne "rename") {
                # 削除: 一覧からの除去と保存は onDone で済ませてから、画面を読み直す。前の削除の失敗の帯は、成功したので消す
                refreshIndexViews
                hideNoticeBanner "IndexNotice"
            }
            if ($script:indexJobKind -eq "rename") {
                # 改名は済んでいるので、行への反映（上の onDone）は行い、元のフォルダの記録だけ書けなかったことを知らせる
                $sourceFolderError = getIndexStoreSourceFolderError $output
                if ($sourceFolderError -ne "") {
                    setStatus (getSourceFolderFileFailedStatus $sourceFolderError)
                }
                # 改名で古い名前の gram 索引を消したので、新しい名前の分を裏で作る（目録の無いインデックスだけを作る）
                requestGramBuild "open"
            }
        } finally {
            # 後始末が例外になっても、待っていた閉じる操作は必ず進める
            finishIndexJobClose
        }
    } (getWorkspaceJobQueue $workspace.IndexDir) -expectedFailure   # 届かない・改名や削除ができないときは、理由をステータスに出す（削除は帯にも）
}

function finishIndexJobClose {
    # 改名・削除の途中で閉じようとして待っていたなら、終わったので閉じる（設定への反映は済んでいる）。
    # 待ちの下ろし方（「待たずに閉じるか」の確認を出している間は閉じない）は takeCloseHold（判断層の getCloseHoldTake）が決める。
    # 同じ周期で動く残りの仕事の結果が、閉じた窓に届かないよう、閉じるのは画面のスレッドの次の順番にする（requestWindowClose）
    if (takeCloseHold "indexStore") {
        requestWindowClose
    }
}

function deleteIndexes {
    # ［削除…］で 2 件以上チェックしているとき。確認は 1 回だけ。1 つ失敗しても残りを続け、終わりに失敗した名前と理由を出す
    param (
        [string[]]$names
    )

    if (!(testIndexOperable "削除")) {
        return
    }
    $confirm = getIndexDeleteConfirmMessage $names
    $answer = showConfirm `
        -title "インデックスの削除" `
        -heading $confirm.Heading `
        -hint $confirm.Body `
        -choices @(@{ Text = "削除する"; Value = "delete"; Danger = $true })
    if ($answer -ne "delete") {
        return
    }

    completeSettingSaves   # 消したインデックスの記録を、後から書き戻さないようにする
    setJobFlag "IndexStore" $true
    $script:indexJobName = ""
    $script:indexJobOnDone = $null
    updateIndexingButton
    setStatus "$($names.Count) 件のインデックスを削除しています…（件数によっては少し時間がかかります）"
    startJob {
        param ($names, $workspaceDir, $settingsPath)
        # インスタンスは裏のスレッドへ渡せないため、場所から作り直す。
        # 届かない場所では、何もせずに成功にしない（設定だけが変わってしまう）。失敗として返す
        $catalog = newIndexCatalog $workspaceDir $settingsPath
        $catalog.AssertReachable()
        $results = $catalog.RemoveIndexes($names)
        , $results
    } @(,$names + @($workspace.Dir, ${settingsFile})) {
        param ($output, $errorText)
        setJobFlag "IndexStore" $false
        updateIndexingButton
        try {
            if ($errorText) {
                loadTargets
                $failedText = getBulkDeleteErrorStatus $errorText
                refreshIndexViewsKeepingStatus $failedText
                showNoticeBanner "IndexNotice" "IndexOpFailed" $failedText
                return
            }
            # 消せたものを一覧から外す（失敗したものは残す）
            $results = @($output | ForEach-Object { $_ })
            foreach ($result in $results | Where-Object { $_.Ok }) {
                $item = @($script:targetItems | Where-Object { testSameName $_.Name $result.Name })[0]
                if ($item) { $script:targetItems.Remove($item) | Out-Null }
            }
            saveTargets
            updateIndexSourceFile
            updateIndexListView
            refreshIndexViews
            if (testCloseHeld "indexStore") {
                # 閉じるのを待っているときは、結果のダイアログ（閉じるまで進めない）を出さずに、失敗があればステータスに残して閉じる
                $failed = @($results | Where-Object { !$_.Ok })
                if ($failed.Count -gt 0) {
                    setStatus (getBulkDeleteFailedStatus $failed.Count)
                }
            } else {
                showBulkIndexResult "削除" $results
            }
        } finally {
            finishIndexJobClose
        }
    } (getWorkspaceJobQueue $workspace.IndexDir) -expectedFailure   # 届かない・消せないときは、理由を帯とステータスに出す
}

function deleteIndex {
    # ［削除］。一覧から削除し、インデックス（work\index\<名前>）と取り込み一覧の記録も削除する
    $item = getIndexTargetItem
    if ($null -eq $item -or !(testIndexOperable "削除")) {
        return
    }

    $confirm = getIndexDeleteConfirmMessage @($item.Name)
    $answer = showConfirm `
        -title "インデックスの削除" `
        -heading $confirm.Heading `
        -hint $confirm.Body `
        -choices @(@{ Text = "削除する"; Value = "delete"; Danger = $true })
    if ($answer -ne "delete") {
        return
    }

    # インデックスの削除（時間がかかることがある）は別スレッドで行う。一覧からの除去と設定の保存は、削除できてから行う
    # （ワークスペースに届かないときは、一覧も設定も変えずに失敗を知らせる）
    # （終わるまでの間に一覧が読み直されると、行は別のオブジェクトになる。名前で探して外す）
    startIndexStoreJob "delete" $item.Name "" @() {
        $removed = @($script:targetItems | Where-Object { testSameName $_.Name $script:indexJobName })[0]
        if ($removed) { $script:targetItems.Remove($removed) | Out-Null }
        saveTargets
        updateIndexSourceFile
        updateIndexListView
        setStatus "インデックス [$($script:indexJobName)] を削除しました"
    }
}
