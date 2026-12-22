# ［インデックス管理］タブの判断: 追加・改名・削除と、その仕事の間の排他・閉じるときの判断。
# 画面に触らないため、そのままテストできる（tests\tebunko\ui\index\index_edit_view.Tests.ps1）。

function getIndexStoreJobStatus {
    # インデックスの削除・名前の変更を別スレッドで始めたときのステータス
    param (
        [string]$kind,      # "delete"（削除）か "rename"（名前の変更）
        [string]$name,
        [string]$newName
    )

    if ($kind -eq "rename") {
        return "インデックス [${name}] の名前を [${newName}] に変えています…（共有フォルダでは少し時間がかかります）"
    }
    return "インデックス [${name}] を削除しています…（件数によっては少し時間がかかります）"
}

function getIndexStoreJobFailedStatus {
    # 削除・名前の変更が失敗したときのステータス
    param (
        [string]$kind,
        [string]$name,
        [string]$errorText
    )

    $operation = if ($kind -eq "rename") { "名前の変更" } else { "削除" }
    return "インデックス [${name}] の${operation}に失敗しました：${errorText}"
}

function getBulkDeleteErrorStatus {
    # 削除が失敗した（1 件の削除の失敗と、複数削除が裏の仕事ごと失敗した場合。ワークスペースに届かないなど）ときのステータスと帯の文
    param (
        [string]$errorText
    )

    return "削除に失敗しました：${errorText}"
}

function getBulkDeleteFailedStatus {
    # 複数削除で、閉じるのを待っていて結果のダイアログを出さないときに、失敗があったことをステータスに残す文
    param (
        [int]$failedCount
    )

    return "${failedCount} 件のインデックスは削除できませんでした"
}

function getIndexStoreSourceFolderError {
    # 名前の変更の裏の仕事の戻り値（@{ SourceFolderError }）から、元のフォルダの記録を書けなかった理由を取り出す（書けたなら ""）
    param (
        $output
    )

    foreach ($item in @($output)) {
        if ($item -is [hashtable] -and $item.ContainsKey("SourceFolderError")) {
            return [string]$item.SourceFolderError
        }
    }
    return ""
}

function getIndexJobCloseAction {
    # インデックスの削除・名前の変更の途中で画面を閉じようとしたときの動き。
    #   "wait"    … 閉じずに、終わるまで待って閉じる（1 回目。閉じると設定への反映が抜けて、設定とインデックスのフォルダの名前が食い違うため）
    #   "confirm" … 待っている間にもう一度閉じようとした。待たずに閉じてよいかを確かめる
    #   "proceed" … 仕事が無い。ふつうの閉じ方に進む
    #   "waitMove" … ワークスペースを移している途中。閉じずに、移し終わるまで待って閉じる（途中で止めると移動元と移動先に分かれるため、確認は出さない）
    param (
        [bool]$indexBusy,
        [bool]$alreadyAsked,
        [bool]$workspaceMoving = $false
    )

    if ($workspaceMoving) {
        return "waitMove"
    }
    if (!$indexBusy) {
        return "proceed"
    }
    if ($alreadyAsked) {
        return "confirm"
    }
    return "wait"
}

function getIndexJobCloseConfirm {
    # 待っている間にもう一度閉じようとしたときの確認（showConfirm に渡す文言）
    return @{
        Title      = "変更の途中です"
        Heading    = "インデックスの変更の途中です。閉じますか？"
        Hint       = "いま閉じると、設定とインデックスのフォルダの名前が食い違うことがあります。終わるまで待てば、自動で閉じます。"
        CloseText  = "待たずに閉じる"
        CloseValue = "close"
        CancelText = "終わるまで待つ"
    }
}

function getIndexingCloseAction {
    # インデックスを更新中に画面を閉じようとしたときの動き。
    #   "stop" … 聞かずに、止めてから閉じる。確認のダイアログで取りやめた後始末の間は、1 件も取り込んでいないので、中止して失うものが無い
    #            （拡張子を変えた始め直しの印が残っていても同じ。始め直しは走らずに閉じ、拡張子の設定は確認の中で保存済み）
    #   "ask"  … 今までどおり「中止して閉じますか？」を出す
    param (
        [bool]$CanceledAtConfirm,
        [bool]$RestartPending = $false
    )

    if ($CanceledAtConfirm) {
        return "stop"
    }
    return "ask"
}

function getIndexingCloseConfirm {
    # インデックスを更新中に画面を閉じようとしたときの確認（showConfirm に渡す文言）
    return @{
        Title      = "更新中です"
        Heading    = "インデックスを更新中です。中止して閉じますか？"
        Hint       = "更新したところまでは残ります。次に起動したときに続きから再開できます。"
        StopText   = "中止して閉じる"
        StopValue  = "stop"
        CancelText = "閉じない"
    }
}

function getIndexJobCloseAfterConfirm {
    # 確認から戻ったときの動き（"close" か "stay"）。聞いている間に仕事が終わったなら、答えにかかわらず閉じる
    # （終わったときの「終わったら閉じる」は、確認の間は動かさないため）
    param (
        [string]$answer,
        [bool]$indexBusy
    )

    if (!$indexBusy -or $answer -eq (getIndexJobCloseConfirm).CloseValue) {
        return "close"
    }
    return "stay"
}

function getIndexJobClosingStatus {
    # 削除・名前の変更の途中で閉じようとして、待っているときのステータス
    return "インデックスの変更が終わってから閉じます…（待たずに閉じるには、もう一度閉じる操作をします）"
}

function getWorkspaceMoveClosingStatus {
    # ワークスペースを移している途中で閉じようとして、待っているときのステータス
    return "ワークスペースを移し終わってから閉じます…"
}

function getSourceFolderFileFailedStatus {
    # 元のフォルダの記録（source_folder.txt）を書き直せなかったときのステータス
    param (
        [string]$errorText
    )

    return "元のフォルダの記録を書き直せませんでした：${errorText}"
}

function getIndexJobBlocker {
    # インデックス作成・削除・エクスポート・インポート・ワークスペースの変更は互いに排他（画面の可否の表）。
    # 動いているものがあれば、その名前を返す（無ければ空文字列。空なら操作してよい）
    param (
        [bool]$isIndexing,   # インデックス作成中
        [bool]$indexBusy,    # 前のインデックスの削除・名前の変更中
        [bool]$archiveBusy,  # エクスポート・インポート中
        [bool]$namingBusy = $false,  # ネットワークのワークスペースで、インデックスの名前を裏で決めている間（一覧はまだ空。この間に保存すると、ほかのインデックスが設定から消える）
        [bool]$workspaceMoving = $false,   # ワークスペースの中身を移している間（別スレッド。移動元と移動先の両方を使っている）
        [bool]$indexerUnchecked = $false   # ほかのインデックス作成が動いていないかを確かめられなかった（鍵のファイルを調べて例外になった。安全な側に倒して止める）
    )

    if ($workspaceMoving) {
        return "ワークスペースの移動中"
    }
    if ($isIndexing) {
        return "インデックス作成中"
    }
    if ($indexerUnchecked) {
        return "インデックス作成の確認不能"
    }
    if ($namingBusy) {
        return "インデックス名の決定中"
    }
    if ($indexBusy) {
        return "削除・名前の変更中"
    }
    if ($archiveBusy) {
        return "エクスポート・インポート中"
    }
    return ""
}

function getJobGates {
    # 画面をまたぐ仕事の旗（shell\app_flags.ps1 の getJobFlags の写し）とインデックス作成中かから、操作の可否をまとめて決める。
    #   Blocker: 動いている処理の名前（getIndexJobBlocker。空なら操作してよい）。作成の前の確かめ中と extraIndexing も「インデックス作成中」とみなす
    #   ReadAllowed・ContentOperable: testIndexReadAllowed・testMainContentOperable の答え
    #   IndexingStartAllowed: インデックス作成を始めてよいか（startIndexing の入口。作成中・作成の前の確かめ中・インデックス名の決定中だけで断る）
    #   OtherJobRunning: 作成のほかの仕事の旗が 1 つでも上がっているか（［すべて更新］を押せなくする）
    #   Flags: 受け取った旗
    param (
        [hashtable]$jobs,          # Preparing・IndexStore・Archive・Naming・Moving（どれも [bool]）
        [bool]$indexing,           # インデックス作成中（isIndexing）
        [bool]$extraIndexing = $false,
        [bool]$indexerUnchecked = $false
    )

    $preparing = [bool]$jobs.Preparing
    $indexStore = [bool]$jobs.IndexStore
    $archive = [bool]$jobs.Archive
    $naming = [bool]$jobs.Naming
    $moving = [bool]$jobs.Moving
    $indexingOrPreparing = $indexing -or $preparing
    return @{
        Blocker              = (getIndexJobBlocker ($indexingOrPreparing -or $extraIndexing) $indexStore $archive $naming $moving $indexerUnchecked)
        ReadAllowed          = (testIndexReadAllowed $moving)
        ContentOperable      = (testMainContentOperable $moving)
        IndexingStartAllowed = -not ($indexingOrPreparing -or $naming)
        OtherJobRunning      = $indexStore -or $archive -or $preparing -or $naming -or $moving
        Flags                = $jobs
    }
}

function getCloseHoldTake {
    # 仕事が終わったときに、閉じる待ちをどう下ろすか。@{ Held（いま閉じてよい）; Changes（閉じる状態に書く値） }
    #   indexStore: 「途中で閉じようとした」はいつも下ろす。確認（待たずに閉じるか）を出している間は閉じず、「終わったら閉じる」を残す
    #               （確認のモーダルの中で窓を閉じると壊れるため。確認から戻った Closing が決める）。そうでなければ「終わったら閉じる」を読んで下ろす
    #   workspaceMove: 「移し終わったら閉じる」を読んで下ろす
    param (
        [string]$kind,
        [hashtable]$close   # 閉じる状態の写し（shell\app_flags.ps1 の getCloseState）
    )

    switch ($kind) {
        "indexStore" {
            if ([bool]$close.Confirming) {
                return @{ Held = $false; Changes = @{ AskedDuringIndexJob = $false } }
            }
            return @{ Held = [bool]$close.AfterIndexJob; Changes = @{ AskedDuringIndexJob = $false; AfterIndexJob = $false } }
        }
        "workspaceMove" {
            return @{ Held = [bool]$close.AfterWorkspaceMove; Changes = @{ AfterWorkspaceMove = $false } }
        }
    }
    throw "閉じるのを待つ仕事の種類が不明です: $kind"
}

function testIndexReadAllowed {
    # インデックス・設定を読む操作（検索を始める・F5 で読み直す・窓を前に出したときの読み直し）をしてよいか。
    # ワークスペースの中身を移している間は、移動元と移動先の両方を移す側が使っているため、キー操作でも始めない
    param (
        [bool]$workspaceMoving = $false
    )

    return -not $workspaceMoving
}

function testMainContentOperable {
    # ナビと中身（画面）の操作を受け付けてよいか。ワークスペースの中身を移している間は受け付けない
    # （マウスもキーも、設定・インデックス・検索の入口のどれからも書き込み・読み込みを始めさせない。待つ間のダイアログ自身は別の窓なので影響しない）
    param (
        [bool]$workspaceMoving = $false
    )

    return -not $workspaceMoving
}

function getIndexJobBlockedMessage {
    # 排他で操作をできないときのメッセージ（blocker は getIndexJobBlocker の結果。空なら空文字列）
    param (
        [string]$blocker,
        [string]$operation,  # "追加" "編集" "削除" "エクスポート" "インポート" "ワークスペースの変更"
        [string]$detail = "" # 確認不能のときの、調べて分かった理由（例外の文面）
    )

    if ($blocker -eq "") {
        return ""
    }
    if ($blocker -eq "インデックス作成の確認不能") {
        return "ほかのインデックス作成が動いていないかを確かめられませんでした（${detail}）。インデックス作成が終わっていることを確かめてから、やり直してください。"
    }
    if ($operation -eq "ワークスペースの変更") {
        if ($blocker -eq "ワークスペースの移動中") {
            return "ワークスペースを移している間は、もう一度変えられません。終わるまでお待ちください。"
        }
        if ($blocker -eq "インデックス作成中") {
            return "更新中はワークスペースを変えられません。更新が終わるまでお待ちください（［中止］で止められます）。"
        }
        if ($blocker -eq "削除・名前の変更中") {
            return "前のインデックスの削除・名前の変更が終わるまでお待ちください。"
        }
        if ($blocker -eq "インデックス名の決定中") {
            return "インデックスの一覧を読み込んでいます。終わるまでお待ちください。"
        }
        return "エクスポート・インポートが終わるまでお待ちください。"
    }
    if ($blocker -eq "インデックス作成中") {
        return "更新中はインデックスを${operation}できません。更新が終わるまでお待ちください（［中止］で止められます）。"
    }
    return "${blocker}は${operation}できません。終わるまでお待ちください。"
}

function getIndexDeleteConfirmMessage {
    # インデックスを削除する確認の文。@{ Heading; Body }（showConfirm の heading と hint に渡す）
    #   1 件: 「営業」のインデックスを削除しますか？
    #   2 件以上: 選んだ N 件のインデックスを削除しますか？ ／ 名前を 3 つまで並べ、4 つ目からは「ほか N 件」にまとめる
    # 空の名前は数えない
    param (
        [string[]]$names
    )

    $names = @($names | Where-Object { $_ })
    $note = "元のファイルは削除されません。"
    if ($names.Count -le 1) {
        $name = if ($names.Count -eq 1) { $names[0] } else { "" }
        return @{ Heading = "「${name}」のインデックスを削除しますか？"; Body = $note }
    }
    $shown = @($names | Select-Object -First 3 | ForEach-Object { "「$_」" }) -join ""
    $others = $names.Count - 3
    $list = if ($others -ge 1) { "${shown}ほか {0:#,0} 件" -f $others } else { $shown }
    return @{
        Heading = "選んだ {0:#,0} 件のインデックスを削除しますか？" -f $names.Count
        Body = "${list}を削除します。${note}"
    }
}

function getIndexBulkResultView {
    # まとめてのエクスポート・削除の終わりに出す文言（仮）。results は 1 件ごとの @{ Name; Ok; Reason }
    #   operation: "エクスポート" / "削除"
    # @{ Status（ステータスバーの 1 行）; HasFailure; FailureHeading; FailureDetail（失敗した名前と理由の一覧）}
    param (
        [string]$operation,
        [object[]]$results
    )

    $results = @($results | Where-Object { $null -ne $_ })
    $failed = @($results | Where-Object { !$_.Ok })
    $okCount = $results.Count - $failed.Count
    if ($failed.Count -eq 0) {
        return @{ Status = "${okCount} 件のインデックスを${operation}しました"; HasFailure = $false; FailureHeading = ""; FailureDetail = "" }
    }
    return @{
        Status = "${operation}: ${okCount} 件成功・$($failed.Count) 件失敗"
        HasFailure = $true
        FailureHeading = "$($failed.Count) 件のインデックスを${operation}できませんでした（残りは終わっています）。"
        FailureDetail = ($failed | ForEach-Object { "「$($_.Name)」: $($_.Reason)" }) -join "`n"
    }
}

function testSameFolderPath {
    # 2 つのフォルダパスが同じ書き方のフォルダか（normalizeFolderPath で整えて、大文字・小文字を区別せずに比べる）。
    # ディスクを読まない（入力のたびに画面のスレッドで呼ぶため）。ドライブの割り当てだけが違うパス（Z:\売上 と UNC）は同じと見分けられず、
    # 「違う」になる（名前を拒む側に倒れるだけで、データは消えない）。どちらかが空なら違う
    param (
        [string]$a,
        [string]$b
    )

    $x = normalizeFolderPath $a
    $y = normalizeFolderPath $b
    return ($x -ne "" -and $y -ne "" -and [string]::Equals($x, $y, [System.StringComparison]::OrdinalIgnoreCase))
}

function getBlockedIndexNames {
    # 設定から外れたまま残してあるインデックスの名前のうち、folder には付けられないもの（大文字・小文字を区別しない Hashtable。
    # キーが名前、値が理由: "detached" = 取り込み一覧に前回のフォルダの行がある（［すべて更新］の確認に「削除予定」で出る）、
    # "unknown" = 行が無く置き場にだけある（前回のフォルダが分からず、「削除予定」にも出ない））。
    # 外れたインデックスと同じ名前を別のフォルダに付けると、次の更新で前の中身が「無くなったファイル」として確認なしに消えるため。
    #   items    : 今の画面の一覧（Name を持つ行）。名前が一覧にあるものは対象外（一覧の名前の重なりとして別に拒む）
    #   leftovers: getWorkspaceIndexFolders の結果（@{ Name; Path }）。$null なら何も拒まない
    #   folder   : 名前を付けようとするフォルダ。前回の行のフォルダと同じなら付けられる（同じフォルダに名前を戻す操作は通す）。
    #              省くと、残っているものはすべて付けられない（フォルダが決まっていないとき）。前回の行が無い（Path が空の）ものは常に付けられない
    param (
        $items,
        $leftovers = $null,
        [string]$folder = ""
    )

    $listed = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($items)) {
        if ($item -and $item.Name) {
            [void]$listed.Add([string]$item.Name)
        }
    }
    $blocked = New-Object System.Collections.Hashtable ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($left in @($leftovers)) {
        if (!$left -or !$left.Name -or $listed.Contains([string]$left.Name)) {
            continue
        }
        if ($left.Path -and (testSameFolderPath $left.Path $folder)) {
            continue
        }
        $blocked[[string]$left.Name] = $(if ($left.Path) { "detached" } else { "unknown" })
    }
    # そのまま返すと展開されるため、, を付けて Hashtable のまま返す（getUsedIndexNames と同じ理由）
    return , $blocked
}

function testIndexEditInput {
    # 追加と詳細欄の編集の入力を調べ、直してほしい内容を返す（問題なければ空文字列）
    param (
        [string]$path,   # 入力された元のフォルダ
        [string]$name,   # 入力されたインデックス名
        $items,          # 今の一覧（Name・Path を持つ行）
        $current = $null, # 編集中の行（重複の判定から外す）
        $leftovers = $null # 設定から外れたまま残してあるインデックス（getWorkspaceIndexFolders の結果。省くと調べない）
    )

    $folder = normalizeFolderPath $path
    if ($folder -eq "") {
        return "元のフォルダを指定してください。"
    }
    $conflict = getIndexFolderConflict $folder @($items | Where-Object { $_ -ne $current })
    if ($conflict -ne "") {
        return $conflict
    }
    # @(getUsedIndexNames ...) と直接書くと集合が 1 要素の配列に入るだけなので、変数に受けてから配列にする
    $usedNames = getUsedIndexNames $items $current
    $message = testIndexName $name.Trim() @($usedNames)
    if ($message -ne "") {
        return $message
    }
    $blocked = getBlockedIndexNames $items $leftovers $folder
    if ($blocked.Contains($name.Trim())) {
        if ($blocked[$name.Trim()] -eq "unknown") {
            return "「$($name.Trim())」は、作業フォルダに同じ名前のインデックスがあるため使えません。別の名前を付けてください。"
        }
        return "「$($name.Trim())」は、設定から外したインデックスが残っているため、このフォルダには使えません。別の名前を付けるか、［すべて更新］の確認に「削除予定」として出るインデックスを削除してから付けてください。"
    }
    return ""
}
