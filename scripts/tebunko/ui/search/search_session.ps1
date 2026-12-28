# 検索の実行（開始・中止・結果の取り込み・終わりの文言）の画面層。検索条件の画面は search_bar.ps1、結果の絞り込みは result_filter.ps1。

# 結果（ヒットした行・ファイルごとの見出し）と表の中身は result_list.ps1
$script:search = $null
$script:lastSearch = $null
$script:postedSearch = $null     # タイマーを待たずに積んである取り込みの 1 回（postSearchPump）の検索。積んでいなければ $null
$script:sourceFolderMaps = newNameTable  # インデックスのフォルダ → インデックス名とクロール対象フォルダの対応（getSourceLocation のキャッシュ）
$script:filterText = ""
# 検索で読んだ本文インデックスのファイルの内容（画面を閉じるまで残し、次の検索では更新の無い本文インデックスのファイルをファイルから読まない）
$script:tsvCache = newTsvTextCache
# 検索の司令のスレッド（画面を開いている間 1 つ。閉じるときに gui.ps1 が Close する）
$script:searchService = newSearchService $script:tsvCache

function startSearch {
    if (!(testIndexReadAllowed (testJobFlag "Moving"))) {
        # ワークスペースの中身を移している間は始めない（待つ間のダイアログの裏でも、Enter・F5 は本体に届く）
        return
    }
    if ($script:search) {
        cancelSearch
        return
    }
    $word = getWordText
    if ($word -eq "") {
        setStatus "検索ワードを入力してください。"
        return
    }
    if (getCurrentWordNotice) {
        # 正規表現が正しくない（吹き出しを出している。始めない）
        return
    }
    $kindBalloon = getSearchKindBalloonText (getFileKindsFromUi)
    setSearchKindBalloon $kindBalloon
    if ($kindBalloon) {
        return
    }

    $option = getSearchOptionFromUi
    saveSearchOption $option
    $useRegex = $option.UseRegex
    # 一致箇所の強調にも、検索と同じ正規表現を使う
    $searchRegex = newSearchRegex $word (!$useRegex) $option.CaseSensitive
    $simpleMatch = $searchRegex.SimpleMatch
    $pattern = $searchRegex.Regex

    $ui.FilterBox.Text = ""
    $script:filterText = ""
    setNoResultTitle ""
    clearResults $word $pattern
    clearDetail
    # 検索対象ツリーでチェックしたフォルダだけを検索する（結果の相対パスは、インデックスのフォルダからのまま）
    $folders = @(getSearchTargets)
    if ($folders.Count -eq 0) {
        setStatus "検索するフォルダに、左の「検索対象」でチェックを付けてください。"
        return
    }

    # 新しく検索を始めるため、待っている元のファイルの確認（別の行）は打ち切る
    cancelPendingSourceLookup

    # 件数の上限は検索ごとに控える（設定の画面で変えても、走っている検索には効かない。打ち切りの文言も、この検索の上限で出す）
    $limit = $script:searchLimit
    $shared = $script:searchService.Request((newSearchRequest $word $simpleMatch $folders $limit $option))
    markSearchSentTrace
    $script:search = @{
        Shared = $shared
        Limit = $limit
        Word = $word; Pattern = $pattern; SimpleMatch = $simpleMatch; UseRegex = $useRegex; Option = $option; Start = Get-Date
    }

    $ui.SearchProgress.Visibility = "Visible"
    $ui.SearchProgress.IsIndeterminate = $true
    $ui.SummaryText.Text = "検索中…"
    $ui.NoHitText.Visibility = "Collapsed"
    $taskbar.ProgressState = "Indeterminate"
    setStatus "検索しています：${word}"
    updateSearchButton
    $script:searchTimer.Start()
}

# 処理の記録（shared/core/trace.ps1）の search・startup。要求を渡した時（司令のスレッドの用意が済んだ時刻と、検索の送り）を控える
function markSearchSentTrace {
    $readyTicks = $script:searchService.GetReadyTicks()
    if ($readyTicks -gt 0) {
        markTrace "startup" "08 検索の司令の用意が済む" -AtTicks $readyTicks
    }
    markTrace "search" "画面: 送り"
    markTrace "startup" "09 検索の送り"
}

function cancelSearch {
    if ($script:search) {
        $script:search.Shared.Stop = $true
        $ui.SummaryText.Text = "中止しています…"
        updateSearchButton
    }
}

function clearSearchView {
    # ワークスペースを変えたとき、前のワークスペースの検索を止め、結果・プレビュー・インデックスの対応を捨てる
    # 待っている元のファイルの確認も打ち切る（前のワークスペースの行は、ここから先は開けない）
    cancelPendingSourceLookup
    $s = $script:search
    if ($s) {
        # 止めた検索のヒットは画面に移さない（司令のスレッドは止まり次第、次の要求に移る）
        $s.Shared.Stop = $true
        $script:search = $null
        $script:searchTimer.Stop()
        $ui.SearchProgress.Visibility = "Collapsed"
        $taskbar.ProgressState = "None"
    }
    $script:lastSearch = $null
    clearExport
    $script:sourceFolderMaps = newNameTable
    $ui.FilterBox.Text = ""
    $script:filterText = ""
    setNoResultTitle ""
    clearResults "" $null
    clearDetail
    $ui.SummaryText.Text = ""
    $ui.NoHitText.Visibility = "Collapsed"
    updateSearchButton
}

function setNoResultTitle {
    # 0 件の画面を、文 title があれば出し、空なら元（結果の一覧とプレビュー）に戻す。文は getNoResultTitle が決める。
    # 下の欄は Hidden にする（場所の高さを変えず、隠した操作にフォーカスを移さない）
    param (
        [string]$title
    )

    $shown = $title -ne ""
    $ui.NoResultTitle.Text = $title
    $ui.NoResultState.Visibility = if ($shown) { "Visible" } else { "Collapsed" }
    foreach ($name in @("ResultListHost", "PreviewSplitter", "PreviewHost")) {
        $ui[$name].Visibility = if ($shown) { "Hidden" } else { "Visible" }
    }
}

function testNoResultShown {
    # 0 件の画面を出しているか（出している間は、［結果を絞り込み］の欄を隠している）
    return ([string]$ui.NoResultState.Visibility -eq "Visible")
}

function addFileNameRun {
    # ファイル名検索のヒット item（matchFileNames）の、どこに一致したか・取り込みに失敗したファイルかを、まとまり run と見出し group に渡して数える（pumpSearch）
    param (
        $group,
        $run,
        $item
    )

    $run.FolderMatch = [bool]$item.FolderMatch
    $run.IngestError = [string]$item.IngestError
    if ($item.IngestFailed) { $group.IngestFailed = $true }
    $script:fileNameHitCount++
}

function pumpSearch {
    # 検索スレッドの結果を表に移し、進み具合を表示する
    $s = $script:search
    if ($null -eq $s) {
        $script:searchTimer.Stop()
        return
    }
    $shared = $s.Shared
    $item = $null
    # この回に最後に足したまとまりと、その見出し（続けて同じ場所のヒットが届くことが多いので、見出しを引かずに足す）
    $last = $null
    $lastGroup = $null
    # 1 回に移す量は件数ではなく時間で区切る（件数で区切ると、ヒットが多いときに画面が 0.5 秒以上止まる）
    $elapsed = [System.Diagnostics.Stopwatch]::StartNew()
    # 名前は序数で比べる（-ceq はソフトハイフンなどだけが違う別の名前を同じとみなす。ヒットごとに通るので関数を呼ばない）
    # C# の部品が使えれば、そちらで分ける。部品の受け持たない形（ファイル名検索のヒットなど）が来たら、この回の残りはここで分ける
    $useScript = !(groupQueuedHits $shared.Queue $elapsed ${searchPumpMilliseconds})
    while ($useScript -and $elapsed.ElapsedMilliseconds -lt ${searchPumpMilliseconds} -and $shared.Queue.TryDequeue([ref]$item)) {
        # ヒットは元のファイルの見出しに、場所ごとのまとまり（Runs）のまま貯めるだけにする。表の行（HitRow）は開いたときなどに作り（ensureRows）、
        # 表への反映は、この 1 回の最後に flushResults でまとめて行う。ヒットごとに通る処理なので、
        # 関数は初めてのファイル・場所のときだけ呼ぶ（呼ぶと、そのぶん結果を表に移すのが遅くなる）
        $single = $item -isnot [hashtable]
        if ($single -and $null -ne $last -and [string]::CompareOrdinal($item.Location, $last.Location) -eq 0 -and [string]::CompareOrdinal($item.Book, $last.Book) -eq 0 -and
                [string]::CompareOrdinal($item.RelPath, $last.RelPath) -eq 0 -and [string]::CompareOrdinal($item.RelDir, $last.RelDir) -eq 0 -and [string]::CompareOrdinal($item.Root, $last.Root) -eq 0) {
            # 直前と同じ元のファイル（見出し）・本文インデックスのファイル・場所の 1 件は、そのまとまりに足すだけ（見出し・場所の表記は直前と同じ。
            # 本文インデックスのファイル 1 つに元のファイルがいくつも入るので、RelPath だけでなく Book・RelDir も比べる）
            $last.LineNumbers.Add([int]$item.LineNumber)
            $last.Lines.Add($item.Line)
            $lastGroup.HitCount++
            $script:hitCount++
            continue
        }
        $relDir = [string]$item.RelDir
        $fileKey = [string]$item.Root + "\" + $relDir + "\" + [string]$item.Book
        $group = $null
        if (!$script:fileGroups.TryGetValue($fileKey, [ref]$group)) {
            $group = newFileGroup $fileKey $relDir $item.Book
        }
        $tail = $null
        if ($group.Runs.Count -gt 0) { $tail = $group.Runs[$group.Runs.Count - 1] }
        if ($single -and $null -ne $tail -and [string]::CompareOrdinal([string]$tail.Location, [string]$item.Location) -eq 0 -and [string]::CompareOrdinal([string]$tail.RelPath, [string]$item.RelPath) -eq 0) {
            # 見出しの Runs の最後のまとまりと同じ本文インデックスのファイル・同じ場所なら、そこに足す（分けたファイルの塊はまたがない）
            $tail.LineNumbers.Add([int]$item.LineNumber)
            $tail.Lines.Add($item.Line)
            $rowCount = 1
        } else {
            # まとまりはそのまま、1 件ずつの形は 1 行のまとまりにして足す（場所ごとに通るので、関数を呼ばずにここで作る）
            $tail = $item
            if ($single) {
                $tail = @{ Root = $item.Root; RelPath = $item.RelPath; RelDir = $item.RelDir; FileName = $item.FileName; Book = $item.Book; Location = $item.Location
                    LineNumbers = [System.Collections.Generic.List[int]]::new(); Lines = [System.Collections.Generic.List[string]]::new() }
                $tail.LineNumbers.Add([int]$item.LineNumber)
                $tail.Lines.Add($item.Line)
            }
            $rowCount = $tail.Lines.Count
            $group.RunStarts.Add($group.HitCount)
            $group.Runs.Add($tail)
        }
        $last = $tail
        $lastGroup = $group
        $group.HitCount += $rowCount
        # 見出しの場所の要約には、ファイル名のヒット（場所が無い）を数えない（判定は testFileNameHit と同じ）
        if ($single -and [int]$item.LineNumber -eq 0 -and [string]$item.Location -eq "") { addFileNameRun $group $tail $item } elseif ($group.AddLocation($item.Location)) {
            addFileGroupLocation $group $item.Book $item.Location
        }
        [void]$script:dirtyGroups.Add($group)
        $script:hitCount += $rowCount
        # 開いている見出し（［すべて開く］の間）の行は、この回の時間の中で作る（flushResults でまとめて作ると、時間で区切れず 1 回が長くなる）
        if ($group.IsExpanded) { ensureDisplayRows $group }
    }
    $budgetUsed = $elapsed.ElapsedMilliseconds -ge ${searchPumpMilliseconds}
    afterPumpSearch $s
    if ($budgetUsed -and !$shared.Queue.IsEmpty) {
        postSearchPump $s
    }
}

function postSearchPump {
    # 1 回の時間を使い切っても移し残りがあるとき、次のタイマー（searchTimer）を待たずに、次の 1 回を画面のスレッドに積む。
    # 優先度は Background（画面のタイマーと同じ）なので、利用者の操作と描画が先に動き、ほかのタイマーも回る。
    # 積むのは 1 つだけ（積んである間にタイマーの回が来ても、重ねて積まない）。タイマーは止めない: 受け渡しの列が空いて次のヒットを待つ間と、
    # 積んだ回が例外で止まったあとは、タイマーが続きを取り出す
    param (
        $s
    )

    if ($null -ne $script:postedSearch) {
        return
    }
    [void]$window.Dispatcher.BeginInvoke([action]{ safeQuiet { runPostedSearchPump } }, [System.Windows.Threading.DispatcherPriority]::Background)
    $script:postedSearch = $s
}

function runPostedSearchPump {
    # postSearchPump で積んだ 1 回。積んだときの検索がもう今の検索でなければ（終わった・捨てた・次の検索に替わった・画面を閉じた）、何もしない
    $posted = $script:postedSearch
    $script:postedSearch = $null
    if ($null -eq $posted -or ![object]::ReferenceEquals($posted, $script:search)) {
        return
    }
    pumpSearch
}

function stopSearchPump {
    # 窓が閉じたあとに、結果の取り込みを残さない（タイマーを止め、積んである回が来ても何もしないようにする）
    $script:searchTimer.Stop()
    $script:search = $null
}

function afterPumpSearch {
    # pumpSearch の 1 回の後半。取り出したヒットを表に反映し（flushResults）、進み具合を出し、検索が終わっていれば finishSearch を呼ぶ。
    # 処理の記録（区分 search）の区切りは、この回に表へ反映するものがあったときだけ置く（何も届かない回で記録を増やさない）
    param (
        $s
    )

    $shared = $s.Shared
    $counts = getFlushTraceCounts
    if ($counts) {
        markTrace "search" "画面: 取り出し終わり（$counts）"
    }
    flushResults
    if ($counts) {
        markTrace "search" "画面: flush の終わり"
    }
    if ($script:hitCount -gt 0 -and !$s.TraceFirstRow) {
        $s.TraceFirstRow = $true
        markTrace "search" "画面: 最初の行"
        markTrace "startup" "10 表に最初の行が出る"
    }
    showSearchProgress $s
    if (!$shared.Finished -and !$script:searchService.IsRunning()) {
        # 司令のスレッドが止まった（lib.ps1 を読み込めなかった等）。次の検索で作り直す
        $shared.Error = $script:searchService.GetFailure()
        reportBackgroundFailure "検索の司令" ($script:searchService.GetFailureRecord())
        $shared.Finished = $true
    }
    if ($shared.Finished -and $shared.Queue.IsEmpty) {
        finishSearch
    }
}

function showSearchProgress {
    # 検索の進み具合（進み具合の棒・タスクバー・件数の文言）を表示する（pumpSearch の 1 回ごと）
    param (
        $s
    )

    $shared = $s.Shared
    if ($shared.Total -gt 0) {
        $ratio = $shared.Done / $shared.Total
        $ui.SearchProgress.IsIndeterminate = $false
        $ui.SearchProgress.Value = $ratio
        $taskbar.ProgressState = "Normal"
        $taskbar.ProgressValue = $ratio
        if (!$shared.Stop) {
            $ui.SummaryText.Text = if ($shared.Truncated) {
                getSearchCountingText $s.Limit ([int]$shared.HitTotal)
            } else {
                getSearchProgressText $script:hitCount
            }
        }
    } elseif ($shared.Total -lt 0 -and !$shared.Stop) {
        # 数え上げの途中。件数が増えていくのが見えれば、止まっていないことが分かる
        $scanned = [int]$shared.Scanned
        $ui.SummaryText.Text = if ($scanned -gt 0) {
            "検索対象のファイルを確認しています…（$($scanned.ToString('N0')) 件）"
        } else {
            "検索対象のファイルを確認しています…"
        }
    }
}

function finishSearch {
    $s = $script:search
    $script:search = $null
    $script:searchTimer.Stop()
    markTrace "search" "画面: 総数"
    markTrace "startup" "11 総数が決まる"
    writeTrace "startup" $workspace.TraceDir -Once
    writeTrace "search" $workspace.TraceDir

    $shared = $s.Shared
    $ui.SearchProgress.Visibility = "Collapsed"
    $taskbar.ProgressState = if (isIndexing) { $taskbar.ProgressState } else { "None" }
    $script:lastSearch = $s
    $seconds = ((Get-Date) - $s.Start).TotalSeconds
    updateSearchButton
    finishResults

    if ($shared.Error) {
        $ui.SummaryText.Text = "検索できませんでした"
        setStatus "検索できませんでした：$($shared.Error)"
        $script:exportPending = $null
        updateExportButton
        return
    }

    # gram 索引の目録が無いインデックスを全部照合した。次の検索から絞れるよう、gram 索引を裏で作る
    if ($shared.GramStale) {
        requestGramBuild "stale"
    }
    $count = $script:hitCount
    $files = $script:fileGroups
    $noResultTitle = getNoResultTitle $shared $count (getNoKindMatchText $s.Option.FileKinds)
    setNoResultTitle $noResultTitle
    # gram 索引では、候補の無いファイルを集めないため、集めた数が 0 でも「インデックスが無い」とは限らない（0 件は下の「一致する結果はありません」）
    if (!$shared.GramUsed -and $shared.IndexTotal -gt 0 -and $shared.Total -eq 0) {
        $ui.SummaryText.Text = getNoKindMatchText $s.Option.FileKinds
    } elseif (!$shared.GramUsed -and $shared.Total -eq 0) {
        $ui.SummaryText.Text = "インデックスが未作成です"
    } elseif ($count -eq 0) {
        # 0 件は、0 件の画面に「一致する結果はありません」を出す（ステータスバーの「検索しました：… 0 件」はそのまま）。
        # 途中で中止して 0 件のときは、0 件の画面にせず、要約と表の空いた所に出す
        $ui.SummaryText.Text = getNoHitText
        if ($noResultTitle -eq "") {
            $ui.NoHitText.Text = getNoHitText
            $ui.NoHitText.Visibility = "Visible"
        }
    } else {
        $ui.SummaryText.Text = getSearchFinishSummaryText $count $files.Count $seconds ([bool]$shared.Truncated) ([int]$shared.HitTotal) $script:fileNameHitCount
    }

    $status = getSearchFinishStatusText $s.Word $count (describeSearchOption $s.Option) ([bool]$shared.Truncated) ([int]$shared.HitTotal) ([bool]$shared.CountTimeout) ([bool]$shared.Cancelled)
    $skippedCount = @($shared.Skipped).Count
    $status += getSkippedContentIndexText $skippedCount
    $missing = @($shared.Folders | Where-Object { !$_.Exists } | ForEach-Object { $_.Path })
    if ($missing.Count -gt 0) {
        $status += "　見つからない検索対象フォルダ：$($missing -join '、')"
    }
    if (isIndexing) {
        $status += "　更新中のため、更新の途中のインデックスを検索しています。"
    }
    setStatus $status
    # 検索の途中で押された出力を始める（ステータスは書き込み中の文言に替わる）
    startPendingExport
}

# 検索結果を表に移す 1 回あたりの時間（ミリ秒）。1 回の間は画面が動かないので、短くする（移し残りは postSearchPump が続ける）
${searchPumpMilliseconds} = 60
$script:searchTimer = newTimer 100 { safeQuiet { pumpSearch } }
