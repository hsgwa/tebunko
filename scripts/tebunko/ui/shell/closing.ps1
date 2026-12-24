# startGui の一部: 閉じるときの処理（closeTimer・enterIndexingStopFlow・Closing）。startGui の中で読み込む。

    # 閉じるときの順番（docs/design/structure/closing.md「閉じるときの順番」）。インデックス作成は画面のプロセスのスレッドで動くため、
    # 止めてから閉じる。止め終わるまで閉じるのを保留し、closeTimer が終わりを待ってから閉じ直す。
    # 閉じる状態（待っている・待ち終えた・期限など）は枠の入れ物（shell\app_flags.ps1 の getCloseState・setCloseState）に置く
    ${closeWaitSeconds} = 60        # インデックス作成が止まるのを待つ時間。過ぎたら Office を止めて、さらに closeKillWaitSeconds 待つ
    ${closeKillWaitSeconds} = 15

    $script:closeTimer = newTimer 500 {
        safeQuiet {
            $now = Get-Date
            $indexing = isIndexing
            $close = getCloseState
            if ($indexing) {
                # 待つ間のダイアログの棒と、強制終了までの秒読みを書き換える
                try { updateIndexingWait (getIndexingProgress) ($close.Deadline - $now).TotalSeconds } catch { }
            }
            if (!$indexing) {
                $script:closeTimer.Stop()
                setCloseState @{ Ready = $true }
                try { closeIndexingWait } catch { }   # 待つ間のダイアログ → 暗幕 → 本体の窓の順に閉じる（失敗しても本体は閉じる）
                requestWindowClose -Now
            } elseif (!$close.Killed -and $now -gt $close.Deadline) {
                # 取り込み中の Office が応答しない。インデックス作成が起動した Office だけを PID で止める（COM の呼び出しが戻る）
                setCloseState @{ Killed = $true }
                [void]$script:indexingSession.KillOffice()
                setCloseState @{ Deadline = $now.AddSeconds(${closeKillWaitSeconds}) }
            } elseif ($close.Killed -and $now -gt $close.Deadline) {
                # それでも止まらない。スレッドは finally で止める
                $script:closeTimer.Stop()
                setCloseState @{ Ready = $true }
                try { closeIndexingWait } catch { }
                requestWindowClose -Now
            }
        }
    }

    function enterIndexingStopFlow {
        param ([switch]$NoWaitDialog)   # 待つ間のダイアログを出さない（確認で取りやめた後始末の間は、すぐ終わるため）
        # ふだんの「インデックス作成を止めてから閉じる」流れに入る（すでに入っていれば、足りない手順だけ補う）。
        # 1 つずつ try で包み、失敗しても残りを進める（finally の IndexingSession.Close の打ち切りに頼らず、
        # 取り込み中のファイルの区切りで止めるため）。閉じる期限（Deadline）は $null のときだけ決め、
        # 途中の失敗で入り直しても延ばし直さない。closeTimer も動いていなければ動かす（M1: ここが抜けていると、
        # 流れの途中の失敗のあとに closeTimer が動かず、外から止める以外に閉じられなくなる）
        writeCloseTrace -Path $script:closeTracePath -Step "enterIndexingStopFlow"
        setCloseState @{ Waiting = $true }
        try { $script:indexingTimer.Stop() } catch { }
        try { $script:indexingSession.Stop() } catch { }
        try { setIndexingStopping $true } catch { }
        try { $ui.IndexingProgressText.Text = "更新を止めています…" } catch { }
        try { $ui.IndexingProgressDetail.Text = "読み取り中のファイルが終わると、画面を閉じます。" } catch { }
        try { setStatus "更新を止めてから閉じます…" } catch { }
        try {
            if ($null -eq (getCloseState).Deadline) {
                setCloseState @{ Deadline = (Get-Date).AddSeconds(${closeWaitSeconds}) }
            }
            if (!$script:closeTimer.IsEnabled) {
                $script:closeTimer.Start()
            }
        } catch { }
        # 待つ間のダイアログは、失敗しても止める流れの邪魔にしない
        if (!$NoWaitDialog) {
            try {
                showIndexingWait "CloseWait"
                updateIndexingWait (getIndexingProgress) ((getCloseState).Deadline - (Get-Date)).TotalSeconds
            } catch { }
        }
    }

    $window.Add_Closing({
        param ($sender, $e)
        writeCloseTrace -Path $script:closeTracePath -Step "Closing"
        $close = getCloseState
        if ($close.Ready) {
            return
        }
        if ($close.Waiting) {
            # 止まるのを待っている間に、もう一度閉じようとした
            $e.Cancel = $true
            return
        }
        try {
            # インデックスの削除・名前の変更の途中で閉じると、設定とインデックスのフォルダの名前が食い違う。終わるまで待って閉じる
            $indexJobClose = getIndexJobCloseAction (testJobFlag "IndexStore") ([bool]$close.AskedDuringIndexJob) (testJobFlag "Moving")
            if ($indexJobClose -eq "waitMove") {
                # ワークスペースを移している途中で閉じると、中身が移動元と移動先に分かれる。止めずに、移し終わってから閉じる
                # （終わりの処理 finishWorkspaceMove が閉じる）。待つ間のダイアログの文だけ「終わったら閉じます」に変える
                holdCloseForJob "workspaceMove"
                $e.Cancel = $true
                # 表示の失敗で、閉じるのを止めたことを取り消さない（catch が Cancel を戻すため、ここで握る）
                try { setStatus (getWorkspaceMoveClosingStatus) } catch { }
                try { updateWaitDialog $script:indexingWait @{ Description = (getWaitDialogView "MovingClose").Description } } catch { }
                return
            }
            if ($indexJobClose -eq "wait") {
                holdCloseForJob "indexStore"
                $e.Cancel = $true
                setStatus (getIndexJobClosingStatus)
                return
            }
            if ($indexJobClose -eq "confirm") {
                # 待っている間にもう一度閉じようとした。ステータスの 1 行は他の表示で消えて見落とされるため、確かめてから閉じる。
                # 確認はこのハンドラの中のモーダル。その間に仕事が終わっても、ここで閉じずに（閉じ途中の窓に Close を呼ばないよう）、戻ってから決める
                $e.Cancel = $true
                $confirm = getIndexJobCloseConfirm
                setCloseState @{ Confirming = $true }
                try {
                    $answer = showConfirm `
                        -title $confirm.Title `
                        -heading $confirm.Heading `
                        -hint $confirm.Hint `
                        -choices @(@{ Text = $confirm.CloseText; Value = $confirm.CloseValue; Danger = $true }) `
                        -cancelText $confirm.CancelText
                } finally {
                    setCloseState @{ Confirming = $false }
                }
                if ((getIndexJobCloseAfterConfirm ([string]$answer) (testJobFlag "IndexStore")) -eq "close") {
                    setCloseState @{ AfterIndexJob = $false }
                    requestWindowClose -Ready
                }
                return
            }
            setCloseState @{ AfterIndexJob = $false }
            # インデックス作成は画面のプロセスで動いているため、画面を閉じるときは止める
            if (isIndexing) {
                if ((getIndexingCloseAction ([bool]$script:indexingCanceledAtConfirm) ($null -ne $script:indexingRestart)) -eq "stop") {
                    # 確認のダイアログで取りやめた後始末の間。失うものが無いので、聞かず、待つ間のダイアログも出さずに止めてから閉じる
                    $e.Cancel = $true
                    enterIndexingStopFlow -NoWaitDialog
                    return
                }
                $stopConfirm = getIndexingCloseConfirm
                $answer = showConfirm `
                    -title $stopConfirm.Title `
                    -heading $stopConfirm.Heading `
                    -hint $stopConfirm.Hint `
                    -choices @(@{ Text = $stopConfirm.StopText; Value = $stopConfirm.StopValue; Careful = $true }) `
                    -cancelText $stopConfirm.CancelText
                $e.Cancel = $true
                if ($answer -ne $stopConfirm.StopValue -or !(isIndexing)) {
                    if ($answer -eq $stopConfirm.StopValue) {
                        # 聞いている間に終わった
                        requestWindowClose -Ready
                    }
                    return
                }
                enterIndexingStopFlow
                return
            }
            if ($script:search) {
                cancelSearch
            }
            closeFileWatches
        } catch {
            # 知らせる処理自体が失敗しても、閉じ方の分岐へは必ず進む（R1）
            try { reportUnexpectedError "画面を閉じる途中" $_ } catch { }
            $stillIndexing = $true
            try {
                $stillIndexing = isIndexing
            } catch {
                # isIndexing 自体が失敗したときは、安全な側（止める流れ）に倒す
                $stillIndexing = $true
            }
            if (!$stillIndexing -and !(getCloseState).Waiting) {
                # インデックス作成中でなく、まだ止める流れにも入っていなければ、閉じるのを止めない
                $e.Cancel = $false
                return
            }
            # 確認のダイアログは出し直さない。すでに流れの途中（閉じる状態の Waiting が立っている）で
            # 失敗したときも、抜けている手順（closeTimer が動いていないなど）を補う
            $e.Cancel = $true
            enterIndexingStopFlow
        }
    })

    # 閉じると決まったあとに、画面のスレッドの分割（startUiWork）のタイマーと、タイマーの見張り（startTimerHeartbeat）・検索の結果の取り込み（searchTimer と積んである回）を残さない。
    # Add_Closing に置かないのは、閉じるのを取りやめたとき（$e.Cancel = $true）に反映だけが止まるのを避けるため
    # gram 索引を作る裏の仕事も、ここで止めて待たずに片付ける（書きかけの区画は、次に作るときに消える）
    # 頼んだ設定の保存も、ここで書き切る（このあと裏の列は、終わっていない仕事を待たずに片付けるため。Closing は、待ってから閉じ直すときに途中で抜ける）
    $window.Add_Closed({
        try { closeGramBuild } catch { Write-Debug "$_" }
        try { stopAllUiWork; stopSearchPump } catch { Write-Debug "$_" }
        try { stopTimerHeartbeat; completeSettingSaves } catch { Write-Debug "$_" }
    })
