# startGui の一部: ウィンドウのイベント（Activated・PreviewKeyDown・Loaded・ContentRendered）。startGui の中で読み込む。

    function reloadTargetsIfChanged {
        # 設定ファイルの印が変わったとき、クロール対象フォルダがほかの画面で変更されていれば読み直す。読み直したら $true
        if ((getTargetsKey @(getTargetFolders)) -ne $script:savedTargets) {
            loadTargets
            setStatus "インデックス一覧がほかで変更されたため、読み直しました"
            return $true
        }
        return $false
    }

    function checkSettingsStamp {
        # 設定ファイルの今の印を前回と比べ、違うときだけ読み直しを調べる（印が同じなら getTargetFolders を呼ばない）
        param ([string]$Stamp)

        if ($Stamp -eq [string]$script:settingsStamp) {
            return $false
        }
        $script:settingsStamp = $Stamp
        return (reloadTargetsIfChanged)
    }

    function onWindowActivated {
        # 窓が前面に戻ったとき。設定ファイル・取り込み一覧は、見張り（file_watch.ps1）の合図があるときだけ調べる。
        # 見張りが無い（ネットワーク・作れなかった）ときと、前に印を比べてから 60 秒たったとき（合図の取りこぼしの保険）も調べる
        if (!$script:startupLoaded) {
            return
        }
        if (!(testIndexReadAllowed ([bool]$script:workspaceMoving))) {
            return
        }
        safe {
            $settingsSignal = testFileWatchSignaled $script:settingsWatch
            $statusSignal = testFileWatchSignaled $script:statusWatch
            $due = ($null -eq $script:lastStampCheck) -or (((Get-Date) - $script:lastStampCheck).TotalSeconds -ge 60)
            $changed = $false
            if ($script:settingsOnNetwork) {
                # ネットワークの設定ファイルは、画面のスレッドで触らず、裏で印を取る（保険の間隔でだけ）
                if ($due) {
                    startJob {
                        param ($path)
                        getFileStamp $path
                    } @([string]${settingsFile}) {
                        param ($output, $errorText)
                        if (!$errorText -and $output -and $output.Count -gt 0) {
                            if (checkSettingsStamp ([string]$output[0])) {
                                updateSearchTarget
                            }
                        }
                    } (getWorkspaceJobQueue @([string]${settingsFile}))
                }
            } elseif ($settingsSignal -or $null -eq $script:settingsWatch -or $due) {
                $changed = checkSettingsStamp (getFileStamp ${settingsFile})
            }
            # フォルダの有無は別スレッドで調べる（届かないネットワークのフォルダで画面が固まらないように）
            refreshFolderStatus
            if (!(isIndexing) -and ($statusSignal -or $null -eq $script:statusWatch -or $due)) {
                refreshIndexingState -SkipIfUnchanged
                refreshGramMigration
            }
            # 60 秒の起点は、保険で調べたときだけ進める（合図や見張りが無いことで調べたときに進めると、
            # 見張りの無いネットワークの設定ファイルが、前面復帰を 60 秒より短い間隔で繰り返す間、調べられない）
            if ($due) {
                $script:lastStampCheck = Get-Date
            }
            if ($changed) {
                updateSearchTarget
            }
        }
    }

    $window.Add_Activated({ onWindowActivated })

    function onWindowPreviewKeyDown {
        # 窓のキー（Ctrl+Tab・F5・Ctrl+F など）の入口。modifiers は押されている修飾キー（テストでは差し替える）
        param (
            $sender,
            $e,
            $modifiers = [System.Windows.Input.Keyboard]::Modifiers
        )

        $ctrl = ($modifiers -band [System.Windows.Input.ModifierKeys]::Control) -ne 0
        $shift = ($modifiers -band [System.Windows.Input.ModifierKeys]::Shift) -ne 0
        # Alt などが混ざったキーは、これまでどおり扱わない
        $others = $modifiers -band (-bnot ([System.Windows.Input.ModifierKeys]::Control -bor [System.Windows.Input.ModifierKeys]::Shift))
        if ($others -ne 0) { return }
        if (!(testMainContentOperable ([bool]$script:workspaceMoving))) {
            # ワークスペースの中身を移している間は、窓のキー（Ctrl+Tab・F5・Ctrl+F など）を受けない
            $e.Handled = $true
            return
        }
        $action = getShortcutAction ([string]$e.Key) $ctrl $shift (getCurrentScreen)
        if (invokeShortcutAction $action) {
            $e.Handled = $true
        }
    }

    $window.Add_PreviewKeyDown({
        param ($sender, $e)
        onWindowPreviewKeyDown $sender $e
    })

    $window.Add_Loaded({
        markTrace "startup" "04 画面の組み立て（Loaded）"
        safe {
            if ((getCurrentScreen) -eq "SearchTab") {
                $ui.WordBox.Focus() | Out-Null
            }
            # 起動時のお知らせを開いている間は、前回残った Office の確認を出さず、閉じたあとに出す（leftover_dialog.ps1）
            $script:leftoverNoticesOpen = $true
            try {
                if ($script:settingsRecovery) {
                    closeSplash
                    showMessage (getSettingsRecoveryMessage $script:settingsRecovery) "OK" "Warning" | Out-Null
                }
                if ($script:workspaceBlock) {
                    # 知らせを読む間、起動中の表示が裏に残らないように先に閉じる
                    closeSplash
                    showMessage $script:workspaceBlock "OK" "Warning" | Out-Null
                }
            } finally {
                $script:leftoverNoticesOpen = $false
            }
            resumeLeftoverPrompt
        }
    })

    # 画面を描き終わったら、起動中の表示を閉じ、一覧の読み込みと別スレッドでの集計を始める。
    # ウィンドウを出す前に行うと、そのぶん画面が出るのが遅れるため（一覧は読み込むまで空で出る）
    $window.Add_ContentRendered({
        markTrace "startup" "05 窓が出る（ContentRendered）"
        closeSplash
        # 描いた画面が映ってから読み込むよう、描画より優先度の低い Background で行う
        $window.Dispatcher.BeginInvoke([action]{ safe { loadStartupData } }, [System.Windows.Threading.DispatcherPriority]::Background) | Out-Null
    })
