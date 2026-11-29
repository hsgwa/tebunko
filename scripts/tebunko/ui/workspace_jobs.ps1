# ワークスペースの中を調べる処理のうち、起動と切り替えで使うもの。
# ワークスペースが届かないネットワークの場所にあっても画面が止まらないよう、裏の列で調べる（ネットワークの場所なら network の列）。

$script:legacyIndexMessage = ""               # 前の版のインデックスが見つかったときの知らせ（無ければ空）
$script:legacyIndexRequest = @{ Value = 0 }   # 調べの依頼番号（新しい依頼が出たら、前の依頼の結果は捨てる）

function testStartupIndexExists {
    # 起動時の画面を選ぶために、インデックスがあるかを調べる。
    # ネットワークの場所は、画面のスレッドで調べない（届かないと止まる）。ある前提で［検索］を開き、
    # 中身の有無は［検索］の画面が裏で調べる
    param (
        [string]$dir
    )

    if (testNetworkPath $dir) {
        return $true
    }
    return (testIndexExists)
}

function applyLegacyIndexMessage {
    # 前の版のインデックスの知らせを覚えて、あればステータスに出す（起動時に別の知らせを出しているときは出さない）
    param (
        [string]$message
    )

    $script:legacyIndexMessage = $message
    if ($message -and !$script:workspaceBlock) {
        setStatus $message
    }
}

function refreshLegacyIndexMessage {
    # 今のワークスペースに前の版のインデックスがあるかを調べ、知らせを $script:legacyIndexMessage に入れる。
    # 場所がローカルでもネットワークでも、画面のスレッドでは調べず、裏の列で調べて、分かったらステータスに出す
    $dir = [string]$workspace.Dir
    $script:legacyIndexMessage = ""
    $requestBox = $script:legacyIndexRequest
    $requestBox.Value++
    $requestId = $requestBox.Value

    $apply = ${function:applyLegacyIndexMessage}   # 終わったときの処理は、関数を変数に取って呼ぶ（クロージャからは関数の名前を引けないため）
    startJob {
        param ($dir)
        getLegacyIndexMessage $dir (getLegacyIndexState $dir).HasLegacyIndex
    } @($dir) {
        param ($output, $errorText)
        if ($requestId -ne $requestBox.Value -or $errorText -or !$output -or $output.Count -eq 0) {
            # 待っている間にワークスペースを切り替えた・調べられなかった。知らせは出さない
            return
        }
        & $apply ([string]$output[0])
    }.GetNewClosure() (getWorkspaceJobQueue $dir)
}

$script:gramMigrationAsked = $false   # 前の版の gram 索引を作り直す確認を、この起動で出したか（1 回だけ出す）

function refreshGramMigration {
    # 前の版（版 1）の gram 索引があるインデックスを裏の列で探し、見つかれば作り直すかの確認を 1 回だけ出す。
    # 起動時（loadStartupData）と、窓の前面復帰の読み直し（onWindowActivated）で呼ぶ。出したあとは、何もしない
    if ($script:gramMigrationAsked -or $script:workspaceBlock -or (isIndexingOrPreparing)) {
        return
    }
    $dir = [string]$workspace.Dir
    $apply = ${function:offerGramMigration}   # 終わったときの処理は、関数を変数に取って呼ぶ（クロージャからは関数の名前を引けないため）
    startJob {
        param ($indexRoot, $gramRoot)
        , @(findLegacyGramIndexNames $indexRoot $gramRoot)
    } @([string]$workspace.IndexDir, [string]$workspace.GramDir) {
        param ($output, $errorText)
        if ($errorText -or !$output -or $output.Count -eq 0) {
            return
        }
        & $apply @(@($output) | ForEach-Object { $_ })
    }.GetNewClosure() (getWorkspaceJobQueue $dir)
}

function offerGramMigration {
    # 前の版の gram 索引（names）の作り直しを尋ねる。［作り直す］ならインデクサの「索引だけ作る」回を始め、［あとで］なら何もしない
    param (
        [string[]]$names
    )

    if (!(testGramMigrationOffer $names $script:gramMigrationAsked ([bool](isIndexingOrPreparing)))) {
        return
    }
    $script:gramMigrationAsked = $true
    $text = getGramMigrationConfirm $names
    $answer = showConfirm -title $text.Title -heading $text.Heading -hint $text.Hint -choices @(@{ Text = $text.StartText; Value = "start" }) -cancelText $text.CancelText
    if ($answer -ne "start") {
        setStatus $text.SkippedStatus
        return
    }
    startGramRebuild
}
