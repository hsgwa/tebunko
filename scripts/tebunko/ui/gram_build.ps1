# gram 索引を作る裏の仕事（スレッド 1 つ。BelowNormal）。インデックス作成の回の外で、画面を開いたとき・zip で取り込んだ直後・
# インデックス作成が途中で終わったとき・検索で目録が無いと分かったときに、ワークスペースの gram 索引を本文インデックスに合わせる
# （index/gram_build.ps1 の invokeGramBuild）。始めるか・どこまで合わせるかは判断層（gram_build_view.ps1）が決める。
# 作っている間も検索はでき、目録を置き換えるまでは全部を照合する。
# インデックス作成を始める前・ワークスペースを移す前に止め（stopGramBuild）、画面を閉じたら待たずに片付ける（closeGramBuild）。
# スレッドは初めて作るときに用意する（ネットワークのワークスペースだけを使う利用者には増えない）

$script:gramBuild = @{
    Queue = $null          # BackgroundQueue（スレッド 1 つ）
    Signal = $null         # 動いている仕事の止める印（[hashtable]::Synchronized(@{ Stop })）
    Running = $false
    Reason = $null         # 動いている仕事を頼んだ時機
    Pending = $null        # 動いている間に頼まれた時機（終わったらもう 1 回始める。無ければ $null）
    FinishedAt = $null     # 前の仕事が終わった時刻
    Timer = $null          # 終わりを受け取るタイマー
}

function requestGramBuild {
    # 裏の仕事を頼む（reason は getGramBuildAction の 4 つ）。始めない・後で始めるときは、すぐ戻る
    param (
        [string]$reason
    )

    $state = $script:gramBuild
    $sinceFinish = if ($null -eq $state.FinishedAt) { $null } else { ((Get-Date) - $state.FinishedAt).TotalSeconds }
    $onNetwork = ((getWorkspaceJobQueue @($workspace.Dir)) -eq "network")
    $action = getGramBuildAction $reason $onNetwork ([bool](isIndexingOrPreparing)) (testJobFlag "Moving") $state.Running $sinceFinish
    if ($action -eq "queue") {
        $state.Pending = selectGramBuildPending $state.Pending $reason
        return
    }
    if ($action -ne "start") {
        return
    }
    if ($null -eq $state.Queue) {
        $state.Queue = [BackgroundQueue]::new(1, (getPartLoad lib -then "initWorkspace"), $Host)
        $state.Timer = newTimer 500 { safeQuiet { pollGramBuild } }
    }
    $state.Signal = [hashtable]::Synchronized(@{ Stop = $false })
    $state.Running = $true
    $state.Reason = $reason
    $state.Pending = $null
    postGramBuildJob {
        param ($dir, $signal, $missingOnly)
        # インデックス作成と同じく、利用者が待つもの（画面・検索）より後に回す（スレッドは使い回すので、仕事のたびに下げる）
        [System.Threading.Thread]::CurrentThread.Priority = [System.Threading.ThreadPriority]::BelowNormal
        invokeGramBuild $dir $signal $missingOnly
    } @($workspace.Dir, $state.Signal, (testGramBuildMissingOnly $reason))
}

function postGramBuildJob {
    # scriptBlock（1 つ目の引数）を裏の仕事のスレッドで動かし、終わったら finishGramBuild を画面のスレッドで呼ぶ（startJob と同じ形。
    # tests/meta/ui_thread_io.Tests.ps1 の getStartJobExcludedRanges が、1 つ目の引数を startJob の 1 つ目と同じ扱いで除く）
    param (
        [scriptblock]$scriptBlock,
        [object[]]$arguments
    )

    $state = $script:gramBuild
    # 仕事の例外は、pollBackgroundQueue が型・場所・スタックつきで記録に残す（文脈はこの仕事の名前）
    $state.Queue.Post($scriptBlock.ToString(), $arguments, ${function:finishGramBuild}, $false, "gram 索引を作る裏の仕事")
    $state.Timer.Start()
}

function pollGramBuild {
    # タイマーから呼ぶ。終わった仕事を受け取り（finishGramBuild）、動いている仕事が無ければタイマーを止める
    $state = $script:gramBuild
    if ($null -eq $state.Queue -or (pollBackgroundQueue $state.Queue) -eq 0) {
        if ($null -ne $state.Timer) {
            $state.Timer.Stop()
        }
    }
}

function finishGramBuild {
    # 裏の仕事が終わったとき（画面のスレッド）。作れなかったインデックスは画面エラーの記録に残す（検索は全部を照合するので、利用者には出さない）。
    # 動いている間に頼まれていれば、もう 1 回始める
    param (
        $output,
        [string]$errorText
    )

    $state = $script:gramBuild
    $state.Running = $false
    $state.Reason = $null
    $state.FinishedAt = Get-Date
    $result = if ($null -ne $output -and @($output).Count -gt 0) { @($output)[0] } else { $null }
    $lines = getGramBuildErrorLines $result $errorText
    if ($lines.Count -gt 0) {
        writeErrorLog "gram 索引を作る裏の仕事" $null $lines -kind 裏の仕事
    }
    if ($null -ne $state.Pending) {
        $reason = [string]$state.Pending
        $state.Pending = $null
        requestGramBuild $reason
    }
}

function stopGramBuild {
    # 動いている裏の仕事に止める印を立てる（待たない。仕事は切りのよい所で目録を書かずに終わる）。頼まれていた次の仕事も取りやめる。
    # 止めたものがあれば、後で頼み直すときの時機を返す（全部を合わせる時機を優先する。selectGramBuildPending）。無ければ $null
    $state = $script:gramBuild
    $resume = $state.Pending
    if ($state.Running -and $null -ne $state.Reason) {
        $resume = selectGramBuildPending $resume ([string]$state.Reason)
    }
    $state.Pending = $null
    if ($null -ne $state.Signal) {
        $state.Signal.Stop = $true
    }
    return $resume
}

function closeGramBuild {
    # 画面を閉じるとき。止める印を立て、スレッドを待たずに片付ける（書きかけの区画は一時ファイルのまま残り、次に作るときに消える）
    [void](stopGramBuild)
    $state = $script:gramBuild
    if ($null -ne $state.Timer) {
        $state.Timer.Stop()
    }
    if ($null -ne $state.Queue) {
        $state.Queue.Abandon()
    }
}
