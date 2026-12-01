# 画面のタイマー（DispatcherTimer）が止まったままになったかの判定と、張り直したときの記録の文（判断層。画面に触らない）。
# 画面に出す部分（心拍のタイマー・確かめの仕事を積む外のスレッド・張り直し）は shell.ps1 の startTimerHeartbeat。
# WPF は全部の DispatcherTimer を 1 つの Win32 のタイマーで動かす。UI オートメーションの問い合わせが続くと、それが失われて
# 全部のタイマーが止まったまま戻らないことがある（docs/design/gui/responsiveness.md「タイマーが止まったときの張り直し」）。

function getTimerHeartbeatAction {
    # 確かめの仕事 1 回で何をするか。時刻はどれも UTC の Ticks。
    #   lastTickTicks: 心拍のタイマーが最後に Tick した時刻（0 以下は「まだ無い」）
    #   lastCheckTicks: 前の確かめの仕事が動いた時刻（0 以下は「初めて」）
    # 返す値:
    #   "Blocked": 前の確かめから intervalMilliseconds の 2 倍より長くたった。画面のスレッドが別の仕事で塞がっていて、
    #              心拍も確かめも遅れただけなので張り直さない（心拍の待ちを今から数え直す）
    #   "Rearm": 確かめは間に合っているのに、心拍が limitMilliseconds 以上来ていない（タイマーが止まった）。張り直す
    #   "Ok": それ以外
    param (
        [long]$lastTickTicks,
        [long]$lastCheckTicks,
        [long]$nowTicks,
        [int]$intervalMilliseconds,
        [int]$limitMilliseconds
    )

    $tick = [TimeSpan]::TicksPerMillisecond
    if ($lastCheckTicks -gt 0 -and ($nowTicks - $lastCheckTicks) -gt (2 * [long]$intervalMilliseconds * $tick)) {
        return "Blocked"
    }
    if ($lastTickTicks -le 0 -or $nowTicks -lt $lastTickTicks) {
        return "Ok"
    }
    if (($nowTicks - $lastTickTicks) -ge ([long]$limitMilliseconds * $tick)) {
        return "Rearm"
    }
    return "Ok"
}

function getTimerRearmLogText {
    # 張り直したときに記録（gui_error_log.txt）へ書く 1 行。止まっていた時間は 0.1 秒単位
    param (
        [long]$lastTickTicks,
        [long]$nowTicks
    )

    $seconds = [Math]::Round(($nowTicks - $lastTickTicks) / [double][TimeSpan]::TicksPerSecond, 1)
    return "画面のタイマーが {0} 秒動いていなかったため、張り直しました" -f $seconds.ToString("0.0", [System.Globalization.CultureInfo]::InvariantCulture)
}