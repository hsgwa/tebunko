# 画面のタイマー（DispatcherTimer）が止まったままになったかの判定と、張り直したときの記録の文（判断層。画面に触らない）。
# 画面に出す部分（心拍のタイマー・確かめの時機・張り直し）は shell.ps1 の startTimerHeartbeat。
# WPF は全部の DispatcherTimer を 1 つの Win32 のタイマーで動かす。UI オートメーションの問い合わせが続くと、それが失われて
# 全部のタイマーが止まったまま戻らないことがある（docs/design/gui/responsiveness.md「タイマーが止まったときの張り直し」）。

function testTimerHeartbeatLost {
    # 心拍のタイマーが最後に Tick した時刻（UTC の Ticks）から、limitMilliseconds 以上たっていれば真。
    # 最後の時刻が無い（0 以下）・今が最後の時刻より前（時計が戻った）なら偽
    param (
        [long]$lastTickTicks,
        [long]$nowTicks,
        [int]$limitMilliseconds
    )

    if ($lastTickTicks -le 0 -or $nowTicks -lt $lastTickTicks) {
        return $false
    }
    return ($nowTicks - $lastTickTicks) -ge ([long]$limitMilliseconds * [TimeSpan]::TicksPerMillisecond)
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