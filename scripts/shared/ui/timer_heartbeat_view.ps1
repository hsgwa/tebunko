# 画面のタイマー（DispatcherTimer）が止まったままになったかの判定と、その記録の文・記録の上限（判断層。画面に触らない）。
# 画面に出す部分（心拍のタイマー・確かめの仕事を積む外のスレッド）は shell.ps1 の startTimerHeartbeat。
# 時刻はどれも、見張りを始めてからのミリ秒（Stopwatch）。まだ無い時刻は負の値で表す。
# 止まる仕組みと、確かめたこと・推定は docs/design/gui/responsiveness.md「タイマーが止まったときの見張り」。

function getTimerHeartbeatAction {
    # 確かめの仕事 1 回で何をするか。
    #   lastTickMs: 心拍のタイマーが最後に Tick した時刻
    #   lastCheckMs: 前の確かめの仕事が動いた時刻（負なら初めて）
    # 返す値:
    #   "Blocked": 前の確かめから intervalMs の 2 倍より長くたった。画面のスレッドが別の仕事で塞がっていて、
    #              心拍も確かめも遅れただけと見なす（心拍の待ちを今から数え直す）
    #   "Lost": 確かめは間に合っているのに、心拍が limitMs 以上来ていない（タイマーが止まっている）
    #   "Ok": それ以外
    param (
        [long]$lastTickMs,
        [long]$lastCheckMs,
        [long]$nowMs,
        [int]$intervalMs,
        [int]$limitMs
    )

    if ($lastCheckMs -ge 0 -and ($nowMs - $lastCheckMs) -gt (2 * [long]$intervalMs)) {
        return "Blocked"
    }
    if ($lastTickMs -lt 0 -or $nowMs -lt $lastTickMs) {
        return "Ok"
    }
    if (($nowMs - $lastTickMs) -ge $limitMs) {
        return "Lost"
    }
    return "Ok"
}

function testTimerLogAllowed {
    # 止まりの記録を今書いてよいか。1 回の起動で maxCount 件まで、前の記録から minGapMs 以上あける
    # （問い合わせが続く使い方で、記録が増え続けないように）
    param (
        [int]$loggedCount,
        [long]$lastLogMs,
        [long]$nowMs,
        [int]$maxCount = 5,
        [int]$minGapMs = 60000
    )

    if ($loggedCount -ge $maxCount) {
        return $false
    }
    return ($lastLogMs -lt 0 -or ($nowMs - $lastLogMs) -ge $minGapMs)
}

function getTimerLostLogText {
    # 止まりに気づいたときに記録（gui_error_log.txt）へ書く 1 行。
    #   at: 気づいた時刻（画面に出す時計の時刻）。checkGapsMs: 直前の確かめの間隔（古い順、ミリ秒）
    param (
        [long]$lastTickMs,
        [long]$nowMs,
        [datetime]$at,
        [long[]]$checkGapsMs = @()
    )

    $culture = [System.Globalization.CultureInfo]::InvariantCulture
    $seconds = ([Math]::Round(($nowMs - $lastTickMs) / 1000.0, 1)).ToString("0.0", $culture)
    $gaps = @($checkGapsMs | ForEach-Object { ([Math]::Round($_ / 1000.0, 1)).ToString("0.0", $culture) + " 秒" })
    $gapText = if ($gaps.Count -gt 0) { $gaps -join "・" } else { "なし" }
    return "{0} 画面のタイマーの心拍が {1} 秒来ていなかったため、心拍のタイマーを始め直しました（直前の確かめの間隔: {2}）" -f $at.ToString("HH:mm:ss.fff", $culture), $seconds, $gapText
}