# 画面のタイマーの心拍の判定・記録の上限・記録の文（scripts/shared/ui/timer_heartbeat_view.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\ui\timer_heartbeat_view.ps1"
}

Describe "getTimerHeartbeatAction" -Tag Unit {
    # 間隔 1000・上限 3000。今は 100000 ミリ秒
    It "心拍から <sinceTick> ミリ秒・前の確かめから <sinceCheck> ミリ秒なら <expected>" -TestCases @(
        @{ sinceTick = 0;     sinceCheck = 1000; expected = "Ok" }
        @{ sinceTick = 2999;  sinceCheck = 1000; expected = "Ok" }
        @{ sinceTick = 3000;  sinceCheck = 1000; expected = "Lost" }
        @{ sinceTick = 60000; sinceCheck = 2000; expected = "Lost" }
        @{ sinceTick = 60000; sinceCheck = 2001; expected = "Blocked" }
        @{ sinceTick = 5000;  sinceCheck = 5000; expected = "Blocked" }
        @{ sinceTick = -1000; sinceCheck = 1000; expected = "Ok" }
    ) {
        getTimerHeartbeatAction (100000 - $sinceTick) (100000 - $sinceCheck) 100000 1000 3000 | Should -Be $expected
    }

    It "初めての確かめ（前の確かめが無い）は、心拍だけで決める" {
        getTimerHeartbeatAction 97000 -1 100000 1000 3000 | Should -Be "Lost"
        getTimerHeartbeatAction 99000 -1 100000 1000 3000 | Should -Be "Ok"
    }
}

Describe "testTimerLogAllowed" -Tag Unit {
    It "書いた数 <count>・前の記録から <since> ミリ秒（-1 は記録なし）なら <expected>" -TestCases @(
        @{ count = 0; since = -1;    expected = $true }
        @{ count = 1; since = 59999; expected = $false }
        @{ count = 1; since = 60000; expected = $true }
        @{ count = 4; since = 60000; expected = $true }
        @{ count = 5; since = 60000; expected = $false }
    ) {
        $last = if ($since -lt 0) { -1 } else { 200000 - $since }
        testTimerLogAllowed $count $last 200000 | Should -Be $expected
    }
}

Describe "getTimerLostLogText" -Tag Unit {
    It "時刻・来ていなかった秒数（0.1 秒単位）・直前の確かめの間隔を書く" {
        $at = [datetime]::new(2026, 1, 2, 3, 4, 5, 678)
        getTimerLostLogText 1000 13345 $at @(1000, 1020) | Should -Be "03:04:05.678 画面のタイマーの心拍が 12.3 秒来ていなかったため、心拍のタイマーを始め直しました（直前の確かめの間隔: 1.0 秒・1.0 秒）"
    }

    It "直前の確かめが無いときは「なし」と書く" {
        getTimerLostLogText 0 3000 ([datetime]::new(2026, 1, 2)) @() | Should -Be "00:00:00.000 画面のタイマーの心拍が 3.0 秒来ていなかったため、心拍のタイマーを始め直しました（直前の確かめの間隔: なし）"
    }
}