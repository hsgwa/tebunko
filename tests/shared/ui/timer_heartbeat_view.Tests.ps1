# 画面のタイマーの心拍の判定（scripts/shared/ui/timer_heartbeat_view.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\ui\timer_heartbeat_view.ps1"
}

Describe "getTimerHeartbeatAction" -Tag Unit {
    # 時刻はミリ秒で書き、Ticks に直して渡す。間隔 1000・上限 3000。基準は 100000 ミリ秒
    It "心拍から <sinceTick> ミリ秒・前の確かめから <sinceCheck> ミリ秒なら <expected>" -TestCases @(
        @{ sinceTick = 0;     sinceCheck = 1000; expected = "Ok" }
        @{ sinceTick = 2999;  sinceCheck = 1000; expected = "Ok" }
        @{ sinceTick = 3000;  sinceCheck = 1000; expected = "Rearm" }
        @{ sinceTick = 60000; sinceCheck = 2000; expected = "Rearm" }
        @{ sinceTick = 60000; sinceCheck = 2001; expected = "Blocked" }
        @{ sinceTick = 5000;  sinceCheck = 5000; expected = "Blocked" }
        @{ sinceTick = -1000; sinceCheck = 1000; expected = "Ok" }
    ) {
        $now = 100000L * 10000
        getTimerHeartbeatAction ($now - [long]$sinceTick * 10000) ($now - [long]$sinceCheck * 10000) $now 1000 3000 | Should -Be $expected
    }

    It "初めての確かめ（前の確かめが無い）は、心拍だけで決める" {
        $now = 100000L * 10000
        getTimerHeartbeatAction ($now - 3000L * 10000) 0 $now 1000 3000 | Should -Be "Rearm"
        getTimerHeartbeatAction 0 0 $now 1000 3000 | Should -Be "Ok"
    }
}

Describe "getTimerRearmLogText" -Tag Unit {
    It "止まっていた秒数を 0.1 秒単位で書く（<elapsed> ミリ秒 → <seconds> 秒）" -TestCases @(
        @{ elapsed = 3000;  seconds = "3.0" }
        @{ elapsed = 12345; seconds = "12.3" }
    ) {
        getTimerRearmLogText 1000000000 (1000000000 + [long]$elapsed * 10000) | Should -Be "画面のタイマーが $seconds 秒動いていなかったため、張り直しました"
    }
}