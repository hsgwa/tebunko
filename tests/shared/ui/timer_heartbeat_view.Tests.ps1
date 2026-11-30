# 画面のタイマーの心拍の判定（scripts/shared/ui/timer_heartbeat_view.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\ui\timer_heartbeat_view.ps1"
}

Describe "testTimerHeartbeatLost" -Tag Unit {
    It "最後の Tick から <elapsed> ミリ秒（上限 3000）なら <expected>" -TestCases @(
        @{ last = 1000000000; elapsed = 0;     expected = $false }
        @{ last = 1000000000; elapsed = 2999;  expected = $false }
        @{ last = 1000000000; elapsed = 3000;  expected = $true }
        @{ last = 1000000000; elapsed = 60000; expected = $true }
        @{ last = 0;          elapsed = 60000; expected = $false }
        @{ last = 1000000000; elapsed = -1000; expected = $false }
    ) {
        testTimerHeartbeatLost $last ($last + [long]$elapsed * 10000) 3000 | Should -Be $expected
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