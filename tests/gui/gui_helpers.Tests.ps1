# 画面のスモークテストの共通の関数（tests\gui\gui_helpers.ps1）のうち、画面を起動せずに確かめられるもの。
# gui_helpers.ps1 は、読み込むだけでは画面も UI オートメーションも動かさない（アセンブリを読み込むだけ）。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"
}

Describe "getGuiCrashPatterns" -Tag Unit {
    It "プロセス ID を 10 進・16 進（0x 付き・無し）の 3 通りで返す" -TestCases @(
        @{ ProcessId = 4660;  Expected = @("4660", "0x1234", "1234") }
        @{ ProcessId = 255;   Expected = @("255", "0xff", "ff") }
        @{ ProcessId = 43981; Expected = @("43981", "0xabcd", "abcd") }
    ) {
        $patterns = @(getGuiCrashPatterns $ProcessId)
        $patterns.Count | Should -Be 3
        foreach ($expectedPattern in $Expected) {
            $patterns | Should -Contain $expectedPattern
        }
    }

    It "16 進の記録（大文字）も、-like で見つけられる" {
        $message = "Faulting process id: 0xABCD"
        @(getGuiCrashPatterns 43981 | Where-Object { $message -like "*$_*" }).Count | Should -BeGreaterThan 0
    }
}

Describe "getGuiPollDelay" -Tag Unit {
    It "1 回の調べに <Round> ms かかったら、<Expected> ms 空ける" -TestCases @(
        @{ Round = 5;     Expected = 100 }
        @{ Round = 100;   Expected = 100 }
        @{ Round = 750;   Expected = 750 }
        @{ Round = 10000; Expected = 2000 }
    ) {
        getGuiPollDelay $Round | Should -Be $Expected
    }
}

Describe "getGuiErrorWindowText" -Tag Unit {
    # 窓は RuntimeId（getGuiKey）と文字（getGuiTexts）だけを持つ偽物にし、窓の列挙と文字の読み取りを差し替えて、
    # 文字（子孫）を読む回数と、エラーの窓を見逃さないことを確かめる
    BeforeEach {
        $script:windows = @()
        $script:texts = @{}
        $script:reads = 0
        Mock getGuiOtherWindows { @($script:windows) }
        Mock getGuiKey { param ($Element) $Element.Key }
        Mock getGuiTexts { param ($Window) $script:reads++; @($script:texts[$Window.Key]) }
        $script:S = @{ Window = [pscustomobject]@{ Key = "main" }; ErrorScan = $null }
    }

    It "本体以外の窓が無い間は、文字を読まない" {
        foreach ($i in 1..5) { getGuiErrorWindowText $script:S | Should -BeNullOrEmpty }
        $script:reads | Should -Be 0
    }

    It "エラーの文言の窓が出たら、出た次の調べで返す" {
        getGuiErrorWindowText $script:S | Should -BeNullOrEmpty
        $script:windows = @([pscustomobject]@{ Key = "w1" })
        $script:texts["w1"] = @("予期しないエラーが発生しました。")
        getGuiErrorWindowText $script:S | Should -Be "予期しないエラーが発生しました。"
    }

    It "窓の顔ぶれが変わらない間は、間隔（guiErrorRescanSeconds）が過ぎるまで文字を読み直さない" {
        $script:windows = @([pscustomobject]@{ Key = "w1" })
        $script:texts["w1"] = @("確認")
        foreach ($i in 1..5) { getGuiErrorWindowText $script:S | Should -BeNullOrEmpty }
        $script:reads | Should -Be 1
    }

    It "窓の顔ぶれが変わったら、間隔を待たずに読み直す" {
        $script:windows = @([pscustomobject]@{ Key = "w1" })
        $script:texts["w1"] = @("確認")
        getGuiErrorWindowText $script:S | Should -BeNullOrEmpty
        $script:windows = @([pscustomobject]@{ Key = "w1" }, [pscustomobject]@{ Key = "w2" })
        $script:texts["w2"] = @("移せませんでした")
        getGuiErrorWindowText $script:S | Should -Be "移せませんでした"
    }

    It "同じ窓に後から文言が埋まっても、間隔が過ぎたら読み直して返す" {
        $script:windows = @([pscustomobject]@{ Key = "w1" })
        getGuiErrorWindowText $script:S | Should -BeNullOrEmpty
        $script:texts["w1"] = @("エラーが発生しました")
        getGuiErrorWindowText $script:S | Should -BeNullOrEmpty
        # 前回の読み取りから間隔が過ぎたことにする
        $script:S.ErrorScan.Clock = [pscustomobject]@{ Elapsed = [TimeSpan]::FromSeconds(${guiErrorRescanSeconds} + 0.1) }
        getGuiErrorWindowText $script:S | Should -Be "エラーが発生しました"
    }
}

Describe "findGuiCached" -Tag Unit {
    # 部品は AutomationId を持つ偽物にし、窓からの子孫の探索（findGui）を差し替えて、探す回数を数える
    BeforeEach {
        $script:finds = 0
        $script:element = [pscustomobject]@{ Current = [pscustomobject]@{ AutomationId = "SummaryText" } }
        Mock findGui { $script:finds++; $script:element }
        $script:S = @{ Window = [pscustomobject]@{ Key = "main" }; Cache = @{} }
    }

    It "2 回目からは探さずに、控えた部品を返す" {
        foreach ($i in 1..3) { findGuiCached $script:S "SummaryText" | Should -Be $script:element }
        $script:finds | Should -Be 1
    }

    It "控えた部品が消えていたら（読めない）、探し直す" {
        findGuiCached $script:S "SummaryText" | Out-Null
        $script:S.Cache["SummaryText"] = [pscustomobject]@{ Current = $null }
        findGuiCached $script:S "SummaryText" | Should -Be $script:element
        $script:finds | Should -Be 2
    }

    It "本体の窓が替わったら、探し直す" {
        findGuiCached $script:S "SummaryText" | Out-Null
        $script:S.Window = [pscustomobject]@{ Key = "main2" }
        findGuiCached $script:S "SummaryText" | Out-Null
        $script:finds | Should -Be 2
    }

    It "見つからなければ控えず、次も探す" {
        $script:element = $null
        findGuiCached $script:S "SummaryText" | Should -BeNullOrEmpty
        findGuiCached $script:S "SummaryText" | Should -BeNullOrEmpty
        $script:finds | Should -Be 2
    }
}
