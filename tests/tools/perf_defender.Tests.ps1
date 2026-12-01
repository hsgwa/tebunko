# Defender のリアルタイム保護の部品（tools\perf\defender.ps1）と、perf.yml の入力 defender で呼ぶ tools\perf\enable_defender.ps1 を確かめる。
# Defender の設定はどれも偽の関数（Mock）で受け、この PC の設定は読みも書きもしない。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\defender.ps1")
    $script:enable = Join-Path $script:repo "tools\perf\enable_defender.ps1"
}

Describe "defender.ps1 の判定" -Tag Unit {
    It "除外 <exclusion> は <target> を含むか: <expect>" -TestCases @(
        @{ exclusion = "D:\"; target = "D:\a\_temp\perf"; expect = $true }
        @{ exclusion = "d:\a"; target = "D:\a\_temp\perf"; expect = $true }
        @{ exclusion = "D:\a\_temp\perf"; target = "D:\a\_temp\perf"; expect = $true }
        @{ exclusion = "D:\a\_te"; target = "D:\a\_temp\perf"; expect = $false }
        @{ exclusion = "C:\"; target = "D:\a\_temp\perf"; expect = $false }
        @{ exclusion = ""; target = "D:\a\_temp\perf"; expect = $false }
    ) {
        testExclusionCovers $exclusion $target | Should -Be $expect
    }

    It "作業フォルダが除外の一覧に <name>" -TestCases @(
        @{ name = "入っていれば true"; state = [ordered]@{ ExclusionPath = @("C:\", "D:\") }; expect = $true }
        @{ name = "入っていなければ false"; state = [ordered]@{ ExclusionPath = @("C:\") }; expect = $false }
        @{ name = "一覧が空なら false"; state = [ordered]@{ ExclusionPath = @() }; expect = $false }
        @{ name = "管理者でなく読めなければ null"; state = [ordered]@{ ExclusionPath = @("N/A: Must be and administrator to view exclusions") }; expect = $null }
        @{ name = "状態が読めなければ null"; state = [ordered]@{ Error = "読めない" }; expect = $null }
    ) {
        testWorkExcluded $state "D:\a\_temp\perf" | Should -Be $expect
    }

    It "環境に出す語は、リアルタイム保護 <realtime>・除外 <excluded> なら <expect>" -TestCases @(
        @{ realtime = "True"; excluded = $false; expect = "有効（作業フォルダの除外なし）" }
        @{ realtime = "True"; excluded = $true; expect = "有効（作業フォルダは除外）" }
        @{ realtime = "True"; excluded = $null; expect = "有効（除外は不明）" }
        @{ realtime = "False"; excluded = $null; expect = "無効" }
        @{ realtime = "不明"; excluded = $null; expect = "不明" }
        @{ realtime = ""; excluded = $null; expect = "不明" }
    ) {
        formatDefenderCondition $realtime $excluded | Should -BeExactly $expect
    }

    It "CI の実行機かは、GITHUB_ACTIONS と RUNNER_ENVIRONMENT の両方で決める" {
        $saved = @($env:GITHUB_ACTIONS, $env:RUNNER_ENVIRONMENT)
        try {
            $env:GITHUB_ACTIONS = "true"; $env:RUNNER_ENVIRONMENT = "github-hosted"
            isCiRunner | Should -BeTrue
            $env:RUNNER_ENVIRONMENT = "self-hosted"
            isCiRunner | Should -BeFalse
            $env:GITHUB_ACTIONS = $null; $env:RUNNER_ENVIRONMENT = "github-hosted"
            isCiRunner | Should -BeFalse
        } finally { $env:GITHUB_ACTIONS = $saved[0]; $env:RUNNER_ENVIRONMENT = $saved[1] }
    }
}

Describe "defender.ps1 の enableDefenderRealtime（設定は偽の関数で受ける）" -Tag Unit {
    BeforeEach {
        # 実行機の初期設定: リアルタイム保護は無効、D:\ と C:\ を除外
        $script:state = @{ Realtime = $false; Exclusions = [System.Collections.ArrayList]@("C:\", "D:\", "D:\a") }
        $script:removeFails = @()
        Mock Get-MpComputerStatus { [pscustomobject]@{ RealTimeProtectionEnabled = $script:state.Realtime; AMServiceEnabled = $true; AntivirusEnabled = $true } }
        Mock Get-MpPreference { [pscustomobject]@{ DisableRealtimeMonitoring = !$script:state.Realtime; DisableIOAVProtection = $false; DisableBehaviorMonitoring = $false; ExclusionPath = @($script:state.Exclusions); ExclusionExtension = @(); ExclusionProcess = @() } }
        Mock Set-MpPreference { $script:state.Realtime = !$DisableRealtimeMonitoring }
        Mock Remove-MpPreference {
            if ($script:removeFails -contains $ExclusionPath[0]) { throw "外せない" }
            $script:state.Exclusions.Remove($ExclusionPath[0])
        }
    }

    It "リアルタイム保護を有効にし、作業フォルダを含む除外だけを外す（ほかの除外は残す）" {
        $r = enableDefenderRealtime "D:\a\_temp\perf" 0
        $r.Ok | Should -BeTrue
        @($r.RemovedExclusions) -join "," | Should -BeExactly "D:\,D:\a"
        $r.WorkFolderExcludedAfter | Should -BeFalse
        $r.Before.RealTimeProtectionEnabled | Should -BeFalse
        $r.After.RealTimeProtectionEnabled | Should -BeTrue
        @($script:state.Exclusions) -join "," | Should -BeExactly "C:\"
        Should -Invoke Set-MpPreference -Times 1 -Exactly -ParameterFilter { $DisableRealtimeMonitoring -eq $false }
    }

    It "除外を外せなければ Ok にならず、理由を残す" {
        $script:removeFails = @("D:\")
        $r = enableDefenderRealtime "D:\a\_temp\perf" 0
        $r.Ok | Should -BeFalse
        $r.WorkFolderExcludedAfter | Should -BeTrue
        @($r.RemoveMessages)[0] | Should -Match "^D:\\: 外せない"
    }

    It "リアルタイム保護が有効にならなければ Ok にならない" {
        Mock Set-MpPreference { throw "変えられない" }
        $r = enableDefenderRealtime "D:\a\_temp\perf" 0
        $r.Ok | Should -BeFalse
        $r.SetMessage | Should -BeExactly "変えられない"
    }
}

Describe "enable_defender.ps1" -Tag Unit {
    It "CI の実行機でなければ、設定に触らずに止める" {
        $saved = $env:GITHUB_ACTIONS
        try {
            $env:GITHUB_ACTIONS = $null
            Mock Set-MpPreference { throw "呼ばれてはいけない" }
            { & $script:enable -Work (Join-Path $TestDrive "work") -Out (Join-Path $TestDrive "out") } | Should -Throw "*GitHub のホストのランナーの上だけ*"
            Should -Invoke Set-MpPreference -Times 0 -Exactly
            [System.IO.File]::Exists((Join-Path $TestDrive "out\defender.json")) | Should -BeFalse
        } finally { $env:GITHUB_ACTIONS = $saved }
    }
}

Describe "perf.yml の入力 defender" -Tag Unit {
    BeforeAll {
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $script:repo ".github\workflows\perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
    }

    It "入力 defender は 0 と 1 で既定は 0、1 のときだけ計測の前に enable_defender.ps1 を呼び、結果を Summary に足す" {
        $def = [regex]::Match($script:yml, "(?ms)^      defender:\n(.*?)(?=^      [a-z_]+:\n|^permissions:)")
        $def.Success | Should -BeTrue
        $def.Groups[1].Value | Should -Match '(?m)^        options: \["0", "1"\]$'
        $def.Groups[1].Value | Should -Match '(?m)^        default: "0"$'
        $script:yml | Should -Match "(?m)^      perfdata_ref:\n(?:        .*\n)+      defender:\n" -Because "足した入力は今の入力の後ろに置き、ほかの入力の並びを変えない"
        $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
        $steps = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: " })
        $index = -1
        for ($i = 0; $i -lt $steps.Count; $i++) { if ($steps[$i] -match "enable_defender\.ps1") { $index = $i } }
        $index | Should -BeGreaterThan -1
        $step = $steps[$index]
        $step | Should -Match "(?m)^        if: \$\{\{ inputs\.defender == '1' \}\}$"
        $step | Should -Not -Match "continue-on-error" -Because "有効にできなければ、Defender なしの数字を残さないよう失敗にする"
        $step | Should -Match "defender\.md"
        $step | Should -Match "GITHUB_STEP_SUMMARY"
        [regex]::Match($step, "(?ms)^        run: \|\n(.*)$").Groups[1].Value | Should -Not -Match "[^\x00-\x7F]" -Because "run は ASCII だけ"
        # データを作った後、測る段（計測する・前と後を比べて測る）より前
        $names = @($steps | ForEach-Object { [regex]::Match($_, "^      - name: (.*)").Groups[1].Value })
        $index | Should -BeGreaterThan ([array]::IndexOf($names, "データを生成する"))
        $index | Should -BeLessThan ([array]::IndexOf($names, "計測する"))
        $index | Should -BeLessThan ([array]::IndexOf($names, "前と後を比べて測る"))
    }
}
