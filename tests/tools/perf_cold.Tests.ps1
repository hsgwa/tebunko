# 冷えた 1 回目を測る部品（tools\perf\cold_cache.ps1）と、それを使う measure_search.ps1・perf.yml の入力 cold を確かめる。
# OS のファイルキャッシュは、この PC では空にしない（CI の実行機の外では止まることを確かめる）。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\perf_common.ps1")
    . (Join-Path $script:repo "tools\perf\defender.ps1")
    . (Join-Path $script:repo "tools\perf\volume_io.ps1")
    . (Join-Path $script:repo "tools\perf\cold_cache.ps1")
}

Describe "cold_cache.ps1 の計算" -Tag Unit {
    It "パス <path> のボリュームの名前は <expect>" -TestCases @(
        @{ path = "D:\a\_temp\perf\store\content\perfdata"; expect = "D:" }
        @{ path = "c:\work"; expect = "C:" }
        @{ path = "\\server\share\work"; expect = "" }
    ) {
        getVolumeName $path | Should -BeExactly $expect
    }

    It "この PC のホスト名の UNC は <name>" -TestCases @(
        @{ name = "共有の元のフォルダのボリューム"; server = "self"; local = "D:\a\_temp\perf"; expect = "D:" }
        @{ name = "共有が無ければ空"; server = "self"; local = $null; expect = "" }
        @{ name = "別のホストなら共有を調べずに空"; server = "other-host"; local = "D:\a"; expect = "" }
    ) {
        param ($name, $server, $local, $expect)
        $host2 = $(if ($server -eq "self") { $env:COMPUTERNAME } else { $server })
        $asked = @{}
        $lookup = { param ($n) $asked.Name = $n; return $local }.GetNewClosure()
        getVolumeName "\\$host2\tebunko-perf\store\content\perfdata" $lookup | Should -BeExactly $expect
        $asked.Name | Should -Be $(if ($server -eq "self") { "tebunko-perf" } else { $null })
    }

    It "前後の累計から <name>" -TestCases @(
        @{ name = "読んだ量（MB）と割合を出す"; before = @{ Volume = 0; Process = 0 }; after = @{ Volume = 9MB; Process = 10MB }; volume = 9; process = 10; ratio = 0.9 }
        @{ name = "キャッシュから返した読みはボリュームに出ないので、温まっていれば割合は 0 に近い"; before = @{ Volume = 5MB; Process = 1MB }; after = @{ Volume = 5MB; Process = 11MB }; volume = 0; process = 10; ratio = 0 }
        @{ name = "Defender などの読みでボリュームが多ければ 1 を超える"; before = @{ Volume = 0; Process = 0 }; after = @{ Volume = 3MB; Process = 2MB }; volume = 3; process = 2; ratio = 1.5 }
        @{ name = "プロセスが読んでいなければ割合は出さない"; before = @{ Volume = 0; Process = 4MB }; after = @{ Volume = 1MB; Process = 4MB }; volume = 1; process = 0; ratio = $null }
        @{ name = "ボリュームが読めなければ割合は出さない"; before = @{ Volume = $null; Process = 0 }; after = @{ Volume = $null; Process = 2MB }; volume = $null; process = 2; ratio = $null }
    ) {
        $r = getColdRatio $before $after
        if ($null -eq $volume) { $r.VolumeReadBytes | Should -BeNullOrEmpty } else { $r.VolumeReadBytes | Should -Be ($volume * 1MB) }
        $r.ProcessReadBytes | Should -Be ($process * 1MB)
        $r.ColdRatio | Should -Be $ratio
    }

    It "冷えた 1 回目は、割合が線 <line> に対して <ratio> なら Ok=<ok>" -TestCases @(
        @{ ratio = 0.9; line = 0.5; ok = $true }
        @{ ratio = 0.5; line = 0.5; ok = $true }
        @{ ratio = 0.1; line = 0.5; ok = $false }
        @{ ratio = $null; line = 0.5; ok = $false }
    ) {
        $first = [pscustomobject]@{ TotalMs = 900; ShownMs = 800; ListMs = 270; ReadyMs = 1400; VolumeReadBytes = 9MB; ProcessReadBytes = 10MB; ColdRatio = $ratio }
        $warm = @([pscustomobject]@{ ColdRatio = 0.0 }, [pscustomobject]@{ ColdRatio = 0.2 }, [pscustomobject]@{ ColdRatio = $null })
        $c = newColdResult $first $warm $line
        $c.Ok | Should -Be $ok
        $c.TotalMs | Should -Be 900
        $c.ShownMs | Should -Be 800
        $c.ListMs | Should -Be 270
        $c.ReadyMs | Should -Be 1400
        $c.ProcessReadBytes | Should -Be 10MB
        $c.Distinguishable | Should -BeTrue
        $c.WarmRatioMedian | Should -Be 0.1
        $c.MinRatio | Should -Be $line
    }

    It "読んだ量 <bytes> は <expect> と出す" -TestCases @(
        @{ bytes = 512; expect = "0.5 KB" }
        @{ bytes = 3MB; expect = "3.0 MB" }
        @{ bytes = $null; expect = "–" }
    ) {
        formatReadBytes $bytes | Should -BeExactly $expect
    }

    It "1 回目にプロセスが読んだ量が 1 MB 未満なら、割合によらず「見分けられない」（Ok は null）" {
        foreach ($ratio in @(0.0, 85.0)) {
            $first = [pscustomobject]@{ TotalMs = 900; ShownMs = 800; VolumeReadBytes = 4MB; ProcessReadBytes = 48KB; ColdRatio = $ratio }
            $c = newColdResult $first @() 0.5
            $c.Distinguishable | Should -BeFalse
            $c.Ok | Should -BeNullOrEmpty
            formatColdStatus $c | Should -Match "^見分けられない"
        }
    }

    It "見分けられる語が 1 つも無ければ警告を出し、1 つでもあれば出さない" {
        $none = @([ordered]@{ Name = "0 件"; Cold = [ordered]@{ Distinguishable = $false; Ok = $null } })
        getColdWarning $none | Should -Match "見分けられる語"
        $some = $none + @([ordered]@{ Name = "まれ"; Cold = [ordered]@{ Distinguishable = $true; Ok = $true } })
        getColdWarning $some | Should -BeExactly ""
        getColdWarning @([ordered]@{ Name = "x"; Cold = $null }) | Should -BeExactly ""
    }

    It "冷えていなかった語だけを挙げる（冷えた 1 回目を測っていない語は挙げない）" {
        $search = @(
            [ordered]@{ Name = "測っていない"; Cold = $null }
            [ordered]@{ Name = "冷えていた"; Cold = [ordered]@{ Ok = $true; ColdRatio = 0.9; MinRatio = 0.5 } }
            [ordered]@{ Name = "温まっていた"; Cold = [ordered]@{ Ok = $false; ColdRatio = 0.1; MinRatio = 0.5 } }
            [ordered]@{ Name = "測れない"; Cold = [ordered]@{ Ok = $false; ColdRatio = $null; MinRatio = 0.5 } }
            [ordered]@{ Name = "見分けられない"; Cold = [ordered]@{ Ok = $null; ColdRatio = 0.01; MinRatio = 0.5 } }
        )
        @(getColdProblems $search) -join "／" | Should -BeExactly "温まっていた（割合 0.1・線 0.5）／測れない（割合 測れない・線 0.5）"
        @(getColdProblems @()).Count | Should -Be 0
    }
}

Describe "OS のファイルキャッシュを空にするのは CI の実行機の上だけ" -Tag Unit {
    BeforeAll { $script:saved = $env:GITHUB_ACTIONS; $env:GITHUB_ACTIONS = $null }
    AfterAll { $env:GITHUB_ACTIONS = $script:saved }

    It "clearFileCache は、CI の実行機でなければ何もせずに止める" {
        { clearFileCache } | Should -Throw "*GitHub のホストのランナーの上だけ*"
        ("TebunkoPerfColdCache" -as [type]) | Should -BeNullOrEmpty -Because "型を作る前に止める"
    }

    It "measure_search.ps1 -ColdCache は、CI の実行機でなければ測る前に止める" {
        $word = Join-Path $TestDrive "word.json"
        [System.IO.File]::WriteAllText($word, '{"Name":"0 件","Word":"x","Regex":false}')
        { & (Join-Path $script:repo "tools\perf\measure_search.ps1") -Tool $script:repo -Index $TestDrive -WordFile $word -Out (Join-Path $TestDrive "s.json") -ColdCache } |
            Should -Throw "*GitHub のホストのランナーの上だけ*"
    }

    It "measure_perf.ps1 -ColdCache は、-Count が 3 未満なら止める" {
        { & (Join-Path $script:repo "tools\measure_perf.ps1") -Index $TestDrive -Work (Join-Path $TestDrive "w") -Count 2 -ColdCache } | Should -Throw "*-Count を 3 以上*"
    }
}

Describe "perf.yml の入力 cold" -Tag Unit {
    BeforeAll {
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $script:repo ".github\workflows\perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
        $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
        $script:steps = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: " })
        function script:stepNamed([string]$name) { return @($script:steps | Where-Object { $_ -match "^      - name: $([regex]::Escape($name))\n" })[0] }
    }

    It "入力 cold は 0 と 1 で既定は 0、defender の後ろに置き、1 なら今の計測と比べの両方に渡す" {
        $cold = [regex]::Match($script:yml, "(?ms)^      cold:\n(.*?)(?=^      [a-z_]+:\n|^permissions:)")
        $cold.Success | Should -BeTrue
        $cold.Groups[1].Value | Should -Match '(?m)^        options: \["0", "1"\]$'
        $cold.Groups[1].Value | Should -Match '(?m)^        default: "0"$'
        $script:yml | Should -Match "(?m)^      defender:\n(?:        .*\n)+      cold:\n"
        foreach ($name in @("計測する", "前と後を比べて測る")) {
            $step = stepNamed $name
            $step | Should -Match '(?m)^          COLD: \$\{\{ inputs\.cold \}\}$'
            $step | Should -Match 'if \(\$env:COLD -eq "1"\)'
        }
        (stepNamed "計測する") | Should -Match '\$cold\.ColdCache = \$true'
        (stepNamed "計測する") | Should -Match '@cold'
        (stepNamed "前と後を比べて測る") | Should -Match '\$sides\.ColdCache = \$true'
    }
}
