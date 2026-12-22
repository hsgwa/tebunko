# スレッドのプール（shared\core\worker_pool.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "getWorkerCount" -Tag Unit {
    It "画面のために 1 コアを残し、1〜上限に収める" {
        getWorkerCount 4 8 | Should -Be 4
        getWorkerCount 4 3 | Should -Be 2
        getWorkerCount 4 1 | Should -Be 1
        getWorkerCount 2 16 | Should -Be 2
    }
}

Describe "newWorkerState" -Tag Unit {
    It "指定した関数と値だけを各スレッドに読み込む" {
        function workerPoolTestDouble($x) { $x * 2 }
        $workerPoolTestValue = 5
        $state = newWorkerState @("workerPoolTestDouble") @("workerPoolTestValue")
        @($state.Commands | Where-Object { $_.Name -eq "workerPoolTestDouble" }).Count | Should -Be 1
        @($state.Variables | Where-Object { $_.Name -eq "workerPoolTestValue" })[0].Value | Should -Be 5
    }
}

Describe "joinWorkerScript" -Tag Unit {
    BeforeEach {
        # workerPreludeDone は「同じランスペースでは 1 回だけ」を global で覚える印のため、
        # It をまたいで残らないよう、各テストの前後で消す
        Remove-Variable -Name workerPreludeDone, preludeRunCount -Scope Global -ErrorAction SilentlyContinue
    }
    AfterEach {
        Remove-Variable -Name workerPreludeDone, preludeRunCount -Scope Global -ErrorAction SilentlyContinue
    }

    It "param ブロックだけがあれば、その直後に差し込む" {
        $joined = joinWorkerScript 'function p { "pre" }' 'param ($a) "$a $(p)"'
        $joined | Should -Match '(?s)^param \(\$a\).*function p'
        & ([scriptblock]::Create($joined)) "x" | Should -Be "x pre"
    }

    It "param の後に `$ErrorActionPreference = `"Stop`" があれば、その後ろに差し込む（読めないとき、そこで止まる動きを保つ）" {
        $joined = joinWorkerScript 'throw "読めません"' 'param ($a) $ErrorActionPreference = "Stop"
"$a"'
        $joined | Should -Match '(?s)^param \(\$a\)\s*\$ErrorActionPreference = "Stop".*throw'
        { & ([scriptblock]::Create($joined)) "x" } | Should -Throw "*読めません*"
    }

    It "param ブロックが無ければ、先頭に差し込む" {
        $joined = joinWorkerScript 'function p { "pre" }' '"$(p)"'
        $joined | Should -Match '^\s*\r?\nif'
        & ([scriptblock]::Create($joined)) | Should -Be "pre"
    }

    It "同じランスペースで仕事を繰り返しても、prelude は 1 回だけ実行する" {
        $joined = joinWorkerScript '$global:preludeRunCount = [int]$global:preludeRunCount + 1' '"ok"'
        & ([scriptblock]::Create($joined)) | Out-Null
        & ([scriptblock]::Create($joined)) | Out-Null
        $global:preludeRunCount | Should -Be 1
    }
}

Describe "WorkerPool" -Tag Unit {
    BeforeEach {
        function workerPoolTestDouble($x) { $x * 2 }
        $script:pool = [WorkerPool]::new(2, (newWorkerState @("workerPoolTestDouble")), $null, "BelowNormal")
    }
    AfterEach {
        $script:pool.Close()
    }

    It "仕事の出力を返す（関数と引数を使える）" {
        $job = $script:pool.Submit('param ($a, $b) workerPoolTestDouble ($a + $b)', @(20, 1))
        @($script:pool.Receive($job)) | Should -Be 42
    }

    It "配列・hashtable・null の引数をそのまま渡す" {
        $job = $script:pool.Submit('param ($list, $table, $none) "$($list.Count) $($table.K) $($null -eq $none)"', @(@(1, 2, 3), @{ K = "v" }, $null))
        @($script:pool.Receive($job)) | Should -Be "3 v True"
    }

    It "仕事のスレッドを指定した優先度にする" {
        $job = $script:pool.Submit('[System.Threading.Thread]::CurrentThread.Priority.ToString()', @())
        @($script:pool.Receive($job)) | Should -Be "BelowNormal"
    }

    It "PowerShell のインスタンスを使い回す" {
        $first = $script:pool.Submit('1', @())
        [void]$script:pool.Receive($first)
        $second = $script:pool.Submit('2', @())
        [void]$script:pool.Receive($second)
        [object]::ReferenceEquals($first.PowerShell, $second.PowerShell) | Should -Be $true
    }

    It "同時に複数の仕事を進める" {
        $jobs = @(1..4 | ForEach-Object { $script:pool.Submit('param ($n) Start-Sleep -Milliseconds 50; $n', @($_)) })
        @($jobs | ForEach-Object { @($script:pool.Receive($_))[0] }) -join "," | Should -Be "1,2,3,4"
    }

    It "仕事の例外を投げ、次の仕事は続けられる" {
        $job = $script:pool.Submit('throw "失敗"', @())
        { $script:pool.Receive($job) } | Should -Throw -ExpectedMessage "*失敗*"
        @($script:pool.Receive($script:pool.Submit('"続き"', @()))) | Should -Be "続き"
    }

    It "止めた仕事は使い回さない" {
        $job = $script:pool.Submit('Start-Sleep -Seconds 30', @())
        $script:pool.Cancel($job)
        $next = $script:pool.Submit('"次"', @())
        [object]::ReferenceEquals($job.PowerShell, $next.PowerShell) | Should -Be $false
        @($script:pool.Receive($next)) | Should -Be "次"
    }

    It "閉じた後は仕事を受け付けない。Close は何度呼んでもよい" {
        $script:pool.Close()
        $script:pool.Close()
        { $script:pool.Submit('1', @()) } | Should -Throw -ExpectedMessage "*閉じています*"
    }
}

Describe "WorkerPool（Prelude）" -Tag Unit {
    It "各スレッドで最初の仕事の前に 1 回だけ実行し、定義した関数を次の仕事でも使える" {
        $pool = [WorkerPool]::new(1, (newWorkerState), $null, "Normal")
        try {
            $pool.Prelude = 'function preludeDefined { "定義済み" }; $global:preludeCount = [int]$global:preludeCount + 1'
            @($pool.Receive($pool.Submit('preludeDefined', @()))) | Should -Be "定義済み"
            @($pool.Receive($pool.Submit('"$(preludeDefined) $global:preludeCount"', @()))) | Should -Be "定義済み 1"
        } finally {
            $pool.Close()
        }
    }
}

Describe "BackgroundQueue" -Tag Unit {
    BeforeEach {
        $script:queue = [BackgroundQueue]::new(2, @{ State = (newWorkerState); Prelude = 'function queueHelper($x) { "[$x]" }' }, $null)
        $script:done = New-Object System.Collections.Generic.List[string]
    }
    AfterEach {
        $script:queue.Close()
    }

    BeforeAll {
        function waitQueue {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($script:queue.Poll() -gt 0 -and $watch.Elapsed.TotalSeconds -lt 30) {
                Start-Sleep -Milliseconds 20
            }
        }
    }

    It "終わった仕事の出力を onDone に渡す（prelude の関数を使える）" {
        $script:queue.Post('param ($a) queueHelper $a', @("x"), { param ($output, $errorText) $script:done.Add("$($output[0])|$errorText") })
        waitQueue
        $script:done -join "," | Should -Be "[x]|"
    }

    It "仕事の失敗は errorText で渡す" {
        $script:queue.Post('throw "読めません"', @(), { param ($output, $errorText) $script:done.Add("$errorText") })
        $script:queue.Post('Write-Error "警告付き"; "続き"', @(), { param ($output, $errorText) $script:done.Add("$($output[0])|$errorText") })
        waitQueue
        ($script:done | Sort-Object) -join "," | Should -Be "続き|警告付き,読めません"
    }

    It "onDone の例外は、受け手を渡すとそこへ渡し、残りの仕事の onDone も呼ぶ。渡さなければ外へ出る" {
        $failed = New-Object System.Collections.Generic.List[string]
        $onFailed = { param ($record) $failed.Add($record.Exception.Message) }.GetNewClosure()
        $script:queue.Post('"a"', @(), { param ($output, $errorText) throw "終わりの処理の失敗" })
        $script:queue.Post('"b"', @(), { param ($output, $errorText) $script:done.Add("$($output[0])") })
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ($script:queue.Poll($onFailed) -gt 0 -and $watch.Elapsed.TotalSeconds -lt 30) {
            Start-Sleep -Milliseconds 20
        }
        $failed -join "," | Should -Be "終わりの処理の失敗"
        $script:done -join "," | Should -Be "b"

        $script:queue.Post('"c"', @(), { param ($output, $errorText) throw "受け手なし" })
        { waitQueue } | Should -Throw "受け手なし"
    }

    It "仕事の失敗（<Label>）は、型・場所・スタックの付いた記録を受け口に渡し、errorText は前と同じ文面で onDone に渡す" -TestCases @(
        @{ Label = "throw"; Script = 'function innerJob { throw "読めません" }; innerJob'
            Type = "RuntimeException"; Position = 'throw "読めません"'; Stack = "at innerJob"; ErrorText = { param ($record) "読めません" } }
        @{ Label = "止める誤り"; Script = '$ErrorActionPreference = "Stop"; Get-Item -LiteralPath "C:\存在しないフォルダ\x.txt"'
            Type = "ItemNotFoundException"; Position = "Get-Item -LiteralPath"; Stack = "<ScriptBlock>"
            # errorText は、包んでいる ActionPreferenceStopException の文面（中に元の例外の文面が入る）
            ErrorText = { param ($record) $null } }
        @{ Label = "無い関数"; Script = '存在しない関数を呼ぶ; "続き"'
            Type = "CommandNotFoundException"; Position = "存在しない関数を呼ぶ"; Stack = "<ScriptBlock>"; ErrorText = { param ($record) $record.ToString() } }
        @{ Label = ".NET の例外"; Script = '[int]::Parse("数字でない")'
            Type = "MethodInvocationException"; Position = '::Parse("数字でない")'; Stack = "<ScriptBlock>"; ErrorText = { param ($record) $record.ToString() } }
        @{ Label = ".NET の例外（止める）"; Script = '$ErrorActionPreference = "Stop"; [int]::Parse("数字でない")'
            Type = "MethodInvocationException"; Position = '::Parse("数字でない")'; Stack = "<ScriptBlock>"; ErrorText = { param ($record) $null } }
    ) {
        param ($Label, $Script, $Type, $Position, $Stack, $ErrorText)
        $records = New-Object System.Collections.Generic.List[object]
        $texts = New-Object System.Collections.Generic.List[string]
        $order = New-Object System.Collections.Generic.List[string]
        $onJobFailed = { param ($record, $source) $records.Add($record); $order.Add("受け口:$source") }.GetNewClosure()
        $script:queue.Post($Script, @(), { param ($output, $errorText) $texts.Add($errorText); $order.Add("onDone") }.GetNewClosure(), $false, "呼んだ所.ps1:12")
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ($script:queue.Poll($null, $onJobFailed) -gt 0 -and $watch.Elapsed.TotalSeconds -lt 30) {
            Start-Sleep -Milliseconds 20
        }

        $records.Count | Should -Be 1
        $record = $records[0]
        $record | Should -BeOfType [System.Management.Automation.ErrorRecord]
        $record.Exception.GetType().Name | Should -Be $Type
        $record.InvocationInfo.PositionMessage | Should -BeLike "*$Position*"
        $record.ScriptStackTrace | Should -BeLike "*$Stack*"
        # 場所は仕事の中。受け取る部品（EndInvoke の呼び出し）の場所ではない
        $record.ScriptStackTrace | Should -Not -BeLike "*worker_pool.ps1*"
        # 受け口は onDone より前に呼ぶ
        $order -join "," | Should -Be "受け口:呼んだ所.ps1:12,onDone"
        $expected = & $ErrorText $record
        if ($null -ne $expected) {
            $texts[0] | Should -BeExactly $expected
        } else {
            # 例外で終わった仕事の errorText は、前と同じく例外の鎖の最も内側の文面（記録の例外の、最も内側の文面を含む）
            $innermost = $record.Exception
            while ($innermost.InnerException) {
                $innermost = $innermost.InnerException
            }
            $texts[0] | Should -Match ([regex]::Escape($innermost.Message))
        }
    }

    It "成功した仕事と、失敗は想定内の印を付けた仕事は、受け口に渡さない（onDone には errorText を渡す）" {
        $records = New-Object System.Collections.Generic.List[object]
        $onJobFailed = { param ($record, $source) $records.Add($record) }.GetNewClosure()
        $script:queue.Post('"成功"', @(), { param ($output, $errorText) $script:done.Add("$($output[0])") })
        $script:queue.Post('throw "届きません"', @(), { param ($output, $errorText) $script:done.Add($errorText) }, $true)
        $script:queue.Post('Write-Error "警告"', @(), { param ($output, $errorText) $script:done.Add($errorText) }, $true, "呼んだ所.ps1:3")
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ($script:queue.Poll($null, $onJobFailed) -gt 0 -and $watch.Elapsed.TotalSeconds -lt 30) {
            Start-Sleep -Milliseconds 20
        }
        $records.Count | Should -Be 0
        $script:done.Count | Should -Be 3
        foreach ($text in "成功", "届きません", "警告") {
            $script:done | Should -Contain $text
        }
    }

    It "受け口が投げても、onDone は呼ぶ。onDone の無い仕事の失敗も受け口に渡す" {
        $sources = New-Object System.Collections.Generic.List[string]
        $onJobFailed = { param ($record, $source) $sources.Add($source); throw "記録の失敗" }.GetNewClosure()
        $script:queue.Post('throw "仕事の失敗"', @(), { param ($output, $errorText) $script:done.Add($errorText) })
        $script:queue.Post('throw "知らせない仕事"', @(), $null, $false, "温める仕事")
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ($script:queue.Poll($null, $onJobFailed) -gt 0 -and $watch.Elapsed.TotalSeconds -lt 30) {
            Start-Sleep -Milliseconds 20
        }
        $script:done -join "," | Should -Be "仕事の失敗"
        ($sources | Sort-Object) -join "," | Should -Be ",温める仕事"
    }

    It "終わっていない仕事の数を返す" {
        $script:queue.Post('Start-Sleep -Milliseconds 500', @(), $null)
        $script:queue.Poll() | Should -Be 1
        waitQueue
        $script:queue.Poll() | Should -Be 0
    }

    It "閉じると終わっていない仕事を止める。Close は何度呼んでもよい" {
        $script:queue.Post('Start-Sleep -Seconds 30', @(), { param ($output, $errorText) $script:done.Add("呼ばれた") })
        $script:queue.Close()
        $script:queue.Close()
        $script:queue.Poll() | Should -Be 0
        $script:done.Count | Should -Be 0
    }

    It "Abandon は、PowerShell.Stop で割り込めない仕事が止まるのを待たずに、2 秒以内に戻る" {
        # [System.Threading.Thread]::Sleep は PowerShell.Stop で割り込めない。OS の呼び出しで戻らない届かない共有を真似る。
        # Start-Sleep（直す前の Close の確かめ方）は Stop で割り込めるため、このテストでは使わない。
        # $script:queue（BeforeEach・AfterEach で Close する共有の列）は使わない。この専用の列は Abandon の後、
        # 片づけをプロセスの終わりに任せる決まりのとおり Close しない（Close すると、居座る仕事の分だけ AfterEach が遅くなる）
        $stuck = [BackgroundQueue]::new(1, @{ State = (newWorkerState); Prelude = "" }, $null)
        $stuck.Post('[System.Threading.Thread]::Sleep(30000)', @(), $null)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $stuck.Abandon()
        $watch.Stop()
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 2

        # Abandon の後、新しい列を作って使える（片づけていないランスペースが残っていても、新しい列は困らない）
        $next = [BackgroundQueue]::new(1, @{ State = (newWorkerState); Prelude = "" }, $null)
        try {
            $next.Post('"次の列"', @(), { param ($output, $errorText) $script:done.Add("$($output[0])") })
            $watch2 = [System.Diagnostics.Stopwatch]::StartNew()
            while ($next.Poll() -gt 0 -and $watch2.Elapsed.TotalSeconds -lt 10) {
                Start-Sleep -Milliseconds 20
            }
        } finally {
            $next.Close()
        }
        $script:done -join "," | Should -Be "次の列"
    }

    It "Abandon は、終わっている仕事は片づける（次に使えるように戻す）。onDone は呼ばない" {
        $script:queue.Post('"終わった仕事"', @(), { param ($output, $errorText) $script:done.Add("$($output[0])") })
        # Poll は呼ばない（先に片づけてしまうと、Abandon の「終わっている仕事」を片づける分岐を通らないため）。
        # Handle.IsCompleted を直に見て、Poll を挟まずに仕事が終わるのを待つ
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $script:queue.Jobs[0].Handle.IsCompleted -and $watch.Elapsed.TotalSeconds -lt 10) {
            Start-Sleep -Milliseconds 20
        }
        $script:queue.Jobs[0].Handle.IsCompleted | Should -Be $true

        $script:queue.Abandon()

        # 終わっている仕事は Receive で片づけ、次に使えるようインスタンスを戻す（Close の Cancel は使い回さず捨てる）
        $script:queue.Jobs.Count | Should -Be 0
        $script:queue.Pool.Idle.Count | Should -Be 1
        # onDone は Poll の仕事のため、Abandon では呼ばない（画面を閉じている途中で画面のスレッドに触らないため）
        $script:done.Count | Should -Be 0
    }
}