# 起動そのものに失敗したときの知らせ（tebunko\ui\startup_error.ps1）のテスト。
# gui.ps1 の読み込みの一番最初（app_host.ps1 より前）に使うため、ここだけを読み込んで確かめる
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "$scriptsDir\tebunko\ui\startup_error_view.ps1"
    . "$scriptsDir\tebunko\ui\startup_error.ps1"
}

Describe "getStartupErrorDetail" -Tag Unit {
    It "時刻・言語モード・メッセージ・位置を 1 件にまとめ、末尾に空行を入れる" {
        try { throw "壊れた" } catch { $err = $_ }
        $detail = getStartupErrorDetail $err "FullLanguage" "2026-01-02 03:04:05"
        $detail | Should -Match "^==== 2026-01-02 03:04:05 起動・実行中 ====\r\nLanguageMode: FullLanguage\r\n壊れた\r\n"
        $detail | Should -Match "\r\n\r\n$"
    }
}

Describe "getStartupErrorMessage" -Tag Unit {
    It "<Case>" -ForEach @(
        @{ Case = "記録できたら、そのファイル名だけを添える"; File = "C:\共有\営業部\startup_error.txt"; Expected = "予期しないエラーが発生しました。`n壊れた`n`n詳しい内容は startup_error.txt に残しています。" }
        @{ Case = "記録できなかったら、添えない"; File = $null; Expected = "予期しないエラーが発生しました。`n壊れた" }
    ) {
        getStartupErrorMessage "壊れた" $File | Should -Be $Expected
    }

    It "実行ポリシーで止まったときは、zip を解除してから展開し直す案内を添える" {
        $message = getStartupErrorMessage "デジタル署名されていません" "C:\共有\営業部\startup_error.txt" $true
        $message | Should -Be ("スクリプトの実行が制限されているため、tebunko を起動できませんでした。`nデジタル署名されていません`n`n" +
            "一部のファイルに、ダウンロードの印が残っています。zip ファイルのプロパティで［ブロックの解除］（Windows 11 では［許可する］）にチェックを入れてから、展開し直してください。" +
            "`n`n詳しい内容は startup_error.txt に残しています。")
    }
}

Describe "isScriptBlockedError" -Tag Unit {
    It "<case> は <expected>" -ForEach @(
        @{ Case = "ファイルへの書き込みを断られた失敗"; Expected = $false; Action = { throw (New-Object System.UnauthorizedAccessException "アクセスが拒否されました") } }
        @{ Case = "ふつうの失敗"; Expected = $false; Action = { throw "壊れた" } }
        @{ Case = "実行ポリシーが止めた失敗"; Expected = $true; Action = { throw (New-Object System.Management.Automation.ErrorRecord((New-Object System.Management.Automation.PSSecurityException "x"), "UnauthorizedAccess", "SecurityError", $null)) } }
    ) {
        try { & $Action } catch { $err = $_ }
        isScriptBlockedError $err | Should -Be $Expected
    }
}

Describe "isScriptBlockedError（本物の実行ポリシー）" -Tag Io {
    It "ダウンロードの印が付いたファイルの読み込みを RemoteSigned が止めた、本物の失敗を見分ける" {
        $marked = Join-Path $TestDrive "marked.ps1"
        Set-Content -LiteralPath $marked -Value "'動いた'" -Encoding UTF8
        Set-Content -LiteralPath $marked -Stream "Zone.Identifier" -Value "[ZoneTransfer]`r`nZoneId=3"
        $command = ". '$scriptsDir\tebunko\ui\startup_error_view.ps1'; try { . '$marked' } catch { isScriptBlockedError `$_ }"
        (& powershell.exe -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -Command $command) | Should -Be "True"
    }
}

Describe "getExistingRecordFile" -Tag Unit {
    It "実際に書けたファイルだけを返す" {
        $file = Join-Path $TestDrive "exists.txt"
        [System.IO.File]::WriteAllText($file, "x")
        getExistingRecordFile $file | Should -Be $file
    }

    It "<case> なら `$null を返す" -ForEach @(
        @{ Case = "ファイルが無い"; Path = { Join-Path $TestDrive "missing.txt" } }
        @{ Case = "パスが空"; Path = { "" } }
    ) {
        getExistingRecordFile (& $Path) | Should -Be $null
    }
}

Describe "getToolGuiErrorLogFile" -Tag Unit {
    AfterEach {
        Remove-Variable -Name workspace -Scope Script -ErrorAction SilentlyContinue
    }

    It "ワークスペースが決まる前は `$null を返す" {
        Remove-Variable -Name workspace -Scope Script -ErrorAction SilentlyContinue
        getToolGuiErrorLogFile | Should -Be $null
    }

    It "startGui のような関数の中でワークスペースを決めたあと、その関数を抜けた外側からも記録先を返す（外側の catch から writeErrorLog が使える）" {
        function startGuiLike {
            $script:workspace = [pscustomobject]@{ GuiErrorLogFile = "gui_error_log.txt" }
            throw "画面の組み立ての失敗"
        }
        try { startGuiLike } catch { }
        getToolGuiErrorLogFile | Should -Be "gui_error_log.txt"
    }
}

Describe "writeStartupErrorFile" -Tag Io {
    It "ツールのフォルダの startup_error.txt に追記して、そのパスを返す" {
        $tool = Join-Path $TestDrive "tool-ok"
        [System.IO.Directory]::CreateDirectory($tool) | Out-Null
        $expected = Join-Path $tool "startup_error.txt"

        writeStartupErrorFile "1 回目" $tool | Should -Be $expected
        writeStartupErrorFile "2 回目" $tool | Should -Be $expected
        $content = Get-Content -LiteralPath $expected -Raw
        $content | Should -Match "1 回目"
        $content | Should -Match "2 回目"
    }

    It "<name>" -ForEach @(
        @{ name = "1 MB 未満なら追記だけで、前回の分は作らない"; size = 100; hasPrevious = $false; blockPrevious = $false; expectPrevious = $false }
        @{ name = "1 MB 以上なら startup_error_previous.txt に移して新しいファイルに書く"; size = (1MB + 1); hasPrevious = $false; blockPrevious = $false; expectPrevious = $true }
        @{ name = "1 MB 以上で前回の分があれば上書きする"; size = (1MB + 1); hasPrevious = $true; blockPrevious = $false; expectPrevious = $true }
        @{ name = "1 MB 以上で移せなくても（前回の分が開いたまま）元のファイルに追記してパスを返す"; size = (1MB + 1); hasPrevious = $true; blockPrevious = $true; expectPrevious = $true }
    ) {
        $tool = Join-Path $TestDrive ("tool-rot-" + [guid]::NewGuid().ToString("N"))
        [System.IO.Directory]::CreateDirectory($tool) | Out-Null
        $file = Join-Path $tool "startup_error.txt"
        $previous = Join-Path $tool "startup_error_previous.txt"
        [System.IO.File]::WriteAllText($file, ("x" * $size), (New-Object System.Text.UTF8Encoding($true)))
        if ($hasPrevious) { [System.IO.File]::WriteAllText($previous, "古い") }
        # 前回の分を開いたままにして、上書きの移動を確実に失敗させる（読み取り専用では -Force が上書きできることがある）
        $held = $null
        if ($blockPrevious) { $held = [System.IO.File]::Open($previous, "Open", "Read", "None") }
        try {
            writeStartupErrorFile "新しい記録" $tool | Should -Be $file
        } finally {
            if ($held) { $held.Dispose() }
        }
        Test-Path -LiteralPath $previous | Should -Be $expectPrevious
        (Get-Content -LiteralPath $file -Raw) | Should -Match "新しい記録"
        if ($blockPrevious) {
            # 移せなかったので、元のファイルは大きいまま新しい記録が追記され、前回の分は変わらない
            (Get-Content -LiteralPath $file -Raw) | Should -Match "x{1000}"
            [System.IO.File]::ReadAllText($previous) | Should -Be "古い"
        } elseif ($size -gt 1MB) {
            (Get-Content -LiteralPath $file -Raw) | Should -Not -Match "x{1000}"
            (Get-Content -LiteralPath $previous -Raw) | Should -Match "x{1000}"
        }
    }

    It "1 MB 以上で元のファイルが開いたままで移せないとき、前回の分は消えない" {
        $tool = Join-Path $TestDrive ("tool-held-" + [guid]::NewGuid().ToString("N"))
        [System.IO.Directory]::CreateDirectory($tool) | Out-Null
        $file = Join-Path $tool "startup_error.txt"
        $previous = Join-Path $tool "startup_error_previous.txt"
        [System.IO.File]::WriteAllText($file, ("x" * (1MB + 1)))
        [System.IO.File]::WriteAllText($previous, "古い")
        $held = [System.IO.File]::Open($file, "Open", "Read", "None")
        try {
            # 元を開いたままでは追記もできないので、記録は残らず $null が返る
            writeStartupErrorFile "新しい記録" $tool | Should -Be $null
        } finally {
            $held.Dispose()
        }
        (Get-Content -LiteralPath $file -Raw) | Should -Match "x{1000}"
        (Get-Content -LiteralPath $file -Raw) | Should -Not -Match "新しい記録"
        [System.IO.File]::ReadAllText($previous) | Should -Be "古い"
        Test-Path -LiteralPath (Join-Path $tool "startup_error_moving.txt") | Should -Be $false
    }

    It "ツールのフォルダに書けなければ、記録を残さず `$null を返す（LOCALAPPDATA・TEMP には書かない）" {
        # startup_error.txt の名前でフォルダを置いて、ファイルを作れなくする（ACL に頼らない）
        $tool = Join-Path $TestDrive "tool-blocked"
        [System.IO.Directory]::CreateDirectory((Join-Path $tool "startup_error.txt")) | Out-Null
        $savedLocal = $env:LOCALAPPDATA
        $savedTemp = $env:TEMP
        $env:LOCALAPPDATA = Join-Path $TestDrive "no-local"
        $env:TEMP = Join-Path $TestDrive "no-temp"
        try {
            writeStartupErrorFile "内容" $tool | Should -Be $null
        } finally {
            $env:LOCALAPPDATA = $savedLocal
            $env:TEMP = $savedTemp
        }
        Test-Path -LiteralPath (Join-Path $TestDrive "no-local") | Should -Be $false
        Test-Path -LiteralPath (Join-Path $TestDrive "no-temp") | Should -Be $false
    }
}

Describe "reportStartupFailure（記録の経路の切り替え）" -Tag Gui {
    # writeErrorLog（app_host.ps1）を読み込む前と後で、記録の経路が変わることを確かめる。
    # メッセージボックスは本物を出す（.NET の静的メソッドは差し替えられないため）が、
    # ウィンドウを見つけて閉じる操作はしない（この検証環境では raw な user32 の FindWindow が
    # 確実に失敗し、閉じられないまま止まり続けるため）。別プロセスで動かし、
    # 記録が書けたことを確認したらプロセスごと止める
    BeforeAll {
        function startReportStartupFailureProcess {
            # 子を起こし、プロセスと、印・標準出力・標準エラーのファイルのパスを 1 つにして返す
            param ([string[]]$setupLines, [string]$message)
            $id = [guid]::NewGuid().ToString('N')
            $scriptFile = Join-Path $TestDrive "scenario_$id.ps1"
            # 子の進み具合の印（始まった時・WPF の Add-Type の後・reportStartupFailure が戻った後）を書くファイル。
            # 待ち切れたとき、どの段まで来たかを失敗の文言に出す。記録を書いた時刻は、記録のファイルの更新時刻で見る
            $markFile = Join-Path $TestDrive "scenario_$id.mark.txt"
            $outFile = Join-Path $TestDrive "scenario_$id.out.txt"
            $errFile = Join-Path $TestDrive "scenario_$id.err.txt"
            # 子のスクリプトに書く、印を足す 1 行（段の名前と、そのときの時刻）
            $markCommand = { param ([string]$label) "Add-Content -LiteralPath '$markFile' -Value ('$label ' + (Get-Date -Format 'o'))" }.GetNewClosure()
            $lines = @(
                (& $markCommand "子の開始")
                "Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase"
                (& $markCommand "WPF の Add-Type の後")
                ". '$scriptsDir\tebunko\ui\startup_error_view.ps1'"
                ". '$scriptsDir\tebunko\ui\startup_error.ps1'"
            ) + $setupLines + @(
                "try { throw '$message' } catch { reportStartupFailure `$_ | Out-Null }"
                (& $markCommand "reportStartupFailure の後")
            )
            Set-Content -LiteralPath $scriptFile -Value $lines -Encoding UTF8
            $process = Start-Process -FilePath "powershell.exe" `
                -ArgumentList @("-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", $scriptFile) `
                -PassThru -WindowStyle Hidden -RedirectStandardOutput $outFile -RedirectStandardError $errFile
            # Windows PowerShell 5.1 は、ハンドルを持っておかないと、終わった後の ExitCode が空になる
            $null = $process.Handle
            return [pscustomobject]@{ Process = $process; Mark = $markFile; Out = $outFile; Err = $errFile }
        }

        function readFileOrEmpty {
            param ([string]$path)
            if (Test-Path -LiteralPath $path) { return (Get-Content -LiteralPath $path -Raw) }
            return ""
        }

        function getScenarioDiagnosis {
            # 待ち切れたとき・子が記録を書かずに終わったときの失敗の文言。どの印まで来たか・子が生きているか・終了コード・出力を並べる
            param ($scenario, [string]$path)
            $marks = if (Test-Path -LiteralPath $scenario.Mark) { (Get-Content -LiteralPath $scenario.Mark) -join " / " } else { "(印なし。子のスクリプトが始まっていない)" }
            $state = if ($scenario.Process.HasExited) { "終わっている（終了コード $($scenario.Process.ExitCode)）" } else { "生きている" }
            return "記録のファイルができなかった（$path）。子: $state。印: $marks。標準出力: [$(readFileOrEmpty $scenario.Out)] 標準エラー: [$(readFileOrEmpty $scenario.Err)]"
        }

        function getSecondsFromStartMark {
            # 最初の印「子の開始」の時刻から、記録のファイルの更新時刻までの秒数。印が読めなければ "?"
            param ($scenario, [string]$path)
            if (-not (Test-Path -LiteralPath $scenario.Mark)) { return "?" }
            $first = @(Get-Content -LiteralPath $scenario.Mark -TotalCount 1)
            if ($first.Count -eq 0) { return "?" }
            $startTime = [datetime]($first[0] -split " ")[-1]
            return [Math]::Round(((Get-Item -LiteralPath $path).LastWriteTime - $startTime).TotalSeconds, 1)
        }

        function waitForFile {
            # 記録のファイルができるか、子が終わるかの早い方まで待つ（上限は guiDefaultTimeout にそろえた 30 秒）。
            # 子が記録を書かずに終わったときは、待たずに失敗にする。できたら $true
            param ($scenario, [string]$path, [int]$timeoutSeconds = 30)
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while (-not (Test-Path -LiteralPath $path) -and -not $scenario.Process.HasExited -and $watch.Elapsed.TotalSeconds -lt $timeoutSeconds) {
                Start-Sleep -Milliseconds 100
            }
            if (Test-Path -LiteralPath $path) {
                Write-Host "[記録まで] 待ち $([Math]::Round($watch.Elapsed.TotalSeconds, 1)) 秒・子の開始から記録まで $(getSecondsFromStartMark $scenario $path) 秒"
                return $true
            }
            throw (getScenarioDiagnosis $scenario $path)
        }
    }

    AfterEach {
        if ($script:scenario) { stopStartedProcess $script:scenario.Process }
    }

    It "app_host.ps1 を読み込む前は、ツールのフォルダの startup_error.txt に記録する" {
        $tool = Join-Path $TestDrive "early-tool"
        [System.IO.Directory]::CreateDirectory($tool) | Out-Null
        # paths.ps1 が決める ${rootDir} をテスト用のフォルダにする（本物の作業ツリーに記録を作らないため）
        $setup = @("`$rootDir = '$tool'")
        $script:scenario = startReportStartupFailureProcess $setup "読み込み前の失敗"

        $recordFile = Join-Path $tool "startup_error.txt"
        (waitForFile $script:scenario $recordFile) | Should -Be $true
        (Get-Content -LiteralPath $recordFile -Raw) | Should -Match "読み込み前の失敗"
    }

    It "writeErrorLog（app_host.ps1）が使えるときは、そちらに記録する" {
        $logFile = Join-Path $TestDrive "guierr\gui_error_log.txt"
        $setup = @(
            ". '$scriptsDir\shared\ui\app_host.ps1'"
            "setGuiErrorLogSource { '$logFile' } `$null"
        )
        $script:scenario = startReportStartupFailureProcess $setup "読み込み後の失敗"

        (waitForFile $script:scenario $logFile) | Should -Be $true
        (Get-Content -LiteralPath $logFile -Raw) | Should -Match "読み込み後の失敗"
    }
}
