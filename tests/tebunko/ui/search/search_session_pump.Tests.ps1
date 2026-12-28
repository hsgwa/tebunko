# 検索の結果の取り込み（tebunko\ui\search\search_session.ps1 の pumpSearch）のテスト。
# 関数だけをファイルから取り出し、表への反映・進み具合の表示は何もしない偽物にする（ファイルは画面を作る処理を含むため、そのままは読み込まない）。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$tokens, [ref]$errors)
    Add-Type -AssemblyName WindowsBase
    foreach ($name in @("pumpSearch", "afterPumpSearch", "addFileNameRun", "postSearchPump", "runPostedSearchPump", "stopSearchPump")) {
        $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }.GetNewClosure(), $true)
        $text = $definition.Extent.Text
        if ($name -eq "pumpSearch") {
            # 1 回の時間を測る時計を、テストが進める偽物に替える（本物の時計だと、PC が混んでいるとき、1 件も移さないうちに時間が切れる）
            $realClock = "[System.Diagnostics.Stopwatch]::StartNew()"
            if (!$text.Contains($realClock)) { throw "pumpSearch に、偽物に替える時計がありません: $realClock" }
            $text = $text.Replace($realClock, "(newTestClock)")
        }
        . ([scriptblock]::Create($text))
    }

    function newTestClock {
        # 0 から始まり、テストが ElapsedMilliseconds を足したぶんだけ進む時計
        $script:testClock = [pscustomobject]@{ ElapsedMilliseconds = 0 }
        return $script:testClock
    }

    function flushResults {}
    function groupQueuedHits { param ($queue, $elapsed, $budget) return $false }   # C# の部品を使わない（使う道は native_result_groups.Tests.ps1）
    function showSearchProgress { param ($s) }
    function finishSearch {}
    function markTrace { param ($a, $b) }
    function getFlushTraceCounts { return "" }
    function addFileGroupLocation { param ($group, $book, $location) }
    function newFileGroup {
        # 元のファイルの見出しの偽物（pumpSearch が使う項目だけ）を作って覚える
        param ([string]$key, [string]$relDir, [string]$book)
        $group = [pscustomobject]@{
            Key = $key; Book = $book; HitCount = 0; IngestFailed = $false
            Runs = New-Object 'System.Collections.Generic.List[object]'
            RunStarts = New-Object 'System.Collections.Generic.List[int]'
        }
        $group | Add-Member -MemberType ScriptMethod -Name AddLocation -Value { param ($location) return $true }
        $script:fileGroups[$key] = $group
        return $group
    }

    function newTestHit {
        param ([string]$book, [string]$location, [int]$lineNumber)
        return [pscustomobject]@{
            Root = "C:\索引"; RelDir = "営業"; RelPath = "営業\content_index.xlsx.001.tsv"; FileName = $book
            Book = $book; Location = $location; LineNumber = $lineNumber; Line = "$book $location $lineNumber"
        }
    }
}

Describe "pumpSearch" -Tag Unit {
    BeforeEach {
        $script:searchPumpMilliseconds = 60000
        $script:fileGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $script:dirtyGroups = New-Object 'System.Collections.Generic.HashSet[object]'
        $script:hitCount = 0
        $script:fileNameHitCount = 0
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        $script:search = @{ Shared = @{ Queue = $queue; Finished = $true; Total = 0 }; TraceFirstRow = $true }
    }

    It "名前がソフトハイフンだけ違う元のファイル・場所のヒットは、直前のまとまりに足さず、それぞれの見出しに入れる" {
        $soft = [string][char]0xAD
        foreach ($hit in @(
                (newTestHit "ab.xlsx" "S" 1),
                (newTestHit "ab.xlsx" "S" 2),
                (newTestHit "a${soft}b.xlsx" "S" 1),
                (newTestHit "a${soft}b.xlsx" "S${soft}" 3))) {
            $script:search.Shared.Queue.Enqueue($hit)
        }

        pumpSearch

        $script:hitCount | Should -Be 4
        $script:fileGroups.Count | Should -Be 2
        $plain = $script:fileGroups["C:\索引\営業\ab.xlsx"]
        $plain.HitCount | Should -Be 2
        $plain.Runs.Count | Should -Be 1
        $plain.Runs[0].LineNumbers.ToArray() | Should -Be @(1, 2)
        $other = $script:fileGroups["C:\索引\営業\a${soft}b.xlsx"]
        $other.HitCount | Should -Be 2
        $other.Runs.Count | Should -Be 2
        # -BeExactly はカルチャの比べなので、文字コードの並びで比べる
        convertToCharCodes @($other.Runs[0].Location, $other.Runs[1].Location) | Should -Be (convertToCharCodes @("S", "S${soft}"))
    }

    It "ファイル名検索のヒットは、同じファイルの本文のヒットと同じ見出しに入れ、見出しの場所の要約には数えない" {
        Mock addFileGroupLocation { }
        $name = newTestHit "見積.xlsx" "" 0
        $name.RelPath = ""
        $script:search.Shared.Queue.Enqueue($name)
        $script:search.Shared.Queue.Enqueue((newTestHit "見積.xlsx" "S" 3))

        pumpSearch

        $script:fileGroups.Count | Should -Be 1
        $group = $script:fileGroups["C:\索引\営業\見積.xlsx"]
        $group.HitCount | Should -Be 2
        $group.Runs.Count | Should -Be 2
        $group.Runs[0].LineNumbers.ToArray() | Should -Be @(0)
        Should -Invoke addFileGroupLocation -Times 1 -Exactly -Scope It -ParameterFilter { $location -eq "S" }
        $script:fileNameHitCount | Should -Be 1
        $group.IngestFailed | Should -Be $false
    }

    It "ファイル名検索のヒットの、フォルダ名だけに一致したか・取り込みの失敗をまとまりと見出しに渡す" {
        $name = newTestHit "パスワード付き.xlsx" "" 0
        $name.RelPath = ""
        $name | Add-Member FolderMatch $true
        $name | Add-Member IngestFailed $true
        $name | Add-Member IngestError "開けません"
        $script:search.Shared.Queue.Enqueue($name)

        pumpSearch

        $group = $script:fileGroups["C:\索引\営業\パスワード付き.xlsx"]
        $group.IngestFailed | Should -Be $true
        $group.Runs[0].FolderMatch | Should -Be $true
        $group.Runs[0].IngestError | Should -Be "開けません"
        $script:fileNameHitCount | Should -Be 1
    }
}

Describe "移し残りがあるとき、タイマーを待たずに次の 1 回を積む" -Tag Unit {
    BeforeAll {
        function newFileGroup {
            # 見出しを作るたびに 1 回の時間を使い切る偽物（1 回に 1 ファイルずつ移る）
            param ([string]$key, [string]$relDir, [string]$book)
            $script:testClock.ElapsedMilliseconds += 5
            [System.Threading.Thread]::Sleep($script:groupSleepMilliseconds)
            $group = [pscustomobject]@{
                Book = $book; HitCount = 0
                Runs = New-Object 'System.Collections.Generic.List[object]'; RunStarts = New-Object 'System.Collections.Generic.List[int]'
            }
            $group | Add-Member -MemberType ScriptMethod -Name AddLocation -Value { param ($location) return $true }
            $script:fileGroups[$key] = $group
            return $group
        }
        function safeQuiet {
            param ([scriptblock]$block)
            try { & $block } catch { $script:reported.Add("$_") }
        }
        function finishSearch {
            $script:finished++
            $script:search = $null
        }
        function newTestSearch {
            # books のファイルに 1 件ずつヒットした検索（照合は終わっている）
            param ([string[]]$books)
            $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
            foreach ($book in $books) { $queue.Enqueue((newTestHit $book "S" 1)) }
            return @{ Shared = @{ Queue = $queue; Finished = $true; Stop = $false; Total = 0 }; TraceFirstRow = $true }
        }
        function runPosted {
            # 積んである仕事の先頭を 1 つ動かす
            $action = $script:posted[0]
            $script:posted.RemoveAt(0)
            $action.Invoke()
        }
    }

    BeforeEach {
        $script:searchPumpMilliseconds = 1
        $script:groupSleepMilliseconds = 0   # 見出しを作るのに、本当にかける時間（本物の Dispatcher で動かすテストだけが使う）
        $script:fileGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $script:dirtyGroups = New-Object 'System.Collections.Generic.HashSet[object]'
        $script:hitCount = 0
        $script:finished = 0
        $script:reported = New-Object 'System.Collections.Generic.List[string]'
        $script:postedSearch = $null
        $script:posted = New-Object 'System.Collections.Generic.List[object]'
        $script:postedPriorities = New-Object 'System.Collections.Generic.List[string]'
        $dispatcher = [pscustomobject]@{}
        $dispatcher | Add-Member ScriptMethod BeginInvoke {
            param ($action, $priority)
            $script:posted.Add($action)
            $script:postedPriorities.Add("$priority")
        }
        $script:window = [pscustomobject]@{ Dispatcher = $dispatcher }
        $script:timerStops = 0
        $script:searchTimer = [pscustomobject]@{}
        $script:searchTimer | Add-Member ScriptMethod Stop { $script:timerStops++ }
    }

    It "残りがある間だけ、優先度 Background で 1 つずつ積み、全部移したら検索の終わりを 1 回だけ呼ぶ" {
        $script:search = newTestSearch @("a.xlsx", "b.xlsx", "c.xlsx")

        pumpSearch
        $script:hitCount | Should -Be 1
        $script:posted.Count | Should -Be 1

        runPosted
        $script:hitCount | Should -Be 2
        $script:posted.Count | Should -Be 1

        # 3 回目で空になる。時間は使い切っているが、残りが無いので積まない
        runPosted
        $script:hitCount | Should -Be 3
        $script:posted.Count | Should -Be 0
        $script:finished | Should -Be 1
        @($script:postedPriorities) | Should -Be @("Background", "Background")
    }

    It "検索の途中で列が空になったら積まない（次のヒットはタイマーが取り出す）" {
        $script:search = newTestSearch @("a.xlsx")
        $script:search.Shared.Finished = $false
        $script:searchService = [pscustomobject]@{} | Add-Member ScriptMethod IsRunning { return $true } -PassThru

        pumpSearch

        $script:hitCount | Should -Be 1
        $script:posted.Count | Should -Be 0
        $script:finished | Should -Be 0
    }

    It "開いている見出しの行は、1 回の時間の中で作る（行を作って時間を使い切ったら、次の回に回す）" {
        function newFileGroup {
            param ([string]$key, [string]$relDir, [string]$book)
            $group = [pscustomobject]@{
                Book = $book; HitCount = 0; IsExpanded = ($book -ne "閉じている.xlsx")
                Runs = New-Object 'System.Collections.Generic.List[object]'; RunStarts = New-Object 'System.Collections.Generic.List[int]'
            }
            $group | Add-Member -MemberType ScriptMethod -Name AddLocation -Value { param ($location) return $true }
            $script:fileGroups[$key] = $group
            return $group
        }
        $script:rowBooks = New-Object 'System.Collections.Generic.List[string]'
        function ensureDisplayRows {
            param ($group)
            $script:rowBooks.Add("$($group.Book):$($group.HitCount)")
            $script:testClock.ElapsedMilliseconds += 60
        }
        $script:searchPumpMilliseconds = 50
        $script:search = newTestSearch @("閉じている.xlsx", "a.xlsx", "b.xlsx")

        pumpSearch

        # 閉じている見出しの行は作らない。a の行を作って時間を使い切ったので、b は次の回
        @($script:rowBooks) | Should -Be @("a.xlsx:1")
        $script:search.Shared.Queue.Count | Should -Be 1
        $script:posted.Count | Should -Be 1
    }

    It "積んである間にタイマーの回が来ても、重ねて積まない" {
        $script:search = newTestSearch @("a.xlsx", "b.xlsx", "c.xlsx", "d.xlsx")

        pumpSearch
        pumpSearch

        $script:hitCount | Should -Be 2
        $script:posted.Count | Should -Be 1
    }

    It "積んだあとに<name>ら、積んであった回は何もしない" -TestCases @(
        @{ name = "次の検索に替わった"; books = @("x.xlsx", "y.xlsx") }
        @{ name = "検索が終わった・捨てられた"; books = $null }
    ) {
        param ($name, $books)
        $old = newTestSearch @("a.xlsx", "b.xlsx", "c.xlsx")
        $script:search = $old
        pumpSearch
        $script:hitCount = 0
        $script:search = $(if ($books) { newTestSearch $books } else { $null })

        runPosted

        $script:hitCount | Should -Be 0
        $script:finished | Should -Be 0
        $script:timerStops | Should -Be 0
        $script:posted.Count | Should -Be 0
        $old.Shared.Queue.Count | Should -Be 2
        if ($books) {
            $script:search.Shared.Queue.Count | Should -Be 2
            # 次の検索は、自分の回を積める
            pumpSearch
            $script:posted.Count | Should -Be 1
            runPosted
            $script:hitCount | Should -Be 2
            $script:finished | Should -Be 1
        }
    }

    It "中止した検索は、届いている分を移し切って 1 回だけ終わる（中止する前に積んだ回も同じ検索の続き）" {
        $script:search = newTestSearch @("a.xlsx", "b.xlsx")
        pumpSearch
        $script:search.Shared.Stop = $true

        runPosted

        $script:hitCount | Should -Be 2
        $script:finished | Should -Be 1
        $script:posted.Count | Should -Be 0
    }

    It "積んだ回が例外で止まったら、知らせて積み直さず、次のタイマーの回から続ける" {
        $script:search = newTestSearch @("a.xlsx", "b.xlsx", "c.xlsx", "d.xlsx")
        pumpSearch
        Mock flushResults { throw "表の失敗" }

        runPosted

        @($script:reported) | Should -Be @("表の失敗")
        $script:posted.Count | Should -Be 0

        Mock flushResults { }
        pumpSearch
        $script:posted.Count | Should -Be 1
    }

    It "窓が閉じたあと（stopSearchPump）は、タイマーを止め、積んであった回も何もしない" {
        $script:search = newTestSearch @("a.xlsx", "b.xlsx")
        pumpSearch

        stopSearchPump
        runPosted

        $script:timerStops | Should -Be 1
        $script:hitCount | Should -Be 1
        $script:posted.Count | Should -Be 0
    }

    It "本物の Dispatcher で続けて積んでも、ほかのタイマーと、先に動くべき仕事（入力の優先度）が間に回る" {
        $dispatcher = [System.Windows.Threading.Dispatcher]::CurrentDispatcher
        $script:window = [pscustomobject]@{ Dispatcher = $dispatcher }
        $script:search = newTestSearch @(1..100 | ForEach-Object { "$_.xlsx" })
        $script:groupSleepMilliseconds = 5
        $script:frame = New-Object System.Windows.Threading.DispatcherFrame
        $script:hitsAtTick = New-Object 'System.Collections.Generic.List[int]'
        $script:hitsAtInput = -1
        $other = New-Object System.Windows.Threading.DispatcherTimer
        $other.Interval = [TimeSpan]::FromMilliseconds(20)
        $other.Add_Tick({
            $script:hitsAtTick.Add($script:hitCount)
            if ($script:hitsAtTick.Count -eq 1) {
                [void]$script:window.Dispatcher.BeginInvoke([action]{ $script:hitsAtInput = $script:hitCount }, [System.Windows.Threading.DispatcherPriority]::Input)
            }
            if ($null -eq $script:search) { $script:frame.Continue = $false }
        })
        $limit = New-Object System.Windows.Threading.DispatcherTimer
        $limit.Interval = [TimeSpan]::FromSeconds(60)
        $limit.Add_Tick({ $script:frame.Continue = $false })
        $other.Start()
        $limit.Start()
        try {
            pumpSearch
            [System.Windows.Threading.Dispatcher]::PushFrame($script:frame)
        } finally {
            $other.Stop()
            $limit.Stop()
        }

        $script:hitCount | Should -Be 100
        $script:finished | Should -Be 1
        # 移し終わる前に、ほかのタイマーが来ている
        $script:hitsAtTick[0] | Should -BeLessThan 100
        # そのとき積んだ入力の優先度の仕事は、次の回より先に動く
        $script:hitsAtInput | Should -Be $script:hitsAtTick[0]
    }
}
