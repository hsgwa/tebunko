# 検索の要求と検索の司令のスレッド（tebunko\search\search_run.ps1 の newSearchRequest / invokeSearchRequest、
# tebunko\search\search_service.ps1 の SearchService）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function waitRequest($request, [int]$seconds = 60) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while (!$request.Finished -and $watch.Elapsed.TotalSeconds -lt $seconds) {
            Start-Sleep -Milliseconds 20
        }
        return $request.Finished
    }

    # 別のスレッドが書く記録は、フォルダやファイルの有無でなく、読みたい中身がそろうまで待つ
    function waitTraceText($traceDir, [string[]]$patterns, [int]$seconds = 30) {
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $text = "（tsv が無い）"
        $lastError = ""
        while ($true) {
            try {
                $files = @()
                if (Test-Path -LiteralPath $traceDir) { $files = @(Get-ChildItem -LiteralPath $traceDir -Filter "*.tsv") }
                if ($files.Count -gt 0) {
                    $text = (@($files | ForEach-Object { [System.IO.File]::ReadAllText($_.FullName, [System.Text.Encoding]::UTF8) }) -join "")
                    $missing = @($patterns | Where-Object { $text -notmatch $_ })
                    if ($missing.Count -eq 0) { return $text }
                }
            } catch {
                $lastError = $_.Exception.Message
            }
            if ($watch.Elapsed.TotalSeconds -ge $seconds) { break }
            Start-Sleep -Milliseconds 20
        }
        throw "記録の中身が $seconds 秒たってもそろわなかった。読めた中身: $text 最後の例外: $lastError"
    }

    function takeHits($request) {
        $hits = New-Object System.Collections.Generic.List[object]
        $hit = $null
        while ($request.Queue.TryDequeue([ref]$hit)) {
            $hits.Add($hit)
        }
        return , $hits
    }
}

Describe "newSearchRequest" -Tag Unit {
    It "検索条件を入れ、進み具合を始めの値にする" {
        $request = newSearchRequest "単価" $true @("x") 100 @{ CaseSensitive = $true; FileKinds = @("excel"); IncludeShapes = $false } "C:\ws"
        $request.Word | Should -Be "単価"
        $request.Limit | Should -Be 100
        $request.CaseSensitive | Should -Be $true
        $request.FileFilter | Should -Be (newFileKindFilter @("excel"))
        $request.FileFilter | Should -Not -Be ""
        $request.IncludeShapes | Should -Be $false
        $request.IncludeComments | Should -Be $true
        $request.WorkDir | Should -Be "C:\ws"
        $request.GramUsed | Should -Be $false
        $request.Narrowed | Should -Be $false
        $request.NarrowReason | Should -BeNullOrEmpty
        $request.Total | Should -Be -1
        $request.Finished | Should -Be $false
        $request.IsSynchronized | Should -Be $true
    }
}

Describe "invokeSearchRequest" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "request_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("見積先：`t(株)山田商事", "単価`t105")
        newTsv "$tsvRoot\sub\文書.docx\ページ001.tsv" @("単価は別紙")
        $contentIndexRoot = Join-Path $TestDrive "request_content_index"
        [void](newContentIndexFiles $tsvRoot $contentIndexRoot)
    }

    It "ヒットを列に入れ、件数と終わったことを伝える" {
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
        invokeSearchRequest $request
        $request.Finished | Should -Be $true
        $request.Error | Should -BeNullOrEmpty
        (takeHits $request).Count | Should -Be 2
        $request.Total | Should -Be 2
        $request.Done | Should -Be 2
    }

    It "壊れた本文インデックスのファイルが混ざっても、Error にせず、ほかのヒットを返し、飛ばしたファイルを Skipped に入れる" {
        $brokenRoot = Join-Path $TestDrive "request_broken_content_index"
        [void](newContentIndexFiles $tsvRoot $brokenRoot)
        [void][System.IO.Directory]::CreateDirectory("$brokenRoot\壊れ")
        writeContentIndexFile "$brokenRoot\壊れ\content_index.xlsx.001.tsv" "$([char]0x1E) 版=999`n単価`n"
        $request = newSearchRequest "単価" $true @($brokenRoot) 0
        invokeSearchRequest $request
        $request.Error | Should -BeNullOrEmpty
        (takeHits $request).Count | Should -Be 2
        @($request.Skipped).Count | Should -Be 1
        $request.Skipped[0] | Should -BeLike "*\壊れ\content_index.xlsx.001.tsv"
    }

    It "照合のプールを渡しても同じ結果になる" {
        $pool = newContentIndexWorkerPool 2
        try {
            $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
            invokeSearchRequest $request $pool
            (takeHits $request).Count | Should -Be 2
        } finally {
            $pool.Close()
        }
    }

    It "Excel のヘッダー・フッターの行は、プールの別スレッドでも、図形・コメントを除いた検索でも場所つきでヒットする" {
        $hfTsvRoot = Join-Path $TestDrive "pool_hf_tsv"
        newTsv "$hfTsvRoot\B社.xlsx\$(toIndexFileName "4月[ヘッダー・フッター]")" @("社外秘")
        newTsv "$hfTsvRoot\B社.xlsx\$(toIndexFileName "4月[図形]")" @("A1`t社外秘の図")
        $hfContentIndexRoot = Join-Path $TestDrive "pool_hf_content_index"
        [void](newContentIndexFiles $hfTsvRoot $hfContentIndexRoot)

        $pool = newContentIndexWorkerPool 2
        try {
            $request = newSearchRequest "社外秘" $true @($hfContentIndexRoot) 0 @{ IncludeShapes = $false; IncludeComments = $false }
            invokeSearchRequest $request $pool
            $hits = @(takeHits $request)
            $hits.Count | Should -Be 1
            $hits[0].Location | Should -Be "4月[ヘッダー・フッター]"
        } finally {
            $pool.Close()
        }
    }

    It "照合のプールの別スレッドでも、テキストの長い行を切る（newContentIndexWorkerPool に渡す関数・変数が揃っている）" {
        $poolTsvRoot = Join-Path $TestDrive "pool_text_tsv"
        $longLine = ("あ" * 100000) + "対象語" + ("あ" * 100000)
        newTsv "$poolTsvRoot\長い.log\$(toIndexFileName "本文")" @($longLine)
        $poolContentIndexFiles = newContentIndexFiles $poolTsvRoot (Join-Path $TestDrive "pool_text_content_index")

        $pool = newContentIndexWorkerPool 2
        try {
            # searchContentIndex のタスク分けを経由せず、プールのスレッドに直接照合させる（content_index_search.ps1 と同じ呼び方）
            $search = newSearchRegex "対象語" $true
            $job = $pool.Submit(${contentIndexWorkerScript}.ToString(), @($poolContentIndexFiles, 0, $poolContentIndexFiles.Count, $search.Regex, -1, $search.TextRegex, $search.ScanMode, $null, $null, $null, $null))
            $output = $pool.Receive($job)
            $output[0].Timeout | Should -Be $false
            $hits = @($output[0].Hits)
            $hits.Count | Should -Be 1
            $hits[0].Line.Length | Should -BeLessOrEqual 1002
            $hits[0].Line | Should -Match "対象語"
        } finally {
            $pool.Close()
        }
    }

    It "始める前に取り消されていたら、検索せずに終える" {
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
        $request.Stop = $true
        invokeSearchRequest $request
        $request.Cancelled | Should -Be $true
        $request.Finished | Should -Be $true
        $request.Total | Should -Be -1
    }

    It "検索できなかった理由を Error に入れる（例外は投げない）" {
        Mock getContentIndexFiles { throw "読めません" }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
        invokeSearchRequest $request
        $request.Error | Should -Be "読めません"
        $request.Finished | Should -Be $true
    }

    It "処理の記録（search）を入れると、司令の分の始めと、終わり（<Reason>）を、ワークスペースの trace に書く" -TestCases @(
        @{ Reason = "done"; Stop = $false; Throw = $false }
        @{ Reason = "cancelled"; Stop = $true; Throw = $false }
        @{ Reason = "error"; Stop = $false; Throw = $true }
    ) {
        initTrace "search"
        try {
            if ($Throw) { Mock getContentIndexFiles { throw "読めません" } }
            $workDir = Join-Path $TestDrive ("trace_ws_" + $Reason)
            $request = newSearchRequest "単価" $true @($contentIndexRoot) 0 -workDir $workDir
            $request.Stop = $Stop

            invokeSearchRequest $request

            $traceDir = ([Workspace]::new($workDir)).TraceDir
            $text = [System.IO.File]::ReadAllText(@(Get-ChildItem -LiteralPath $traceDir -Filter "*.tsv")[0].FullName, [System.Text.Encoding]::UTF8)
            $text | Should -Match "search\t司令: 受け取り"
            $text | Should -Match ("search\t司令: 終わり \(" + $Reason + "\)")
        } finally {
            initTrace ""
        }
    }

    It "処理の記録を入れなければ、trace のフォルダを作らない" {
        initTrace ""
        $workDir = Join-Path $TestDrive "trace_ws_off"
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0 -workDir $workDir

        invokeSearchRequest $request

        Test-Path -LiteralPath ([Workspace]::new($workDir)).TraceDir | Should -Be $false
    }
}

Describe "invokeSearchRequest（ファイル名も検索する）" -Tag Io {
    BeforeAll {
        $script:nameWork = Join-Path $TestDrive "name_ws"
        $script:nameOwn = [Workspace]::new($script:nameWork)
        $tsvRoot = Join-Path $TestDrive "name_tsv"
        newTsv "$tsvRoot\営業\単価表.xlsx\Sheet1.tsv" @("品名`t単価")
        newTsv "$tsvRoot\営業\sub\見積.docx\ページ001.tsv" @("単価は別紙")
        [void](newContentIndexFiles $tsvRoot $script:nameOwn.IndexDir)
        writeStatusFile @([pscustomobject]@{ Path = "C:\data\営業"; Name = "営業" }) @(
            (newStatusRow "営業\単価表.xlsx" -state ${stateDone})
            (newStatusRow "営業\sub\見積.docx" -state ${stateDone})
            (newStatusRow "営業\単価の失敗.xlsx" -state ${stateFailed})
            (newStatusRow "営業\sub\単価メモ.txt" -state ${stateDone} -tsvCount "0")
        ) $script:nameOwn.StatusFile

        function invokeNameRequest([string]$word, [int]$limit, [hashtable]$option = @{ IncludeFileNames = $true }, $folders = @($script:nameOwn.IndexDir)) {
            $request = newSearchRequest $word $true $folders $limit $option $script:nameWork
            invokeSearchRequest $request
            $request.Error | Should -BeNullOrEmpty
            return $request
        }
    }

    It "済と失敗のファイルの名前のヒットを、本文のヒットより前に入れる（既定はファイルの名前だけを照合する）" {
        $request = invokeNameRequest "単価" 0
        $hits = takeHits $request
        @($hits | ForEach-Object { "$($_.Book)|$($_.LineNumber)" }) | Should -Be @("単価メモ.txt|0", "単価の失敗.xlsx|0", "単価表.xlsx|0", "単価表.xlsx|1", "見積.docx|1")
        $hits[0].Line | Should -Be "単価メモ.txt"
        $hits[0].Location | Should -Be ""
        $hits[0].IngestFailed | Should -Be $false
        $hits[1].IngestFailed | Should -Be $true
        $request.HitTotal | Should -Be 5
        $request.FileNames.Count | Should -Be 4
        $request.FileNamesStamp | Should -Not -BeNullOrEmpty
    }

    It "フォルダ名も含むなら、該当行はインデックス名の下からの相対パス" {
        $request = invokeNameRequest "sub" 0 @{ IncludeFileNames = $true; IncludeFolderNames = $true }
        # 名前の並びはカルチャで変わる（selectFileNameTargets は CurrentCulture で並べる）ので、序数で並べ直して比べる
        $lines = [string[]]@((takeHits $request) | ForEach-Object { "$($_.Line)|$($_.FolderMatch)" })
        [System.Array]::Sort($lines, [System.StringComparer]::Ordinal)
        $expected = [string[]]@("sub\見積.docx|True", "sub\単価メモ.txt|True")
        [System.Array]::Sort($expected, [System.StringComparer]::Ordinal)
        $lines | Should -Be $expected
    }

    It "オフなら名前を照合しない" {
        $request = invokeNameRequest "単価" 0 @{}
        @((takeHits $request) | Where-Object { $_.LineNumber -eq 0 }).Count | Should -Be 0
        $request.HitTotal | Should -Be 2
        $request.FileNames | Should -BeNullOrEmpty
    }

    It "名前のヒットも上限と件数に数える" {
        $request = invokeNameRequest "単価" 1
        @((takeHits $request) | ForEach-Object { $_.Book }) | Should -Be @("単価メモ.txt")
        $request.Truncated | Should -Be $true
        $request.HitTotal | Should -Be 5
    }

    It "検索対象のフォルダの外の名前は照合しない" {
        $request = invokeNameRequest "単価" 0 @{ IncludeFileNames = $true } @(@{ Root = $script:nameOwn.IndexDir; RelPath = "営業"; Recurse = $false })
        @((takeHits $request) | ForEach-Object { "$($_.Book)|$($_.LineNumber)" }) | Should -Be @("単価の失敗.xlsx|0", "単価表.xlsx|0", "単価表.xlsx|1")
    }

    It "ファイル名の照合の途中で中止されたら、ヒットを列に入れず、本文を照合しない" {
        $script:nameStop = newSearchRequest "単価" $true @($script:nameOwn.IndexDir) 0 @{ IncludeFileNames = $true } $script:nameWork
        Mock searchFileNames {
            $script:nameStop.Stop = $true
            return @{ Hits = @([pscustomobject]@{ Book = "x" }); Count = 1; Cancelled = $true }
        }
        Mock searchContentIndex { return @{ Hits = @(); Total = 0; Truncated = $false; HitTotal = -1; Cancelled = $true; Skipped = @() } }

        invokeSearchRequest $script:nameStop

        $script:nameStop.Cancelled | Should -Be $true
        $script:nameStop.Queue.IsEmpty | Should -Be $true
        Should -Invoke -CommandName searchContentIndex -Times 1 -Exactly -Scope It -ParameterFilter { $headCount -eq 0 }
    }

    It "取り込み一覧が無ければ、本文だけを検索する" {
        $work = Join-Path $TestDrive "name_ws_nostatus"
        $own = [Workspace]::new($work)
        newTsv "$TestDrive\name_tsv_nostatus\営業\単価表.xlsx\Sheet1.tsv" @("品名`t単価")
        [void](newContentIndexFiles "$TestDrive\name_tsv_nostatus" $own.IndexDir)
        $request = newSearchRequest "単価" $true @($own.IndexDir) 0 @{ IncludeFileNames = $true } $work
        invokeSearchRequest $request
        $request.Error | Should -BeNullOrEmpty
        @((takeHits $request) | ForEach-Object { "$($_.Book)|$($_.LineNumber)" }) | Should -Be @("単価表.xlsx|1")
        $request.HitTotal | Should -Be 1
    }
}

Describe "invokeSearchRequest（どの段で中止されても、先の段に進まない）" -Tag Io {
    BeforeDiscovery {
        # invokeSearchRequest が順に呼ぶ段。段を足したら（呼ぶ関数を足したら）ここに行を足し、下の Mock にも足す
        $stages = @(
            @{ Stage = "getGramContentIndexFiles"; Later = @("getContentIndexFiles", "searchContentIndex") }
            @{ Stage = "getContentIndexFiles"; Later = @("searchContentIndex") }
            @{ Stage = "searchContentIndex"; Later = @() }
        )
    }

    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "stage_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105")
        $contentIndexRoot = Join-Path $TestDrive "stage_content_index"
        [void](newContentIndexFiles $tsvRoot $contentIndexRoot)
    }

    It "<Stage> の中で Stop が立つと、Cancelled にして終え、後の段（<Later>）を呼ばず、ヒットを列に入れない" -ForEach $stages {
        $script:stopStage = $Stage
        $script:stopRequest = newSearchRequest "単価" $true @($contentIndexRoot) 0
        Mock getGramContentIndexFiles {
            if ($script:stopStage -eq "getGramContentIndexFiles") { $script:stopRequest.Stop = $true }
            return $null
        }
        Mock getContentIndexFiles {
            if ($script:stopStage -eq "getContentIndexFiles") { $script:stopRequest.Stop = $true }
            return @{ Folders = @(); ContentIndexFiles = @() }
        }
        Mock searchContentIndex {
            if ($script:stopStage -eq "searchContentIndex") { $script:stopRequest.Stop = $true }
            return @{ Hits = @(); Total = 0; Truncated = $false; Cancelled = $true; Skipped = @() }
        }

        invokeSearchRequest $script:stopRequest

        $script:stopRequest.Cancelled | Should -Be $true
        $script:stopRequest.Finished | Should -Be $true
        $script:stopRequest.Error | Should -BeNullOrEmpty
        $script:stopRequest.Queue.IsEmpty | Should -Be $true
        Should -Invoke -CommandName $Stage -Times 1 -Exactly -Scope It
        foreach ($name in $Later) {
            Should -Invoke -CommandName $name -Times 0 -Exactly -Scope It
        }
        # 止める合図は、要求そのものを渡す（作業スレッドにも渡せる）
        Should -Invoke -CommandName $Stage -Times 1 -Exactly -Scope It -ParameterFilter { [object]::ReferenceEquals($stopSignal, $script:stopRequest) }
    }

    It "invokeSearchRequest が呼ぶ検索・インデックスの関数は、すべて段の表にあるか、止める必要の無い短い呼び出しとして許されている（段を足したとき表に足し忘れない）" -ForEach @(@{ Stages = $stages }) {
        # 止める必要の無い短い呼び出しは、ここに名前と理由を書く
        $allowed = @{
            getSearchOverflowRoot = "溢れの置き場所の名前を組み立てるだけ"
            getSearchOverflowPidDir = "溢れの置き場所の名前を組み立てるだけ"
            testSearchOverflowRoot = "検索の始めに 1 回、置き場所の根を確かめるだけ（検索の中身の段ではない）"
            removeSearchOverflow = "検索の始めに 1 回、前の溢れを消すだけ（検索の中身の段ではない）"
            initSearchOverflow = "検索の始めに 1 回、溢れの置き場所を決めるだけ（検索の中身の段ではない）"
            tryNarrowSearch = "絞る段。列挙の後と選んだ後で自分で中止を見る（search_narrow.Tests.ps1）"
            updateSearchRecord = "最後まで終えた後に、次の要求のための記録を置き換えるだけ"
            setSearchResult = "searchContentIndex の結果を要求に入れるだけ（照合は終わっている）"
            searchRequestFileNames = "ファイル名の照合。中で 1,024 件ごとに中止を見て（matchFileNames）、中止ならヒットを列に入れない。後の searchContentIndex は始めに中止を見て照合しない（ファイル名も検索する、の It）"
            getSearchedFiles = "列挙の後に 1 回、照合するファイルの一覧を作り、絞れなかったときだけ gram 索引の目録のファイルがあるかを見る（索引が無いことを画面に伝える）"
        }
        $parse = { param ($path) [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null) }
        $defined = New-Object System.Collections.Generic.HashSet[string]
        foreach ($dir in @("search", "index")) {
            foreach ($file in (Get-ChildItem -LiteralPath "${scriptsDir}\tebunko\$dir" -Filter "*.ps1")) {
                foreach ($function in (& $parse $file.FullName).FindAll({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
                    [void]$defined.Add($function.Name)
                }
            }
        }
        # invokeSearchRequest は処理の記録を足して invokeSearchRequestBody を呼ぶだけ。段は本体にある
        $body = (Get-Command invokeSearchRequestBody).ScriptBlock.Ast
        $called = @($body.FindAll({ param ($node) $node -is [System.Management.Automation.Language.CommandAst] }, $true) |
                ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -and $defined.Contains($_) } | Sort-Object -Unique)
        $called.Count | Should -BeGreaterThan 0
        $stageNames = @($Stages | ForEach-Object { $_.Stage })
        $unexpected = @($called | Where-Object { $stageNames -notcontains $_ -and !$allowed.ContainsKey($_) })
        $unexpected | Should -Be @()
        # 表の段は、実際に呼ばれている
        @($stageNames | Where-Object { $called -notcontains $_ }) | Should -Be @()
    }
}

Describe "SearchService" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "service_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105", "単価`t200")
        newTsv "$tsvRoot\B社.xlsx\Sheet1.tsv" @("単価`t300")
        $contentIndexRoot = Join-Path $TestDrive "service_content_index"
        [void](newContentIndexFiles $tsvRoot $contentIndexRoot)
        $libLoad = getPartLoad lib
    }

    It "要求を順に実行し、同じスレッドを使い続ける" {
        $service = newSearchService (newTsvTextCache) 2
        try {
            $first = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0))
            waitRequest $first | Should -Be $true
            (takeHits $first).Count | Should -Be 3
            $thread = $service.PowerShell
            $second = $service.Request((newSearchRequest "200" $true @($contentIndexRoot) 0))
            waitRequest $second | Should -Be $true
            (takeHits $second).Count | Should -Be 1
            [object]::ReferenceEquals($thread, $service.PowerShell) | Should -Be $true
            $service.IsRunning() | Should -Be $true
            $service.GetFailure() | Should -Be ""
        } finally {
            $service.Close()
        }
    }

    It "処理の記録（search）を入れると、司令のスレッドが同じ起点で記録を書き、用意が済んだ時刻を画面のスレッドが読める" {
    initTrace "search"
    $workDir = Join-Path $TestDrive "service_trace_ws"
    $service = newSearchService (newTsvTextCache) 1
    try {
        $request = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0 -workDir $workDir))
        waitRequest $request | Should -Be $true
        $service.GetReadyTicks() | Should -BeGreaterThan 0
        # 記録は Finished を立てたあとに書く。少し待つ
        $traceDir = ([Workspace]::new($workDir)).TraceDir
        $text = waitTraceText $traceDir @("search\t司令: 受け取り", "search\t司令: 終わり \(done\)")
        $text | Should -Match "search\t司令: 受け取り"
        $text | Should -Match "search\t司令: 終わり \(done\)"
    } finally {
        $service.Close()
        initTrace ""
    }
}

It "処理の記録を入れなければ、用意が済んだ時刻は 0 のままで、記録のファイルは作らない" {
    initTrace ""
    $workDir = Join-Path $TestDrive "service_notrace_ws"
    $service = newSearchService (newTsvTextCache) 1
    try {
        $request = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0 -workDir $workDir))
        waitRequest $request | Should -Be $true
        $service.GetReadyTicks() | Should -Be 0
        Test-Path -LiteralPath ([Workspace]::new($workDir)).TraceDir | Should -Be $false
    } finally {
        $service.Close()
    }
}

It "語が長くなった次の要求は前の結果から絞り、読んだ内容の整理（世代を進める）をしない" {
        $cache = newTsvTextCache
        $service = newSearchService $cache 2
        try {
            $first = $service.Request((newSearchRequest "単" $true @($contentIndexRoot) 100))
            waitRequest $first | Should -Be $true
            $first.Narrowed | Should -Be $false
            (takeHits $first).Count | Should -Be 3
            # 司令が整理（世代を進める）のは要求が終わった後なので、少し待つ
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($cache.Generation[0] -lt 1 -and $watch.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 20 }
            $generation = $cache.Generation[0]
            $generation | Should -BeGreaterThan 0
            $second = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 100))
            waitRequest $second | Should -Be $true
            $second.Narrowed | Should -Be $true
            (takeHits $second).Count | Should -Be 3
            Start-Sleep -Milliseconds 300
            $cache.Generation[0] | Should -Be $generation
            # 同じ語をもう一度渡すと全体を探し直す（整理もする）
            $third = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 100))
            waitRequest $third | Should -Be $true
            $third.Narrowed | Should -Be $false
            (takeHits $third).Count | Should -Be 3
        } finally {
            $service.Close()
        }
    }

    It "次の要求を渡すと、前の要求を取り消す" {
        $service = newSearchService $null 1
        try {
            $first = newSearchRequest "単価" $true @($contentIndexRoot) 0
            [void]$service.Request($first)
            $second = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0))
            $first.Stop | Should -Be $true
            waitRequest $second | Should -Be $true
            (takeHits $second).Count | Should -Be 3
        } finally {
            $service.Close()
        }
    }

    It "Export は、実行中の検索を取り消さず、上限を超えた分も照合し直して書き出し、Cancel は書き出しも止める" {
        $ws = Join-Path $TestDrive "ws_export"
        $own = [Workspace]::new($ws)
        $out = Join-Path $ws "export_result.xlsx"
        $service = newSearchService (newTsvTextCache) 1
        try {
            $search = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 1 @{} $ws))
            waitRequest $search | Should -Be $true
            $search.Truncated | Should -Be $true
            $shown = @(takeHits $search)
            $export = $service.Export((newExportRequest $search $out $shown "" "単価" "xlsx"))
            $search.Stop | Should -Not -Be $true
            waitRequest $export | Should -Be $true
            $export.Outcome | Should -Be "Done"
            $export.Written | Should -Be 3
            # 書き出しは、検索の要求（上限を超えた分を照合し直す元）を変えない
            $search.Truncated | Should -Be $true
            # 書き出しも Cancel で止まる
            $next = $service.Export((newExportRequest $search $out $shown "" "単価" "xlsx"))
            $service.Cancel()
            $next.Stop | Should -Be $true
            waitRequest $next | Should -Be $true
        } finally {
            $service.Close()
        }
    }

    It "閉じるとスレッドを止める。Close は何度呼んでもよい" {
        $service = newSearchService $null 1
        $service.IsRunning() | Should -Be $true
        $service.Close()
        $service.Close()
        $service.IsRunning() | Should -Be $false
    }

    It "ワークスペースを切り替えて検索すると、前のワークスペースの一時ファイル（出力の本文など）を次の検索の始めに消し、閉じると今のものも消す" {
        $wsA = Join-Path $TestDrive "ws_a"
        $wsB = Join-Path $TestDrive "ws_b"
        $pidA = getSearchOverflowPidDir ([Workspace]::new($wsA).TmpRoot)
        $pidB = getSearchOverflowPidDir ([Workspace]::new($wsB).TmpRoot)
        $service = newSearchService $null 1
        try {
            $first = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 1 @{} $wsA))
            waitRequest $first | Should -Be $true
            # 出力の本文の一時ファイルが残っているつもり（上限を超えた分は書き溜めないので、検索は一時ファイルを作らない）
            [void][System.IO.Directory]::CreateDirectory("$pidA\export")
            Set-Content -LiteralPath "$pidA\export\body.tmp" -Value "x"
            $second = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 1 @{} $wsB))
            waitRequest $second | Should -Be $true
            [System.IO.Directory]::Exists($pidA) | Should -Be $false
            [void][System.IO.Directory]::CreateDirectory("$pidB\export")
            Set-Content -LiteralPath "$pidB\export\body.tmp" -Value "x"
        } finally {
            $service.Close()
        }
        [System.IO.Directory]::Exists($pidB) | Should -Be $false
    }

    It "司令のスレッドが止まっていたら理由を返し、次の要求で作り直す（zip 版。読み込む先が無い）" {
        $brokenLibLoad = @{
            State   = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
            Prelude = ". '$(Join-Path $TestDrive "無い.ps1")'"
        }
        $service = [SearchService]::new(${searchServiceScript}.ToString(), $brokenLibLoad, $null, 1, ${searchServiceCloseMilliseconds})
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($service.IsRunning() -and $watch.Elapsed.TotalSeconds -lt 30) {
                Start-Sleep -Milliseconds 20
            }
            $service.IsRunning() | Should -Be $false
            $service.GetFailure() | Should -Not -BeNullOrEmpty
            $service.LibLoad = $libLoad
            $request = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0))
            waitRequest $request | Should -Be $true
            (takeHits $request).Count | Should -Be 3
        } finally {
            $service.Close()
        }
    }

    It "司令のスレッドが止まっているときの Export は、スレッドを作り直し、溢れは消えているので表の分だけを書く" {
        $ws = Join-Path $TestDrive "ws_export_rebuild"
        $out = Join-Path $ws "export_result.xlsx"
        $brokenLibLoad = @{
            State   = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
            Prelude = ". '$(Join-Path $TestDrive "無い.ps1")'"
        }
        $service = [SearchService]::new(${searchServiceScript}.ToString(), $brokenLibLoad, $null, 1, ${searchServiceCloseMilliseconds})
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($service.IsRunning() -and $watch.Elapsed.TotalSeconds -lt 30) {
                Start-Sleep -Milliseconds 20
            }
            $service.IsRunning() | Should -Be $false
            $service.LibLoad = $libLoad
            $source = @{
                WorkDir = $ws; Truncated = $true; CountTimeout = $true; Cancelled = $false
            }
            $shown = @([pscustomobject]@{ RelDir = ""; Book = "A社.xlsx"; Location = "Sheet1"; LineNumber = 1; Line = "単価`t105" })
            $export = $service.Export((newExportRequest $source $out $shown "" "単価" "xlsx"))
            $service.IsRunning() | Should -Be $true
            waitRequest $export | Should -Be $true
            $export.Outcome | Should -Be "Done"
            $export.Scope | Should -Be "HeadOnly"
            $export.HeadOnlyReason | Should -Be "CountTimeout"
            $export.Written | Should -Be 1
        } finally {
            $service.Close()
        }
    }

    It "司令のスレッドが止まっていたら理由を返す（単一 .ps1 版。部品を読み込む関数が失敗する）" {
        $brokenState = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2()
        $brokenEntry = New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry("importTebunkoPart", 'throw "部品を読み込めません"')
        $brokenState.Commands.Add($brokenEntry)
        $brokenLibLoad = @{ State = $brokenState; Prelude = ". importTebunkoPart" }
        $service = [SearchService]::new(${searchServiceScript}.ToString(), $brokenLibLoad, $null, 1, ${searchServiceCloseMilliseconds})
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($service.IsRunning() -and $watch.Elapsed.TotalSeconds -lt 30) {
                Start-Sleep -Milliseconds 20
            }
            $service.IsRunning() | Should -Be $false
            $service.GetFailure() | Should -Not -BeNullOrEmpty
        } finally {
            $service.Close()
        }
    }

    It "スレッドの数を省くと、コア数から決める（getWorkerCount）" {
        $service = newSearchService
        try {
            $service.Workers | Should -Be (getWorkerCount)
        } finally {
            $service.Close()
        }
        $pool = newContentIndexWorkerPool
        try {
            $pool.Size | Should -Be (getWorkerCount)
        } finally {
            $pool.Close()
        }
    }

    It "閉じるときに司令のスレッドが止まらなければ、スレッドを止めて片づける" {
        # 要求の列を見ずに動き続ける司令のスクリプト（照合が長引いている、など）
        $service = [SearchService]::new('param ($requests, $cache, $workers) Start-Sleep -Seconds 60', $libLoad, $null, 1, 200)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $service.Close()
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 30
        $service.IsRunning() | Should -Be $false
    }

    It "司令のスレッドが止めずにエラーだけを書いて終わったら、その内容を理由として返す" {
        $service = [SearchService]::new('param ($requests, $cache, $workers) Write-Error "司令のエラー"', $libLoad, $null, 1, 5000)
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($service.IsRunning() -and $watch.Elapsed.TotalSeconds -lt 30) {
                Start-Sleep -Milliseconds 20
            }
            $service.GetFailure() | Should -Match "司令のエラー"
        } finally {
            $service.Close()
        }
    }
}

Describe "trimTsvTextCache" -Tag Unit {
    BeforeAll {
        function addEntry($cache, [string]$path, [int]$chars, [long]$generation) {
            $cache.Texts[$path] = [object[]]@(0L, 0L, ("x" * $chars), @(), $generation)
            $cache.Chars[0] += $chars
        }
    }

    It "上限の 9 割以下なら何も追い出さず、世代だけ進める" {
        $cache = newTsvTextCache 100
        addEntry $cache "a" 50 0
        trimTsvTextCache $cache | Should -Be 0
        $cache.Texts.Count | Should -Be 1
        $cache.Generation[0] | Should -Be 1
    }

    It "超えていたら、今の世代で使わなかったものを古い世代から追い出す" {
        $cache = newTsvTextCache 100
        $cache.Generation[0] = 3
        addEntry $cache "old1" 30 1
        addEntry $cache "old2" 30 2
        addEntry $cache "now" 35 3
        trimTsvTextCache $cache | Should -Be 1
        @($cache.Texts.Keys | Sort-Object) -join "," | Should -Be "now,old2"
        $cache.Chars[0] | Should -Be 65
        $cache.Generation[0] | Should -Be 4
    }

    It "今の世代で使ったものは、上限を超えていても残す" {
        $cache = newTsvTextCache 100
        addEntry $cache "now1" 60 0
        addEntry $cache "now2" 40 0
        trimTsvTextCache $cache | Should -Be 0
        $cache.Texts.Count | Should -Be 2
    }
}

Describe "読んだ内容の世代（searchContentIndex）" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "generation_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105")
        $contentIndexFiles = newContentIndexFiles $tsvRoot (Join-Path $TestDrive "generation_content_index")
    }

    It "入れたとき・使ったときの世代を残す" {
        $cache = newTsvTextCache
        [void](searchContentIndex "単価" $contentIndexFiles $true -cache $cache)
        $cache.Texts[$contentIndexFiles[0].Path][4] | Should -Be 0
        [void](trimTsvTextCache $cache)
        [void](searchContentIndex "単価" $contentIndexFiles $true -cache $cache)
        $cache.Texts[$contentIndexFiles[0].Path][4] | Should -Be 1
    }
}

Describe "検索の司令のスクリプト（searchServiceScript）" -Tag Io {
    BeforeAll {
        # 司令のスレッドで動くスクリプトを、このスレッドで直接動かして確かめる
        $tsvRoot = Join-Path $TestDrive "script_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105", "単価`t200")
        newTsv "$tsvRoot\B社.xlsx\Sheet1.tsv" @("単価`t300")
        $contentIndexRoot = Join-Path $TestDrive "script_content_index"
        [void](newContentIndexFiles $tsvRoot $contentIndexRoot)
    }

    It "要求の列の要求を順に実行し、検索のたびに読んだ内容を整理する。列が閉じられたら終わる" {
        $requests = New-Object 'System.Collections.Concurrent.BlockingCollection[hashtable]'
        $first = newSearchRequest "単価" $true @($contentIndexRoot) 0
        $second = newSearchRequest "300" $true @($contentIndexRoot) 0
        $requests.Add($first)
        $requests.Add($second)
        $requests.CompleteAdding()
        $cache = newTsvTextCache

        & ${searchServiceScript} $requests $cache 2

        $first.Finished | Should -Be $true
        (takeHits $first).Count | Should -Be 3
        (takeHits $second).Count | Should -Be 1
        # 検索 1 回ごとに世代を進める（trimTsvTextCache）
        $cache.Generation[0] | Should -Be 2
    }

    It "書き出しの要求は invokeSearchExport で実行し、検索の世代は進めない" {
        $ws = Join-Path $TestDrive "script_export_ws"
        $out = Join-Path $ws "export_result.xlsx"
        $search = newSearchRequest "単価" $true @($contentIndexRoot) 0 @{} $ws
        $requests = New-Object 'System.Collections.Concurrent.BlockingCollection[hashtable]'
        $requests.Add($search)
        $cache = newTsvTextCache
        $export = newExportRequest $search $out @() "" "単価" "xlsx"
        $requests.Add($export)
        $requests.CompleteAdding()

        & ${searchServiceScript} $requests $cache 1

        $export.Finished | Should -Be $true
        $export.Outcome | Should -Be "Done"
        # 検索の 1 回だけ世代が進む（書き出しでは進めない）
        $cache.Generation[0] | Should -Be 1
    }
}

Describe "invokeSearchRequest（gram 索引）" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "gram_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105")
        newTsv "$tsvRoot\B社.xlsx\Sheet1.tsv" @("別の本文")
        $contentIndexRoot = Join-Path $TestDrive "gram_content_index"
        $contentIndexFiles = newContentIndexFiles $tsvRoot $contentIndexRoot
    }

    It "gram 索引で絞れたら GramUsed が立ち、絞った分だけを照合する" {
        $narrowed = @{ Folders = @(); ContentIndexFiles = @($contentIndexFiles | Select-Object -First 1) }
        Mock getGramContentIndexFiles { $narrowed }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0 @{}
        invokeSearchRequest $request
        $request.Error | Should -BeNullOrEmpty
        $request.GramUsed | Should -Be $true
        $request.Total | Should -Be 1
    }

    It "gram 索引で絞れなかったら、すべてを照合する（GramUsed は立たない）" {
        Mock getGramContentIndexFiles { $null }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
        invokeSearchRequest $request
        $request.GramUsed | Should -Be $false
        $request.Total | Should -Be @($contentIndexFiles).Count
        (takeHits $request).Count | Should -Be 1
    }

    It "gram 索引で絞れなかったときは、その中で列挙した結果を使い回し、列挙をやり直さない" {
        $listed = @{ Folders = @(@{ Path = $contentIndexRoot; Root = $contentIndexRoot; Exists = $true; Count = @($contentIndexFiles).Count }); ContentIndexFiles = [hashtable[]]@($contentIndexFiles) }
        Mock getGramContentIndexFiles { $enumerated.Index = $listed; $null }
        Mock getContentIndexFiles { throw "列挙をやり直した" }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0
        invokeSearchRequest $request
        $request.Error | Should -BeNullOrEmpty
        $request.GramUsed | Should -Be $false
        $request.Total | Should -Be @($contentIndexFiles).Count
        (takeHits $request).Count | Should -Be 1
        Should -Invoke -CommandName getContentIndexFiles -Times 0 -Exactly -Scope It
    }

    It "gram 索引で 0 件まで絞ったとき、GramUsed が立ち、集めた数は 0（画面は「インデックスが未作成」にしない）" {
        Mock getGramContentIndexFiles { @{ Folders = @(); ContentIndexFiles = @() } }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0 @{}
        invokeSearchRequest $request
        $request.Error | Should -BeNullOrEmpty
        $request.GramUsed | Should -Be $true
        $request.IndexTotal | Should -Be 0
        $request.Total | Should -Be 0
        (takeHits $request).Count | Should -Be 0
    }

    It "gram 索引で絞った候補が、ファイルの種類の絞り込みで全部外れたとき、GramUsed が立つ（ヒットは 0 件）" {
        $narrowed = @{ Folders = @(); ContentIndexFiles = @($contentIndexFiles | Select-Object -First 1) }
        Mock getGramContentIndexFiles { $narrowed }
        $request = newSearchRequest "単価" $true @($contentIndexRoot) 0 @{ FileKinds = @("word") }
        invokeSearchRequest $request
        $request.GramUsed | Should -Be $true
        $request.IndexTotal | Should -Be 1
        (takeHits $request).Count | Should -Be 0
    }
}

Describe "invokeSearchPrewarm（用意の空の検索）" -Tag Io {
    BeforeAll {
        function script:newPrewarmWorkspace {
            # インデックス「営業」に本文インデックスのファイルを 2 つ置き、gram 索引を作ったワークスペースを返す
            param ([string]$dir, [bool]$gram = $true)
            $ws = [Workspace]::new($dir)
            foreach ($item in @(@("a", "A.xlsx", "単価 105"), @("b", "B.xlsx", "見積書 千代田区"))) {
                $path = Join-Path $ws.IndexDir "営業\$($item[0])\content_index.xlsx.001.tsv"
                [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
                writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $item[1]; Places = @(@{ Place = "S"; Text = $item[2] }) }))
            }
            if ($gram) { [void](updateGramIndexOf $ws.IndexDir $ws.GramDir "営業") }
            return $ws
        }

        function script:getTreeSnapshot {
            # フォルダの下のすべてのファイル・フォルダのパスと、ファイルの大きさ・更新日時（書き換えていないことを比べる）。
            # フォルダの更新日時は、中にファイルを作った少し後に変わることがあるので比べない（作った・消したものはパスで分かる）
            param ([string]$dir)
            return @(Get-ChildItem -LiteralPath $dir -Recurse -Force | Sort-Object FullName | ForEach-Object {
                    if ($_.PSIsContainer) { "$($_.FullName)|d" } else { "$($_.FullName)|$($_.Length)|$($_.LastWriteTimeUtc.Ticks)" }
                })
        }
    }

    It "列挙・gram 索引の区画を開く・照合の用意を通し、本文インデックスのファイルは読まない（照合に空の一覧を渡す）" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_read")
        $segmentCache = newGramSegmentCache
        Mock searchContentIndex { @{ Hits = @(); Total = 0; Truncated = $false; Cancelled = $false; Skipped = @() } }
        invokeSearchPrewarm $ws $null $segmentCache @{ Stop = $false } | Should -Be $true
        @(getGramSegmentCacheItems $segmentCache).Count | Should -Be 1
        Should -Invoke -CommandName searchContentIndex -Times 1 -Exactly -Scope It -ParameterFilter { @($contentIndexFiles).Count -eq 0 }
    }

    It "検索対象は、インデックスの置き場の直下のインデックス名ごと（画面の本物の検索と同じ形。名前の順）。置き場が無ければ空" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_targets")
        [void][System.IO.Directory]::CreateDirectory((Join-Path $ws.IndexDir "総務"))
        [void][System.IO.Directory]::CreateDirectory((Join-Path $ws.IndexDir "Abc"))
        $targets = @(getSearchPrewarmTargets $ws)
        @($targets | ForEach-Object { $_.RelPath }) | Should -Be @([string[]]@("Abc", "営業", "総務") | Sort-Object)
        @($targets | Where-Object { $_.Root -ne $ws.IndexDir -or !$_.Recurse }).Count | Should -Be 0
        @(getSearchPrewarmTargets ([Workspace]::new((Join-Path $TestDrive "prewarm_none")))).Count | Should -Be 0
    }

    It "ワークスペース（本文インデックス・gram 索引・溢れの置き場）と設定ファイルを書き換えない" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_write")
        # 前の検索の溢れが残っているつもり（本当の検索は始めに消すが、用意の空の検索は消さない）
        $overflow = getSearchOverflowPidDir $ws.TmpRoot
        [void][System.IO.Directory]::CreateDirectory("$overflow\export")
        Set-Content -LiteralPath "$overflow\export\body.tmp" -Value "x"
        $settings = if (Test-Path -LiteralPath ${settingsFile}) { (Get-Item -LiteralPath ${settingsFile}).LastWriteTimeUtc.Ticks } else { $null }
        $before = getTreeSnapshot $ws.Dir
        invokeSearchPrewarm $ws $null (newGramSegmentCache) @{ Stop = $false } | Should -Be $true
        getTreeSnapshot $ws.Dir | Should -Be $before
        $after = if (Test-Path -LiteralPath ${settingsFile}) { (Get-Item -LiteralPath ${settingsFile}).LastWriteTimeUtc.Ticks } else { $null }
        $after | Should -Be $settings
    }

    It "gram 索引が無いときも、列挙だけは通し、本文は読まない" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_nogram") $false
        Mock getContentIndexFiles { @{ Folders = @(); ContentIndexFiles = @() } }
        Mock searchContentIndex { @{ Hits = @(); Total = 0; Truncated = $false; Cancelled = $false; Skipped = @() } }
        invokeSearchPrewarm $ws $null (newGramSegmentCache) @{ Stop = $false } | Should -Be $true
        Should -Invoke -CommandName getContentIndexFiles -Times 1 -Exactly -Scope It
        Should -Invoke -CommandName searchContentIndex -Times 1 -Exactly -Scope It -ParameterFilter { @($contentIndexFiles).Count -eq 0 }
    }

    It "列挙の途中で止める合図が立つと、区画を開かず、照合の用意に進まずに `$false を返し、同じ入れ物での本物の検索は同じ結果になる" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_stop")
        $script:prewarmSignal = @{ Stop = $false }
        # 空の検索の列挙（インデックス名 1 つ）の後に、要求が来たつもりで合図を立てる。本物の検索の列挙は本物の関数のまま
        Mock getContentIndexFiles { $script:prewarmSignal.Stop = $true; @{ Folders = @(); ContentIndexFiles = [hashtable[]]@() } } -ParameterFilter { [object]::ReferenceEquals($stopSignal, $script:prewarmSignal) }
        Mock searchContentIndex { @{ Hits = @(); Total = 0; Truncated = $false; Cancelled = $false; Skipped = @() } } -ParameterFilter { [object]::ReferenceEquals($stopSignal, $script:prewarmSignal) }
        $segmentCache = newGramSegmentCache
        invokeSearchPrewarm $ws $null $segmentCache $script:prewarmSignal | Should -Be $false
        Should -Invoke -CommandName getContentIndexFiles -Times 1 -Exactly -Scope It -ParameterFilter { [object]::ReferenceEquals($stopSignal, $script:prewarmSignal) }
        Should -Invoke -CommandName searchContentIndex -Times 0 -Exactly -Scope It -ParameterFilter { [object]::ReferenceEquals($stopSignal, $script:prewarmSignal) }
        @(getGramSegmentCacheItems $segmentCache).Count | Should -Be 0
        $folders = @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true })
        $plain = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $plain
        $warmed = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $warmed $null $null $null $segmentCache
        $warmed.Error | Should -BeNullOrEmpty
        $warmed.GramUsed | Should -Be $true
        @(takeHits $warmed | ForEach-Object { "$($_.RelPath)|$($_.LineNumber)|$($_.Line)" }) |
            Should -Be @(takeHits $plain | ForEach-Object { "$($_.RelPath)|$($_.LineNumber)|$($_.Line)" })
    }

    It "失敗しても例外を投げずに `$false を返す" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_fail")
        Mock getGramContentIndexFiles { throw "読めない" }
        invokeSearchPrewarm $ws $null (newGramSegmentCache) @{ Stop = $false } | Should -Be $false
    }

    It "用意の後の本当の検索は、用意をしないときと同じ結果になり、区画の読んだ中身を使い回す" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_same")
        $folders = @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true })
        $plain = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $plain
        $segmentCache = newGramSegmentCache
        invokeSearchPrewarm $ws $null $segmentCache @{ Stop = $false } | Should -Be $true
        $segment = @(getGramSegmentCacheItems $segmentCache)[0].Segment
        $warmed = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $warmed $null $null $null $segmentCache
        $warmed.Error | Should -BeNullOrEmpty
        $warmed.GramUsed | Should -Be $true
        $plain.GramUsed | Should -Be $true
        $warmed.IndexTotal | Should -Be $plain.IndexTotal
        @(takeHits $warmed | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" }) |
            Should -Be @(takeHits $plain | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" })
        [object]::ReferenceEquals($segment, @(getGramSegmentCacheItems $segmentCache)[0].Segment) | Should -BeTrue
    }

    It "用意で列挙した結果を、置き場が変わっていなければ 1 回目の検索が列挙せずに使い（語: <Word>）、結果は用意をしないときと同じ" -TestCases @(
        @{ Word = "単価" }   # gram 索引で絞れる
        @{ Word = "単" }     # 1 文字は gram 索引で絞れず、全部を照合する
    ) {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_listing_$Word")
        $folders = @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true })
        $plain = newSearchRequest $Word $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $plain
        $segmentCache = newGramSegmentCache
        $listing = newContentIndexListing $ws.IndexDir
        try {
            invokeSearchPrewarm $ws $null $segmentCache @{ Stop = $false } $listing | Should -Be $true
            $listing.Found.Count | Should -Be 1
            Mock findContentIndexFiles { throw "列挙し直した" }
            $warmed = newSearchRequest $Word $true $folders 0 @{} $ws.Dir
            invokeSearchRequest $warmed $null $null $null $segmentCache $listing
        } finally {
            closeContentIndexListing $listing
        }
        Should -Invoke -CommandName findContentIndexFiles -Times 0 -Exactly -Scope It
        $warmed.Error | Should -BeNullOrEmpty
        $warmed.GramUsed | Should -Be $plain.GramUsed
        $warmed.IndexTotal | Should -Be $plain.IndexTotal
        $plainHits = takeHits $plain
        $plainHits.Count | Should -Be 1
        @((takeHits $warmed) | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" }) |
            Should -Be @($plainHits | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" })
    }

    It "用意の後に置き場が変わったら、1 回目の検索は列挙し直し、結果は変わった後に用意をせずに検索したときと同じ" {
        $ws = newPrewarmWorkspace (Join-Path $TestDrive "prewarm_listing_changed")
        $folders = @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true })
        $segmentCache = newGramSegmentCache
        $listing = newContentIndexListing $ws.IndexDir
        try {
            invokeSearchPrewarm $ws $null $segmentCache @{ Stop = $false } $listing | Should -Be $true
            # 取り込みで、語を含む本文インデックスのファイルが足されたつもり（gram 索引には載っていない）
            $path = Join-Path $ws.IndexDir "営業\c\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "C.xlsx"; Places = @(@{ Place = "S"; Text = "単価 300" }) }))
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ($listing.Changes.IsEmpty -and $watch.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 20 }
            $listing.Changes.IsEmpty | Should -BeFalse
            $warmed = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
            invokeSearchRequest $warmed $null $null $null $segmentCache $listing
        } finally {
            closeContentIndexListing $listing
        }
        $plain = newSearchRequest "単価" $true $folders 0 @{} $ws.Dir
        invokeSearchRequest $plain
        $warmed.Error | Should -BeNullOrEmpty
        $warmed.IndexTotal | Should -Be $plain.IndexTotal
        $plainHits = takeHits $plain
        $plainHits.Count | Should -Be 2
        @((takeHits $warmed) | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" }) |
            Should -Be @($plainHits | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.LineNumber)|$($_.Line)" })
    }
}

Describe "invokeSearchMatchPrewarm（照合の用意）" -Tag Io {
    BeforeAll {
        function script:newFakePool([int]$size) {
            # 渡された仕事を数えるだけのプール（仕事は動かさない）
            $fake = [pscustomobject]@{ Size = $size; Submitted = (New-Object System.Collections.Generic.List[object]); Received = 0; Cancelled = 0 }
            # Handle は終わった仕事の形（IsCompleted が立っている）。Pending を渡すと、終わらない仕事にする
            $fake | Add-Member -NotePropertyName Pending -NotePropertyValue $null
            $fake | Add-Member -MemberType ScriptMethod -Name Submit -Value {
                param ($script, $arguments)
                $this.Submitted.Add($arguments)
                $handle = if ($null -ne $this.Pending) { $this.Pending } else { [pscustomobject]@{ IsCompleted = $true; AsyncWaitHandle = $null } }
                return @{ Arguments = $arguments; Handle = $handle }
            }
            $fake | Add-Member -MemberType ScriptMethod -Name Receive -Value { param ($job) $this.Received++; return $null }
            $fake | Add-Member -MemberType ScriptMethod -Name Cancel -Value { param ($job) $this.Cancelled++ }
            return $fake
        }

        function script:getHitKeys($hits) {
            return @($hits | ForEach-Object { "$($_.RelPath)|$($_.Book)|$($_.Location)|$($_.LineNumber)|$($_.Line)" })
        }

        function script:newMatchPrewarmIndex([string]$dir) {
            # 照合するファイルを 2 つ置いた本文インデックスのフォルダ
            foreach ($item in @(@("a", "A.xlsx", "単価 105`n単価 200"), @("b", "B.xlsx", "見積書 単価"))) {
                $path = Join-Path $dir "営業\$($item[0])\content_index.xlsx.001.tsv"
                [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
                writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $item[1]; Places = @(@{ Place = "S"; Text = $item[2] }) }))
            }
            return (getContentIndexFiles @($dir)).ContentIndexFiles
        }
    }

    It "照合するのはメモリの中の正しい形の本文で、用意の語の行を 1 件見つける（<Way>の道）。ファイルは開かない" -TestCases @(
        @{ Way = "PowerShell"; Native = $false }
        @{ Way = "C# の部品（DLL がある run だけ）"; Native = $true }
    ) {
        $native = $null
        if ($Native) {
            $native = getNativeCore
            if ($null -eq $native) { Set-ItResult -Skipped -Because "C# の部品が無い"; return }
        }
        $prewarmInput = newSearchPrewarmMatchInput
        [System.IO.File]::Exists($prewarmInput.Files[0].Path) | Should -BeFalse
        $search = $prewarmInput.Search
        $found = searchContentIndexFiles $prewarmInput.Files 0 1 $search.Regex -1 $search.TextRegex $search.ScanMode $prewarmInput.Cache $null $null $null $null $null 0 64 $native
        @($found.Skipped).Count | Should -Be 0
        $found.Hits.Count | Should -Be 1
        $found.Hits[0].Line | Should -BeLike "*${searchPrewarmWord}*"
    }

    It "司令のスレッドで照合したあと、プールのスレッドの数だけ仕事を渡し、全部受け取って `$true" {
        $pool = newFakePool 3
        invokeSearchMatchPrewarm $pool @{ Stop = $false } | Should -Be $true
        $pool.Submitted.Count | Should -Be 3
        $pool.Received | Should -Be 3
        $pool.Cancelled | Should -Be 0
        @($pool.Submitted | Where-Object { $_[0][0].Path -ne ${searchPrewarmMatchPath} }).Count | Should -Be 0
    }

    It "プールが無ければ、司令のスレッドだけで照合して `$true" {
        invokeSearchMatchPrewarm $null @{ Stop = $false } | Should -Be $true
    }

    It "止める合図が立っていれば、プールに仕事を渡さずに `$false" {
        $pool = newFakePool 3
        invokeSearchMatchPrewarm $pool @{ Stop = $true } | Should -Be $false
        $pool.Submitted.Count | Should -Be 0
    }

    It "プールの仕事が失敗したら例外にし、受け取っていない仕事は止めて捨てる（invokeSearchPrewarm は `$false）" {
        $pool = newFakePool 3
        $pool | Add-Member -MemberType ScriptMethod -Name Receive -Value { param ($job) $this.Received++; throw "失敗" } -Force
        { invokeSearchMatchPrewarm $pool @{ Stop = $false } } | Should -Throw
        $pool.Cancelled | Should -Be 2
        Mock invokeSearchMatchPrewarm { throw "失敗" }
        $ws = [Workspace]::new((Join-Path $TestDrive "match_prewarm_fail"))
        invokeSearchPrewarm $ws $null (newGramSegmentCache) @{ Stop = $false } | Should -Be $false
    }

    It "プールの仕事が終わるのを待つ間に止める合図が立つと、待たずに残りの仕事を止めて捨て、`$false を返す" {
        $pool = newFakePool 3
        $script:waitSignal = @{ Stop = $false }
        # 終わらない仕事。終わったかを 2 回目に見たときに、要求が来たつもりで合図を立てる
        $pending = [pscustomobject]@{ Seen = 0; AsyncWaitHandle = (New-Object System.Threading.ManualResetEvent($false)) }
        $pending | Add-Member -MemberType ScriptProperty -Name IsCompleted -Value { $this.Seen++; if ($this.Seen -ge 2) { $script:waitSignal.Stop = $true }; return $false }
        $pool.Pending = $pending
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            invokeSearchMatchPrewarm $pool $script:waitSignal | Should -Be $false
            $watch.ElapsedMilliseconds | Should -BeLessThan 1000
        } finally {
            $pending.AsyncWaitHandle.Dispose()
        }
        $pool.Submitted.Count | Should -Be 3
        $pool.Received | Should -Be 0
        $pool.Cancelled | Should -Be 3
    }

    It "プールの各スレッドの仕事は、ほかの仕事がそろうのを、止める合図が<Case>（そろわないまま照合する）" -TestCases @(
        @{ Case = "立っていれば待たない"; Stop = $true; Min = 0; Max = 1000 }
        @{ Case = "立っていなければ 2 秒まで待つ"; Stop = $false; Min = 1900; Max = 10000 }
    ) {
        $prewarmInput = newSearchPrewarmMatchInput
        $search = $prewarmInput.Search
        # 2 つの仕事のうち 1 つしか来ない（到着がそろわない）
        $arrived = [System.Threading.CountdownEvent]::new(2)
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            & ${searchPrewarmWorkerScript} $prewarmInput.Files $search.Regex $search.TextRegex $search.ScanMode $prewarmInput.Cache $null $arrived @{ Stop = $Stop }
            $elapsed = $watch.ElapsedMilliseconds
        } finally {
            $arrived.Dispose()
        }
        $elapsed | Should -BeGreaterOrEqual $Min
        $elapsed | Should -BeLessThan $Max
    }

    It "本物のプールで用意を<Case>あと、同じプールでの照合は用意をしないときと同じ結果になる" -TestCases @(
        @{ Case = "最後まで通した"; Stop = "none" }
        @{ Case = "司令のスレッドの照合の後に止めた"; Stop = "thread" }
        @{ Case = "プールに仕事を渡し終えたところで止めた"; Stop = "pool" }
    ) {
        $files = newMatchPrewarmIndex (Join-Path $TestDrive "match_prewarm_same_$Stop")
        $plain = searchContentIndex "単価" $files $true 0 -taskBytes 1
        $script:matchSignal = @{ Stop = $false }
        if ($Stop -eq "thread") {
            # 司令のスレッドの照合が終わったところで、要求が来たつもりで合図を立てる
            Mock searchContentIndexFiles { $script:matchSignal.Stop = $true; @{ Hits = (New-Object System.Collections.Generic.List[psobject]); Skipped = @(); Count = 0; Timeout = $false } } -ParameterFilter { $contentIndexFiles[0].Path -eq ${searchPrewarmMatchPath} }
        }
        $pool = newContentIndexWorkerPool 2
        $given = $pool
        if ($Stop -eq "pool") {
            # 本物のプールに仕事を渡し、全部渡し終えたところで合図を立てる（仕事は動いている途中か、スレッドを作るのを待っている）
            $given = [pscustomobject]@{ Size = $pool.Size; Inner = $pool; Count = 0 }
            $given | Add-Member -MemberType ScriptMethod -Name Submit -Value { param ($script, $arguments) $job = $this.Inner.Submit($script, $arguments); $this.Count++; if ($this.Count -ge $this.Size) { $script:matchSignal.Stop = $true }; return $job }
            $given | Add-Member -MemberType ScriptMethod -Name Receive -Value { param ($job) return $this.Inner.Receive($job) }
            $given | Add-Member -MemberType ScriptMethod -Name Cancel -Value { param ($job) $this.Inner.Cancel($job) }
        }
        try {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            invokeSearchMatchPrewarm $given $script:matchSignal | Should -Be ($Stop -eq "none")
            # 止めたときは、仕事がそろうのを待つ 2 秒を待たない
            if ($Stop -ne "none") { $watch.ElapsedMilliseconds | Should -BeLessThan 2000 }
            $warmed = searchContentIndex "単価" $files $true 0 -taskBytes 1 -pool $pool
        } finally {
            $pool.Close()
        }
        $warmed.Total | Should -Be $plain.Total
        getHitKeys $warmed.Hits | Should -Be (getHitKeys $plain.Hits)
        $plain.Hits.Count | Should -Be 3
    }
}

Describe "SearchService（用意の空の検索）" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "prewarm_service_tsv"
        newTsv "$tsvRoot\A社.xlsx\Sheet1.tsv" @("単価`t105", "単価`t200")
        $contentIndexRoot = Join-Path $TestDrive "prewarm_service_content_index"
        [void](newContentIndexFiles $tsvRoot $contentIndexRoot)

        function script:waitReady($service, [int]$seconds = 60) {
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while (!$service.IsReady() -and $service.IsRunning() -and $watch.Elapsed.TotalSeconds -lt $seconds) {
                Start-Sleep -Milliseconds 20
            }
            return $service.IsReady()
        }
    }

    It "用意（頼んだワークスペースでの空の検索まで）が済むと IsReady が立ち、その後の要求は今までどおり答える" {
        $ws = [Workspace]::new((Join-Path $TestDrive "prewarm_service_ws"))
        foreach ($item in @(@("a", "A.xlsx", "単価 105"), @("b", "B.xlsx", "見積書 千代田区"))) {
            $path = Join-Path $ws.IndexDir "営業\$($item[0])\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $item[1]; Places = @(@{ Place = "S"; Text = $item[2] }) }))
        }
        [void](updateGramIndexOf $ws.IndexDir $ws.GramDir "営業")
        $service = newSearchService (newTsvTextCache) 2 -prewarmDir $ws.Dir
        try {
            waitReady $service | Should -Be $true
            $service.Prewarm.Completed | Should -Be $true
            $service.Prewarm.Dir | Should -Be $ws.Dir
            $request = $service.Request((newSearchRequest "単価" $true @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true }) 0 @{} $ws.Dir))
            waitRequest $request | Should -Be $true
            $request.GramUsed | Should -Be $true
            (takeHits $request).Count | Should -Be 1
            $again = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0))
            waitRequest $again | Should -Be $true
            (takeHits $again).Count | Should -Be 2
        } finally {
            $service.Close()
        }
    }

    It "用意が済む前に来た要求は、空の検索の合図を立てて先に答える（結果は同じ）" {
        $service = newSearchService (newTsvTextCache) 2
        try {
            $request = $service.Request((newSearchRequest "単価" $true @($contentIndexRoot) 0))
            $service.Prewarm.Stop | Should -Be $true
            waitRequest $request | Should -Be $true
            $request.Error | Should -BeNullOrEmpty
            (takeHits $request).Count | Should -Be 2
            $service.IsReady() | Should -Be $true
        } finally {
            $service.Close()
        }
    }

    It "用意の列挙を使い回す見張りは、書き出しの要求では閉じず、1 回目の検索が使い回した後に閉じる" {
        $ws = [Workspace]::new((Join-Path $TestDrive "prewarm_service_listing"))
        $path = Join-Path $ws.IndexDir "営業\a\content_index.xlsx.001.tsv"
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "単価 105" }) }))
        $service = newSearchService (newTsvTextCache) 2 -prewarmDir $ws.Dir
        try {
            waitReady $service | Should -Be $true
            $listing = $service.Prewarm.Listing
            $listing | Should -Not -BeNullOrEmpty
            $listing.Closed | Should -BeFalse
            $listing.Found.Count | Should -Be 1
            # 書き出しの要求を先に挟む（出力先は置き場の外）。書き出しでは閉じない
            $source = newSearchRequest "単価" $true @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true }) 0 @{} $ws.Dir
            $export = $service.Export((newExportRequest $source (Join-Path $TestDrive "prewarm_service_listing_out.csv") @() "" "単価" "csv"))
            waitRequest $export | Should -Be $true
            $listing.Closed | Should -BeFalse
            # 使い回したことが分かるよう、残した一覧を空にしておく（列挙し直せば 1 件当たる）
            foreach ($key in @($listing.Found.Keys)) { $listing.Found[$key] = [hashtable[]]@() }
            $request = $service.Request((newSearchRequest "単価" $true @(@{ Root = $ws.IndexDir; RelPath = "営業"; Recurse = $true }) 0 @{} $ws.Dir))
            waitRequest $request | Should -Be $true
            $request.Error | Should -BeNullOrEmpty
            $request.IndexTotal | Should -Be 0
            (takeHits $request).Count | Should -Be 0
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while (!$listing.Closed -and $watch.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 20 }
            $listing.Closed | Should -BeTrue
        } finally {
            $service.Close()
        }
    }

    It "画面が先に Release を立てていたら（<Release>）、司令は作った見張りを空の検索の前に閉じる" -TestCases @(
        @{ Release = $true }
        @{ Release = $false }
    ) {
        $ws = [Workspace]::new((Join-Path $TestDrive "prewarm_service_release_$Release"))
        [void][System.IO.Directory]::CreateDirectory((Join-Path $ws.IndexDir "営業"))
        $prewarm = [hashtable]::Synchronized(@{ Stop = $false; Ready = $false; Completed = $false; Skipped = ""; Dir = $ws.Dir; Listing = $null; Release = $Release })
        $script:closedAtPrewarm = $null
        Mock invokeSearchPrewarm { $script:closedAtPrewarm = $listing.Closed; $true }
        $requests = New-Object 'System.Collections.Concurrent.BlockingCollection[hashtable]'
        $requests.CompleteAdding()

        & ${searchServiceScript} $requests (newTsvTextCache) 1 $null $prewarm

        Should -Invoke -CommandName invokeSearchPrewarm -Times 1 -Exactly -Scope It
        $script:closedAtPrewarm | Should -Be $Release
        # 終わるときは、どちらも閉じる
        $prewarm.Listing.Closed | Should -BeTrue
    }

    It "Cancel（ワークスペースを移す前）は、用意の列挙を使い回す見張りを閉じ、ワークスペースのフォルダを移せる" {
        $dir = Join-Path $TestDrive "prewarm_service_move"
        $ws = [Workspace]::new($dir)
        $path = Join-Path $ws.IndexDir "営業\a\content_index.xlsx.001.tsv"
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "単価 105" }) }))
        $service = newSearchService (newTsvTextCache) 1 -prewarmDir $ws.Dir
        try {
            waitReady $service | Should -Be $true
            $listing = $service.Prewarm.Listing
            $listing.Closed | Should -BeFalse
            $service.Cancel()
            $listing.Closed | Should -BeTrue
            $service.Prewarm.Release | Should -BeTrue
            { [System.IO.Directory]::Move($dir, "$dir.moved") } | Should -Not -Throw
            # 移した後の検索も答える
            $moved = [Workspace]::new("$dir.moved")
            $request = $service.Request((newSearchRequest "単価" $true @(@{ Root = $moved.IndexDir; RelPath = "営業"; Recurse = $true }) 0 @{} $moved.Dir))
            waitRequest $request | Should -Be $true
            (takeHits $request).Count | Should -Be 1
        } finally {
            $service.Close()
        }
    }

    It "開いてすぐ閉じても、空の検索の合図を立ててスレッドを止める" {
        $service = newSearchService (newTsvTextCache) 2
        $service.Close()
        $service.IsRunning() | Should -Be $false
        $service.Prewarm.Stop | Should -Be $true
    }

    It "ネットワークの場所のワークスペースでは、空の検索をしない（用意は済む）" {
        $service = newSearchService (newTsvTextCache) 1 -prewarmDir "\\tebunko-test-host\share\ws"
        try {
            waitReady $service | Should -Be $true
            $service.Prewarm.Skipped | Should -Be "network"
            $service.Prewarm.Completed | Should -Be $false
        } finally {
            $service.Close()
        }
    }
}
