# インデックス作成の司令（tebunko\indexer\indexer_run.ps1）のうち、数えたあと・取り込み終えたあとの処理の関数
# （applyRemovedPaths・recordIngestedSettings）のテスト。司令全体を通す確かめは indexer.Tests.ps1 にある。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\indexer\indexer_plan.ps1"
    . "${scriptsDir}\tebunko\indexer\index_migrate.ps1"  # findDroppedIndexes（IngestPlanner）
    . "${scriptsDir}\tebunko\indexer\pending_publish.ps1"  # PendingPublish
    . "${scriptsDir}\tebunko\indexer\ingest_timing.ps1"  # IngestTiming
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"  # writeIngestTsv
    . "${scriptsDir}\tebunko\indexer\indexer_run.ps1"
}

Describe "取り込んだ本文をメモリで司令に渡す（writeIngestTsv・collectIngestBook・limitPendingMemory・spillMemoryBooks・publishFlushable）" -Tag Io {
    BeforeEach {
        Mock writeIndexerLog {}
        $root = Join-Path $TestDrive ([guid]::NewGuid().ToString("N"))
        $workspace = newTestWorkspace @{} "$root\work"
        [System.IO.Directory]::CreateDirectory($workspace.IndexDir) | Out-Null
        [System.IO.Directory]::CreateDirectory($workspace.PublishDir) | Out-Null
        ${tmpDir} = "$root\tmp"
        [System.IO.Directory]::CreateDirectory(${tmpDir}) | Out-Null
    }
    AfterEach {
        $script:ingestTsvSink = $null
    }

    It "writeIngestTsv は、集めている間は作業フォルダの TSV を書かずに、ファイルに書いたときと同じ中身で集める（ほかのフォルダには書く）" {
        $units = [ordered]@{ "Sheet1" = @("品名`t数量  ", "", "鉛筆`t3"); "空" = @("  ") }
        $fileCount = writeUnits $units ${tmpDir}
        $files = @{}
        foreach ($path in [System.IO.Directory]::GetFiles(${tmpDir}, "*.tsv")) { $files[[System.IO.Path]::GetFileName($path)] = [System.IO.File]::ReadAllText($path); [System.IO.File]::Delete($path) }
        $script:ingestTsvSink = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
        (writeUnits $units ${tmpDir}) | Should -Be $fileCount
        writeIngestTsv "$root\ほか.tsv" "書く`r`n"
        @([System.IO.Directory]::GetFiles(${tmpDir})).Count | Should -Be 0
        [System.IO.File]::ReadAllText("$root\ほか.tsv") | Should -BeExactly "書く`r`n"
        $script:ingestTsvSink.Count | Should -Be $files.Count
        foreach ($name in $files.Keys) { [string]::CompareOrdinal($script:ingestTsvSink[$name], $files[$name]) | Should -Be 0 }
    }

    It "collectIngestBook は、集めた本文から元のファイルの本文を作り、1 行が検索の上限を超えるときは置き場に移すときと同じ例外にする" {
        $script:ingestTsvSink = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $script:ingestTsvSink[(toIndexFileName "Sheet1")] = "a`r`n"
        $result = @{ Timing = @{ PublishMs = 0.0 } }
        collectIngestBook "営業\見積.xlsx" $result
        $result.Book.Name | Should -Be "見積.xlsx"
        @($result.Book.Places).Count | Should -Be 1
        $result.Book.Places[0].Place | Should -Be "Sheet1"
        $result.Book.Places[0].File | Should -Be (toIndexFileName "Sheet1")
        ${contentIndexSearchMaxBytes} = 1KB
        $script:ingestTsvSink[(toIndexFileName "Sheet1")] = ("あ" * 600) + "`r`n"
        [System.IO.File]::WriteAllText((Join-Path ${tmpDir} (toIndexFileName "Sheet1")), ("あ" * 600) + "`r`n", ${utf8Bom})
        $expected = ""
        try { assertContentIndexBookFits ${tmpDir} "見積.xlsx" } catch { $expected = $_.Exception.Message }
        $expected | Should -Not -BeNullOrEmpty
        { collectIngestBook "営業\見積.xlsx" @{ Timing = @{} } } | Should -Throw $expected
        # 上限に近いだけ（1 行は入る）なら落ちない
        $script:ingestTsvSink[(toIndexFileName "Sheet1")] = (("い" * 100) + "`r`n") * 8
        { collectIngestBook "営業\見積.xlsx" @{ Timing = @{} } } | Should -Not -Throw
    }

    It "limitPendingMemory は、上限を超えている間、いちばん多いフォルダの本文を今の形で置き場の TSV に書き出し、フォルダは書き出し待ちのまま残す" {
        $pending = [PendingPublish]::new()
        $pending.AddBook("営業\a.xlsx", @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = ("a" * 100) + "`r`n"; File = (toIndexFileName "S") }, @{ Place = "T"; Text = "t`r`n"; File = (toIndexFileName "T") }) })
        $pending.AddBook("総務\b.xlsx", @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = (toIndexFileName "S") }) })
        limitPendingMemory $pending 100
        $pending.MemoryBytes | Should -Be 6
        $bookDir = getBookDir "営業\a.xlsx"
        [System.IO.File]::ReadAllText((Join-Path $bookDir (toIndexFileName "S"))) | Should -BeExactly (("a" * 100) + "`r`n")
        [System.IO.File]::ReadAllBytes((Join-Path $bookDir (toIndexFileName "T")))[0..2] | Should -Be @(0xEF, 0xBB, 0xBF)
        [System.IO.Directory]::Exists((getBookDir "総務\b.xlsx")) | Should -Be $false
        $pending.TakeAll().Count | Should -Be 2
        $pending.Requeued.Count | Should -Be 0
    }

    It "spillMemoryBooks は、書けなかった元のファイルを返して続け、2 回呼んでも 2 回は書かない" {
        $folder = [System.IO.Path]::GetDirectoryName((getBookDir "営業\a.xlsx"))
        $memory = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $memory[$folder] = @(@{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = "a`r`n"; File = (toIndexFileName "S") }) }, @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = "無効な名前|.tsv" }) })
        $failed = spillMemoryBooks $memory @()
        @($failed) | Should -Be @("営業\b.xlsx")
        [System.IO.File]::Exists((Join-Path (getBookDir "営業\a.xlsx") (toIndexFileName "S"))) | Should -Be $true
        $memory.Count | Should -Be 0
        $again = spillMemoryBooks $memory @()
        $again.Count | Should -Be 0
        Should -Invoke writeIndexerLog -Times 1 -Exactly -ParameterFilter { $color -eq "Yellow" -and $text -like "*取り込んだ本文を置き場に書き出せませんでした*営業\b.xlsx*" }
    }

    It "writeIngestTsv は、作業フォルダの書き方（. や .. ・末尾の区切り・\\?\）が違っても集める。collectIngestBook は、場所を書いたのに 1 つも集まっていなければ失敗にする" {
        $script:ingestTsvSink = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
        ${tmpDir} = "$root\x\..\tmp\"
        writeIngestTsv ((toLongPath "$root\tmp") + "\a.tsv") "a`r`n"
        writeIngestTsv "$root\.\tmp\b.tsv" "b`r`n"
        @($script:ingestTsvSink.Keys | Sort-Object) | Should -Be @("a.tsv", "b.tsv")
        @([System.IO.Directory]::GetFiles("$root\tmp")).Count | Should -Be 0
        $script:ingestTsvSink.Clear()
        { collectIngestBook "営業\a.xlsx" @{ TsvCount = 2; Timing = @{} } } | Should -Throw "取り込んだ本文を集められませんでした*"
        $empty = @{ TsvCount = 0; Timing = @{} }
        collectIngestBook "営業\a.xlsx" $empty
        @($empty.Book.Places).Count | Should -Be 0
    }

    It "上限を超えて置き場に書き出したフォルダに、残りの本文がメモリで来たら、置き場の TSV とメモリの本文を一緒にまとめる" {
        $journal = [pscustomobject]@{ Lines = (New-Object System.Collections.Generic.List[string]) }
        $journal | Add-Member -MemberType ScriptMethod -Name AddRecord -Value { param ($line) $this.Lines.Add($line) }
        Mock savePendingRemovals {}
        $script:pendingMemoryMaxBytes = 10
        try {
            $pending = [PendingPublish]::new()
            $pending.AddPending([System.IO.Path]::GetDirectoryName((getBookDir "営業\a.xlsx")))
            addIngestedBook $pending @{ RelPath = "営業\a.xlsx"; Book = @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = "置き場の単価`r`n"; File = (toIndexFileName "S") }) } }
            $pending.MemoryBytes | Should -Be 0
            [System.IO.Directory]::Exists((getBookDir "営業\a.xlsx")) | Should -Be $true
            $script:pendingMemoryMaxBytes = 1MB
            addIngestedBook $pending @{ RelPath = "営業\b.xlsx"; Book = @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "メモリの単価`r`n"; File = (toIndexFileName "S") }) } }
            $pending.MemoryBytes | Should -BeGreaterThan 0
            publishFlushable $pending $journal -All
        } finally {
            $script:pendingMemoryMaxBytes = 128MB
        }
        $text = readContentIndexText "$($workspace.IndexDir)\営業\$(getContentIndexFileName "xlsx" 1)"
        $text | Should -Match "置き場の単価"
        $text | Should -Match "メモリの単価"
        [System.IO.Directory]::Exists((getBookDir "営業\a.xlsx")) | Should -Be $false
        @($journal.Lines) | Should -Be @("出`t営業")
    }

    It "publishFlushable は、フォルダを書き終えた直後に「出」を足す（次のフォルダを書くときには、前のフォルダの「出」がある）" {
        $journal = [pscustomobject]@{ Lines = (New-Object System.Collections.Generic.List[string]) }
        $journal | Add-Member -MemberType ScriptMethod -Name AddRecord -Value { param ($line) $this.Lines.Add($line) }
        Mock savePendingRemovals {}
        $script:journalForMock = $journal
        $script:linesAtUpdate = New-Object System.Collections.Generic.List[string]
        Mock updateFolderContentIndex { $script:linesAtUpdate.Add((@($script:journalForMock.Lines) -join "|")); return @{ Native = ""; Requeued = @(); Dropped = @() } }
        $pending = [PendingPublish]::new()
        $pending.AddBook("営業\a.xlsx", @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = "a`r`n"; File = (toIndexFileName "S") }) })
        $pending.AddBook("総務\b.xlsx", @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = (toIndexFileName "S") }) })
        publishFlushable $pending $journal -All
        @($journal.Lines | Sort-Object) | Should -Be @("出`t営業", "出`t総務")
        $script:linesAtUpdate.Count | Should -Be 2
        $script:linesAtUpdate[0] | Should -Be ""
        $script:linesAtUpdate[1] | Should -Be $journal.Lines[0]
    }

    It "publishFlushable は、まとめの途中で例外になったら、書き終えたフォルダは「出」を足して本文を書き出さず、残りのフォルダの本文を置き場の TSV に書き出して Failed に足す" {
        $journal = [pscustomobject]@{ Lines = (New-Object System.Collections.Generic.List[string]) }
        $journal | Add-Member -MemberType ScriptMethod -Name AddRecord -Value { param ($line) $this.Lines.Add($line) }
        Mock savePendingRemovals {}
        $script:firstFolder = [System.IO.Path]::GetDirectoryName((getBookDir "営業\a.xlsx"))
        Mock publishIndexFolders { & $onPublished $script:firstFolder; throw "壊れた" }
        $pending = [PendingPublish]::new()
        $pending.AddBook("営業\a.xlsx", @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = "a`r`n"; File = (toIndexFileName "S") }) })
        $pending.AddBook("総務\b.xlsx", @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = (toIndexFileName "S") }) })
        $failed = New-Object System.Collections.Generic.List[string]
        publishFlushable $pending $journal -All -Failed $failed
        @($journal.Lines) | Should -Be @("出`t営業")
        @($failed) | Should -Be @("総務")
        [System.IO.Directory]::Exists((getBookDir "営業\a.xlsx")) | Should -Be $false
        [System.IO.File]::ReadAllText((Join-Path (getBookDir "総務\b.xlsx") (toIndexFileName "S"))) | Should -BeExactly "b`r`n"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -ParameterFilter { $color -eq "Yellow" -and $text -like "*インデックスをまとめられませんでした*" }
    }

    It "置き場に書き出せなかった元のファイルは取り込み直しにし、終わりの取り込み一覧で未取り込みに戻す。そのフォルダは書き出せても「出」を足さない" {
        $journal = [pscustomobject]@{ Lines = (New-Object System.Collections.Generic.List[string]) }
        $journal | Add-Member -MemberType ScriptMethod -Name AddRecord -Value { param ($line) $this.Lines.Add($line) }
        Mock savePendingRemovals {}
        Mock publishTsv { throw "書けない" }
        $pending = [PendingPublish]::new()
        $pending.AddBook("営業\a.xlsx", @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = ("a" * 100) + "`r`n"; File = (toIndexFileName "S") }) })
        limitPendingMemory $pending 10
        @($pending.Requeued) | Should -Be @("営業\a.xlsx")
        $pending.SpillFailed.Contains([System.IO.Path]::GetDirectoryName((getBookDir "営業\a.xlsx"))) | Should -Be $true
        $pending.AddBook("営業\b.xlsx", @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = (toIndexFileName "S") }) })
        $failed = New-Object System.Collections.Generic.List[string]
        publishFlushable $pending $journal -All -Failed $failed
        # 本文インデックスは書けた（Failed に入らない）が、「出」は足さない
        [System.IO.File]::Exists("$($workspace.IndexDir)\営業\$(getContentIndexFileName "xlsx" 1)") | Should -Be $true
        @($journal.Lines).Count | Should -Be 0
        $failed.Count | Should -Be 0
        $ledger = [pscustomobject]@{ DroppedRows = (New-Object 'System.Collections.Generic.HashSet[string]') }
        $rows = @((newStatusRow "営業\a.xlsx" "2024/01/01 00:00:00" "100" ${stateDone} "1" "2024/01/01 00:00:00" "" "1"), (newStatusRow "営業\b.xlsx" "2024/01/01 00:00:00" "100" ${stateDone} "1" "2024/01/01 00:00:00" "" "1"))
        $selected = selectFinishStatusRows $rows $ledger $pending
        $selected[0].状態 | Should -Be ${stateNew}
        $selected[1].状態 | Should -Be ${stateDone}
    }

    It "publishFlushable は、持っている本文をまとめに渡し、書き出せなかったフォルダの本文だけを置き場の TSV に書き出す" {
        $journal = [pscustomobject]@{ Lines = (New-Object System.Collections.Generic.List[string]) }
        $journal | Add-Member -MemberType ScriptMethod -Name AddRecord -Value { param ($line) $this.Lines.Add($line) }
        $pending = [PendingPublish]::new()
        $pending.AddBook("営業\a.xlsx", @{ Name = "a.xlsx"; Places = @(@{ Place = "S"; Text = "a`r`n"; File = (toIndexFileName "S") }) })
        $pending.AddBook("総務\b.xlsx", @{ Name = "b.xlsx"; Places = @(@{ Place = "S"; Text = "b`r`n"; File = (toIndexFileName "S") }) })
        $script:seenMemory = $null
        Mock savePendingRemovals {}
        Mock publishIndexFolders {
            $script:seenMemory = @{}
            foreach ($key in $memory.Keys) { $script:seenMemory[$key] = @($memory[$key] | ForEach-Object { $_.Name }) }
            return @{ Count = 1; Skipped = @(); Published = @($pending.Keys | Where-Object { $_ -like "*\営業" }); Requeued = @() }
        }
        publishFlushable $pending $journal -All
        $script:seenMemory.Count | Should -Be 2
        @($journal.Lines) | Should -Be @("出`t営業")
        [System.IO.Directory]::Exists((getBookDir "営業\a.xlsx")) | Should -Be $false
        [System.IO.File]::ReadAllText((Join-Path (getBookDir "総務\b.xlsx") (toIndexFileName "S"))) | Should -BeExactly "b`r`n"
        $pending.MemoryBytes | Should -Be 0
    }
}

Describe "applyRemovedPaths" -Tag Io {
    It "無くなったファイルのインデックスのフォルダを消し、外す予定を `$pending に足す" {
        ${indexDir} = Join-Path $TestDrive "index_apply"
        $workspace = newTestWorkspace @{ IndexDir = ${indexDir} }
        $bookDir = getBookDir "src\無い.docx"
        [System.IO.Directory]::CreateDirectory($bookDir) | Out-Null
        $pending = New-Object PendingPublish

        applyRemovedPaths @("src\無い.docx") $pending

        Test-Path -LiteralPath $bookDir | Should -BeFalse
        $names = @($pending.Unpublished.Values | ForEach-Object { $_ } | ForEach-Object { $_ })
        $names | Should -Be @("無い.docx")
    }

    It "空でも何もしない" {
        $pending = New-Object PendingPublish
        { applyRemovedPaths @() $pending } | Should -Not -Throw
        $pending.Unpublished.Count | Should -Be 0
    }
}

Describe "restorePendingRemovals" -Tag Io {
    It "名前がソフトハイフンだけ違うフォルダの外し待ちを、別のフォルダのまま戻す" {
        ${indexDir} = Join-Path $TestDrive "index_restore"
        $shy = [string][char]0xAD
        $workspace = newTestWorkspace @{ IndexDir = ${indexDir}; PendingRemoveFile = (Join-Path $TestDrive "restore\pending_remove.tsv") }
        foreach ($folder in @("ab", "a${shy}b")) {
            [System.IO.Directory]::CreateDirectory((Join-Path ${indexDir} $folder)) | Out-Null
        }
        writePendingRemovals @(@{ Folder = "ab"; Name = "1.xlsx" }, @{ Folder = "a${shy}b"; Name = "2.xlsx" })
        $pending = New-Object PendingPublish

        restorePendingRemovals $pending

        $pending.Unpublished.Count | Should -Be 2
        # 鍵は序数の比べの表なので、フォルダごとに戻した名前を文字コードで確かめる
        convertToCharCodes @($pending.Unpublished[(Join-Path ${indexDir} "ab")]) | Should -Be (convertToCharCodes @("1.xlsx"))
        convertToCharCodes @($pending.Unpublished[(Join-Path ${indexDir} "a${shy}b")]) | Should -Be (convertToCharCodes @("2.xlsx"))
    }
}

Describe "recordIngestedSettings" -Tag Unit {
    BeforeAll {
        function newRecordPlanner {
            # 名前を割り当てた Folders と、取り込む行（区分 = 取り込む）を持つ IngestPlanner（Crawl は通さない）
            param ($folders, $plan)
            $planner = [IngestPlanner]::new(@{
                Unchecked = ${planKindUnchecked}; Missing = ${planKindMissing}; Dropped = ${planKindDropped}; StateFailed = ${stateFailed}
            })
            $planner.Folders = @($folders)
            foreach ($row in $plan) { $planner.Plan.Add($row) }
            return $planner
        }

        function newFakeCatalog {
            $catalog = [pscustomobject]@{ Written = $null; Fail = $false }
            Add-Member -InputObject $catalog -MemberType ScriptMethod -Name StoreIngestedSubfolders -Value {
                param ($values)
                if ($this.Fail) { throw "書けません" }
                $this.Written = $values
            }
            Add-Member -InputObject $catalog -MemberType ScriptMethod -Name StoreIngestedTextExcludes -Value { param ($values) }
            Add-Member -InputObject $catalog -MemberType ScriptMethod -Name StoreTextExtCounts -Value { param ($name, $counts, $time) }
            return $catalog
        }
    }

    It "取り込んだフォルダ（区分が取り込む）が使った subfolders を、パスを鍵にして書く。チェックなし・フォルダなしの行は書かない" {
        $planner = newRecordPlanner @(
            [pscustomobject]@{ Name = "売上"; Path = "C:\data\売上"; Enabled = $true; Subfolders = $false },
            [pscustomobject]@{ Name = "経理"; Path = "C:\data\経理"; Enabled = $true; Subfolders = $true },
            [pscustomobject]@{ Name = "総務"; Path = "C:\data\総務"; Enabled = $false; Subfolders = $false },
            [pscustomobject]@{ Name = "企画"; Path = "C:\data\企画"; Enabled = $true; Subfolders = $false }
        ) @(
            (newIngestPlanRow "売上" "C:\data\売上" ${planKindIngest}),
            (newIngestPlanRow "経理" "C:\data\経理" ${planKindIngest}),
            (newIngestPlanRow "総務" "C:\data\総務" ${planKindUnchecked}),
            (newIngestPlanRow "企画" "C:\data\企画" ${planKindMissing})
        )
        $catalog = newFakeCatalog

        recordIngestedSettings $planner $catalog

        $catalog.Written.Count | Should -Be 2
        $catalog.Written["C:\data\売上"] | Should -BeFalse
        $catalog.Written["C:\data\経理"] | Should -BeTrue
    }

    It "選んだものだけの回は、選ばなかったフォルダ（Plan に取り込む行が無い）を書かない" {
        $planner = newRecordPlanner @(
            [pscustomobject]@{ Name = "売上"; Path = "C:\data\売上"; Enabled = $true; Subfolders = $false },
            [pscustomobject]@{ Name = "経理"; Path = "C:\data\経理"; Enabled = $true; Subfolders = $false }
        ) @((newIngestPlanRow "売上" "C:\data\売上" ${planKindIngest}))
        $catalog = newFakeCatalog

        recordIngestedSettings $planner $catalog

        @($catalog.Written.Keys) | Should -Be @("C:\data\売上")
    }

    It "名前・パスがソフトハイフンだけ違うフォルダは、選んだ名前のフォルダだけを、別のパスとして書く" {
        $shy = [string][char]0xAD
        $planner = newRecordPlanner @(
            [pscustomobject]@{ Name = "ab"; Path = "C:\data\ab"; Enabled = $true; Subfolders = $false },
            [pscustomobject]@{ Name = "a${shy}b"; Path = "C:\data\a${shy}b"; Enabled = $true; Subfolders = $true },
            [pscustomobject]@{ Name = "cd"; Path = "C:\data\cd"; Enabled = $true; Subfolders = $true }
        ) @((newIngestPlanRow "ab" "C:\data\ab" ${planKindIngest}), (newIngestPlanRow "a${shy}b" "C:\data\a${shy}b" ${planKindIngest}), (newIngestPlanRow "c${shy}d" "C:\data\cd" ${planKindIngest}))
        $catalog = newFakeCatalog

        recordIngestedSettings $planner $catalog

        $catalog.Written.Count | Should -Be 2
        $catalog.Written["C:\data\ab"] | Should -BeFalse
        $catalog.Written["C:\data\a${shy}b"] | Should -BeTrue
    }

    It "書く対象が無ければ、設定を書かない" {
        $planner = newRecordPlanner @([pscustomobject]@{ Name = "売上"; Path = "C:\data\売上"; Enabled = $false; Subfolders = $true }) @((newIngestPlanRow "売上" "C:\data\売上" ${planKindUnchecked}))
        $catalog = newFakeCatalog

        recordIngestedSettings $planner $catalog

        $catalog.Written | Should -BeNullOrEmpty
    }

    It "書けなくても例外にせず、ログに黄色で残す" {
        Mock writeIndexerLog {}
        $planner = newRecordPlanner @([pscustomobject]@{ Name = "売上"; Path = "C:\data\売上"; Enabled = $true; Subfolders = $false }) @((newIngestPlanRow "売上" "C:\data\売上" ${planKindIngest}))
        $catalog = newFakeCatalog
        $catalog.Fail = $true

        { recordIngestedSettings $planner $catalog } | Should -Not -Throw

        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { $text -like "*前回取り込んだときのサブフォルダの設定を保存できませんでした*" -and $color -eq "Yellow" }
    }
}

Describe "recordIngestedTextExtensions" -Tag Unit {
    BeforeAll {
        function newExtPlanner {
            param ($folders, $plan, $excludes, $counts)
            $planner = [IngestPlanner]::new(@{
                Unchecked = ${planKindUnchecked}; Missing = ${planKindMissing}; Dropped = ${planKindDropped}; StateFailed = ${stateFailed}
            })
            $planner.Folders = @($folders)
            foreach ($row in $plan) { $planner.Plan.Add($row) }
            $planner.TextExcludes = $excludes
            foreach ($name in @($counts.Keys)) { $planner.TextCountsByIndex[$name] = $counts[$name] }
            return $planner
        }

        function newExtCatalog {
            $catalog = [pscustomobject]@{ WrittenExcludes = $null; WrittenCounts = @(); Fail = $false }
            Add-Member -InputObject $catalog -MemberType ScriptMethod -Name StoreIngestedTextExcludes -Value { param ($values) if ($this.Fail) { throw "書けません" }; $this.WrittenExcludes = $values }
            Add-Member -InputObject $catalog -MemberType ScriptMethod -Name StoreTextExtCounts -Value { param ($name, $counts, $time) $this.WrittenCounts += @(@{ Name = $name; Counts = $counts; Time = $time }) }
            return $catalog
        }
    }

    It "取り込んだインデックスの件数の控えを書き、名前の有効なフォルダをすべて回した名前だけ、使った取り込まない拡張子を書く" {
        $planner = newExtPlanner @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true },
            [pscustomobject]@{ Name = "営業"; Path = "C:\b"; Enabled = $true },
            [pscustomobject]@{ Name = "経理"; Path = "C:\c"; Enabled = $true }
        ) @(
            (newIngestPlanRow "営業" "C:\a" ${planKindIngest}),
            (newIngestPlanRow "経理" "C:\c" ${planKindIngest})
        ) @{ "営業" = @(".log"); "経理" = @() } @{ "営業" = @{ ".txt" = 3 }; "経理" = @{ ".md" = 1 } }
        $catalog = newExtCatalog

        recordIngestedTextExtensions $planner $catalog

        @($catalog.WrittenCounts | ForEach-Object { $_.Name } | Sort-Object) | Should -Be @("営業", "経理")
        $catalog.WrittenCounts[0].Time | Should -Match '^\d{4}/\d{2}/\d{2} '
        # 営業は C:\b を回していないので書かない。経理は全部回したので（空の一覧として）書く
        @($catalog.WrittenExcludes.Keys) | Should -Be @("経理")
        @($catalog.WrittenExcludes["経理"]).Count | Should -Be 0
    }

    It "全部回した名前の取り込まない拡張子を、そのまま書く" {
        $planner = newExtPlanner @([pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }) @((newIngestPlanRow "営業" "C:\a" ${planKindIngest})) @{ "営業" = @(".log", ".md") } @{}
        $catalog = newExtCatalog

        recordIngestedTextExtensions $planner $catalog

        ($catalog.WrittenExcludes["営業"] -join ",") | Should -Be ".log,.md"
    }

    It "名前がソフトハイフンだけ違うインデックスは、別の名前として件数の控えと取り込まない拡張子を書く" {
        $shyName = "a$([char]0xAD)b"
        $excludes = newNameTable
        $excludes["ab"] = @(".log")
        $excludes[$shyName] = @(".md")
        $planner = newExtPlanner @(
            [pscustomobject]@{ Name = "ab"; Path = "C:\a"; Enabled = $true },
            [pscustomobject]@{ Name = $shyName; Path = "C:\b"; Enabled = $true }
        ) @(
            (newIngestPlanRow "ab" "C:\a" ${planKindIngest}),
            (newIngestPlanRow $shyName "C:\b" ${planKindIngest})
        ) $excludes @{}
        $catalog = newExtCatalog

        recordIngestedTextExtensions $planner $catalog

        $catalog.WrittenCounts.Count | Should -Be 2
        $catalog.WrittenExcludes.Count | Should -Be 2
        ($catalog.WrittenExcludes["ab"] -join ",") | Should -Be ".log"
        ($catalog.WrittenExcludes[$shyName] -join ",") | Should -Be ".md"
    }

    It "取り込んでいない行（チェックなし・フォルダなし）は書かない" {
        $planner = newExtPlanner @([pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $false }) @((newIngestPlanRow "営業" "C:\a" ${planKindUnchecked})) @{} @{}
        $catalog = newExtCatalog

        recordIngestedTextExtensions $planner $catalog

        $catalog.WrittenCounts.Count | Should -Be 0
        $catalog.WrittenExcludes | Should -BeNullOrEmpty
    }

    It "書けなくても例外にせず、ログに黄色で残す" {
        Mock writeIndexerLog {}
        $planner = newExtPlanner @([pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }) @((newIngestPlanRow "営業" "C:\a" ${planKindIngest})) @{ "営業" = @(".log") } @{}
        $catalog = newExtCatalog
        $catalog.Fail = $true

        { recordIngestedTextExtensions $planner $catalog } | Should -Not -Throw

        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { $text -like "*前回取り込んだときの拡張子の設定・拡張子ごとの件数を保存できませんでした*" -and $color -eq "Yellow" }
    }
}

Describe "取り込みの結果の時間の足し合わせ（ワーカーが同じクラスを読み込んでいるとき）" -Tag Io {
    It "ワーカーのランスペースが同じクラスを読み込んで待っている間も、司令の足し合わせは待たない" {
        # PowerShell 5.1 のクラスの静的メソッドは、同じクラスを最後に読み込んだランスペースのセッション状態で動き、
        # そのランスペースが .NET の呼び出し（列の待ちなど）の中にいる間は、1 回約 250〜285 ms 待つ。
        # 司令が結果ごとに呼ぶ足し合わせが、取り込みのワーカー（同じ部品を読み込み、列を待っている）に引きずられないこと
        $timingFile = "${scriptsDir}\tebunko\indexer\ingest_timing.ps1"
        $queue = New-Object 'System.Collections.Concurrent.BlockingCollection[object]'
        $loaded = New-Object System.Threading.ManualResetEventSlim($false)
        $runspace = [runspacefactory]::CreateRunspace()
        $runspace.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $runspace
        [void]$ps.AddScript('param($path, $queue, $loaded) . $path; $loaded.Set(); $item = $null; [void]$queue.TryTake([ref]$item, 30000)').AddArgument($timingFile).AddArgument($queue).AddArgument($loaded)
        $handle = $ps.BeginInvoke()
        try {
            $loaded.Wait(30000) | Should -BeTrue
            $script:ingestTiming = [IngestTiming]::new()
            $result = @{ RelPath = "a\b.docx"; Ok = $true; Timing = @{ CopyMs = 1.0; ExtractMs = 2.0; PublishMs = 3.0 } }
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            for ($i = 0; $i -lt 5; $i++) {
                addIngestResultTiming $result
                addPostponedTiming "c\d.xlsx"
            }
            $watch.Stop()

            $watch.ElapsedMilliseconds | Should -BeLessThan 1000
            $kinds = $script:ingestTiming.ToHashtable().Kinds
            $kinds[".docx"].Ok | Should -Be 5
            $kinds[".xlsx"].Postponed | Should -Be 5
        } finally {
            $script:ingestTiming = $null
            try {
                $queue.Add(1)
                # 片づけの失敗で、テストの元の失敗を隠さない
                try { [void]$ps.EndInvoke($handle) } catch { Write-Verbose "ワーカーの片づけで失敗しました: $($_.Exception.Message)" }
            } finally {
                $ps.Dispose()
                $runspace.Dispose()
                $queue.Dispose()
                $loaded.Dispose()
            }
        }
    }
}
