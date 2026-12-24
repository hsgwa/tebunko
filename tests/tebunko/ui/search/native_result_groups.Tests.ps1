# ヒットを見出しに分ける C# の部品（scripts\native\ResultGroups.cs。T7 結果の表の見出し分け）のテスト
# （docs/design/structure/native.md「結果の表の見出し分け（T7）」）。
#   ・同じヒットの列を、C# の部品と PowerShell の道（pumpSearch の繰り返し）に流し、見出しの中身と並び・ヒットの数・表の項目が同じになる
#   ・C# の見出しの型が、PowerShell の class FileGroup と同じ項目とメソッドを持ち、変更を知らせる
# C# の部品を読み込めた run（scripts\native\ に DLL を置いた run。CI の「DLL あり」）だけ流す。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\types.ps1"
    . "${scriptsDir}\tebunko\ui\search\result_types.ps1"
    . "${scriptsDir}\tebunko\ui\search\search_bar_view.ps1"
    . "${scriptsDir}\tebunko\ui\search\result_list_view.ps1"

    # 画面の偽物（result_list.ps1 が読み込むときに触る分だけ）
    function newFakeButton {
        $button = [pscustomobject]@{}
        $button | Add-Member ScriptMethod Add_Click { param ($block) }
        return $button
    }
    $grid = [pscustomobject]@{ ItemsSource = $null; SelectedItem = $null; SelectedItems = @(); Columns = New-Object 'System.Collections.Generic.List[object]' }
    foreach ($name in @("Add_LoadingRow", "Add_Sorting", "ScrollIntoView")) { $grid | Add-Member ScriptMethod $name { param ($value) } }
    $grid | Add-Member ScriptMethod AddHandler { param ($event, $handler, $handledToo) }
    $ui = [pscustomobject]@{ ResultGrid = $grid; ExpandAllButton = newFakeButton; CollapseAllButton = newFakeButton }
    function safeQuiet { param ([scriptblock]$block) & $block }
    function safe { param ([scriptblock]$block) & $block }
    function updateResultPaneHeight { param ([int]$itemCount = 0) }
    . "$PSScriptRoot\..\..\..\helpers\ui_work.ps1"
    . "${scriptsDir}\tebunko\ui\result_list.ps1"

    # 取り込みの 1 回は、関数だけを取り出す（search_session.ps1 は画面を作る処理を含む）
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$null, [ref]$null)
    foreach ($name in @("pumpSearch", "addFileNameRun")) {
        $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }.GetNewClosure(), $true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }
    function afterPumpSearch { param ($s) flushResults }
    function postSearchPump { param ($s) }

    [void](getNativeCore)
    $core = getNativeCore

    function newTestHits {
        # 照合の部品が返す形（Hit）のヒットを、lines の行ごとに作る（行番号は 1 から）
        param ([string]$book, $location, [string[]]$lines, $relDir = "営業", [string]$relPath = "営業\content_index.xlsx.001.tsv", $root = "C:\索引")
        $number = 0
        foreach ($line in $lines) {
            $number++
            $hit = $core.Hit::new()
            $hit.Root = $root; $hit.RelPath = $relPath; $hit.RelDir = $relDir; $hit.FileName = $book; $hit.Book = $book; $hit.Location = $location
            $hit.LineNumber = $number; $hit.Line = $line
            $hit
        }
    }

    function newTestSingle {
        param ([string]$book, [string]$location, [int]$lineNumber, [hashtable]$more = @{})
        $hit = [pscustomobject]@{
            Root = "C:\索引"; RelDir = "営業"; RelPath = $(if ($lineNumber) { "営業\content_index.xlsx.001.tsv" } else { "" }); FileName = $book
            Book = $book; Location = $location; LineNumber = $lineNumber; Line = "$book $lineNumber"
        }
        foreach ($name in $more.Keys) { $hit | Add-Member $name $more[$name] }
        return $hit
    }

    function runPump {
        # ヒットの列 items（scriptblock。道ごとに作り直す）を、片方の道で最後まで取り込む。見出しと表の中身を文字列の並びで返す
        param ([scriptblock]$items, [bool]$native, [bool]$expand)
        setNativeCoreEnabled $native
        clearResults "見積" ([regex]"見積")
        if ($expand) { $script:expandNew = $true; $script:expandRowLimit = 3 }
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        foreach ($item in @(& $items)) { $queue.Enqueue($item) }
        $script:search = @{ Shared = @{ Queue = $queue } }
        $rounds = 0
        while (!$queue.IsEmpty -and $rounds -lt 1000) { pumpSearch; $rounds++ }
        $queue.IsEmpty | Should -Be $true
        $dump = New-Object System.Collections.Generic.List[string]
        $dump.Add("ヒット $($script:hitCount)・ファイル名 $($script:fileNameHitCount)・見出し $($script:fileGroups.Count)")
        foreach ($group in $script:groupList) {
            [object]::ReferenceEquals($script:fileGroups[$group.FullPath], $group) | Should -Be $true
            foreach ($name in $groupProperties) { $dump.Add("$name=$($group.$name)") }
            $dump.Add("場所=" + ($group.GetLocations() -join "/"))
            $dump.Add("始まり=" + ($group.RunStarts -join ","))
            foreach ($run in $group.Runs) { $dump.Add("まとまり=$($run.RelPath)|$($run.Location)|$($run.LineNumbers -join ',')|$($run.Lines -join ',')|$($run.FolderMatch)|$($run.IngestError)") }
        }
        foreach ($item in $script:resultItems) { $dump.Add($(if ($item.IsFileHeader) { "見出し $($item.Book)" } elseif ($item.IsMoreRow) { "続き $($item.Text)" } else { "行 $($item.Book) $($item.LineNumber) $($item.PlaceText)" })) }
        return , $dump.ToArray()
    }

    $groupProperties = @("Order", "Book", "RelDir", "FullPath", "BookDisplay", "RelDirDisplay", "FullPathDisplay", "AppKind", "LocationText", "LocationPrefix", "IsExpanded",
        "ShownCount", "IngestFailed", "HitCount", "InView", "DisplayedCount", "RowLimit", "IsFileHeader", "IsMoreRow", "MoreInView")
}

AfterAll {
    setNativeCoreEnabled $true
}

Describe "ヒットを見出しに分ける（C# の部品と PowerShell の道が同じ）" -Tag Unit -Skip:(!$dllPlaced) {
    BeforeEach {
        # 時間で区切らず、列が空になるまで 1 回で取り出す（区切りは下のテストで確かめる）
        ${searchPumpMilliseconds} = 60000
    }

    It "<name>（開いておく: <expand>）" -TestCases @(
        foreach ($expand in @($false, $true)) {
            @{ expand = $expand; name = "ファイル 1 つに 1 か所"; items = { newTestHits "見積.xlsx" "4月" @("a", "b") } }
            @{ expand = $expand; name = "場所が複数・同じ場所がもう一度・図形とコメント"; items = {
                    newTestHits "見積.xlsx" "4月" @("a"); newTestHits "見積.xlsx" "5月" @("b", "c", "d", "e"); newTestHits "見積.xlsx" "4月" @("f")
                    newTestHits "見積.xlsx" "4月[図形]" @("A1`tg"); newTestHits "見積.xlsx" "6月" @("h") } }
            @{ expand = $expand; name = "種類の違うファイル・拡張子なし・種類の分からない拡張子"; items = {
                    foreach ($book in @("a.xlsx", "b.docx", "c.pptx", "d.pdf", "e.txt", "f.CSV", "g", "h.unknown", "i.XLSX")) { newTestHits $book "ページ003" @("x") } } }
            @{ expand = $expand; name = "大文字と小文字だけ違うファイルは 1 つ、ソフトハイフンだけ違うファイル・場所は別"; items = {
                    $soft = [string][char]0xAD
                    newTestHits "ab.xlsx" "S" @("a"); newTestHits "AB.xlsx" "S" @("b"); newTestHits "a${soft}b.xlsx" "S" @("c"); newTestHits "a${soft}b.xlsx" "S${soft}" @("d") } }
            @{ expand = $expand; name = "制御文字・向きを変える文字の入った名前・フォルダ・場所"; items = {
                    $rlo = [string][char]0x202E
                    newTestHits "見積${rlo}slx.xlsx" "4月${rlo}" @("a") "営業${rlo}"; newTestHits "見積${rlo}slx.xlsx" "5月{0}`t" @("b") "営業${rlo}" } }
            @{ expand = $expand; name = "場所・フォルダが空、根が無い"; items = { newTestHits "a.txt" "" @("a", "b") ""; newTestHits "b.txt" "" @("b") "" "x" $null; newTestHits "b.txt" "本文" @("c") "" "x" $null } }
            @{ expand = $expand; name = "同じファイルの塊が分かれている"; items = { newTestHits "a.csv" "本文" @("a") "営業" "x.001.tsv"; newTestHits "a.csv" "本文" @("b") "営業" "x.002.tsv" } }
            @{ expand = $expand; name = "ファイル名のヒット・1 件ずつの形・まとまりが混ざる"; items = {
                    newTestHits "前.xlsx" "S" @("a")
                    newTestSingle "見積.xlsx" "" 0 @{ FolderMatch = $true; IngestFailed = $true; IngestError = "開けません" }
                    newTestSingle "見積.xlsx" "S" 3; newTestSingle "見積.xlsx" "S" 4; newTestHits "見積.xlsx" "S" @("b", "c"); newTestHits "後.xlsx" "S" @("d") } }
            @{ expand = $expand; name = "1 回に頼む数を超えるヒット"; items = { foreach ($i in 1..230) { newTestHits "見積$i.xlsx" "S$($i % 7)" @("a") "営業\$($i % 3)" } } }
        }
    ) {
        param ($name, $items, $expand)
        $expected = runPump $items $false $expand
        @($script:groupList | Where-Object { $_ -isnot [FileGroup] }).Count | Should -Be 0
        $actual = runPump $items $true $expand
        $script:resultGrouping | Should -Not -BeNullOrEmpty
        @($script:groupList | Where-Object { $_ -is [FileGroup] }).Count | Should -Be 0 -Because "C# の見出しの型で作る"
        convertToCharCodes $actual | Should -Be (convertToCharCodes $expected)
    }

    It "検索が列に入れるヒットを、C# の部品が全部受け持つ（製品の検索の結果を流す）" {
        $index = "TestDrive:\index"
        [void](New-Item -ItemType Directory -Path "$index\営業\a", "$index\営業\b" -Force)
        $index = (Get-Item -LiteralPath $index).FullName
        foreach ($folder in @("a", "b")) {
            writeContentIndexFile "$index\営業\$folder\content_index.xlsx.001.tsv" (convertToContentIndexText @(
                    @{ Name = "見積$folder.xlsx"; Kind = "Excel"; Places = @(@{ Place = "4月"; Text = "見積`t1`n別の行`n見積`t2`n" }, @{ Place = "5月"; Text = "見積`t3`n" }) }))
        }
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        $files = (getContentIndexFiles @("$index\営業")).ContentIndexFiles
        # 司令（search_run.ps1）と同じく、進みの知らせで届いた順に列へ入れる
        [void](searchContentIndex "見積" $files $true 1000 -onProgress { param ($done, $total, $newHits, $hitTotal) foreach ($hit in $newHits) { $queue.Enqueue($hit) } })
        $queue.Count | Should -Be 6

        clearResults "見積" ([regex]"見積")
        groupQueuedHits $queue ([System.Diagnostics.Stopwatch]::StartNew()) 60000 | Should -Be $true
        $queue.Count | Should -Be 0
        $script:hitCount | Should -Be 6
        ($script:groupList | ForEach-Object { "$($_.Book) $($_.HitCount) $($_.LocationText)" } | Sort-Object) -join "|" | Should -Be "見積a.xlsx 3 [シート]4月 ほか 1 か所|見積b.xlsx 3 [シート]4月 ほか 1 か所"
    }

    It "1 回の時間を使い切ったら、残りを列に置いて返す" {
        clearResults "見積" ([regex]"見積")
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        $queue.Enqueue((newTestHits "見積.xlsx" "S" @("a")))
        groupQueuedHits $queue ([System.Diagnostics.Stopwatch]::StartNew()) 0 | Should -Be $true
        $queue.Count | Should -Be 1
        $script:groupList.Count | Should -Be 0
    }

    It "場所の表記を求められないヒットは、例外を知らせて捨て、次の回は続きから進む（件数は見出しと合う）" {
        clearResults "見積" ([regex]"見積")
        Mock getPlace { throw "求められません" } -ParameterFilter { $location -eq "壊れ" }
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        foreach ($hit in @(newTestHits "見積.xlsx" "S" @("a", "b")) + @(newTestHits "見積.xlsx" "壊れ" @("c")) + @(newTestHits "後.xlsx" "S" @("d"))) { $queue.Enqueue($hit) }
        { groupQueuedHits $queue ([System.Diagnostics.Stopwatch]::StartNew()) 60000 } | Should -Throw "*求められません*"
        $script:hitCount | Should -Be 2
        groupQueuedHits $queue ([System.Diagnostics.Stopwatch]::StartNew()) 60000 | Should -Be $true
        $script:hitCount | Should -Be 3
        ($script:groupList | ForEach-Object { "$($_.Book) $($_.HitCount)" }) -join "|" | Should -Be "見積.xlsx 2|後.xlsx 1"
    }

    It "部品を使うかがまだ決まっていなければ、画面のスレッドでは決めずに PowerShell の道で分ける" {
        $saved = $script:nativeCoreState
        try {
            $script:nativeCoreState = $null
            clearResults "見積" ([regex]"見積")
            $script:resultGrouping | Should -BeNullOrEmpty
            $script:nativeCoreState | Should -BeNullOrEmpty
        } finally {
            $script:nativeCoreState = $saved
        }
    }
}

Describe "C# の見出しの型" -Tag Unit -Skip:(!$dllPlaced) {
    BeforeAll {
        setNativeCoreEnabled $true
    }

    It "PowerShell の class FileGroup と同じ項目・メソッドを持つ" {
        # PowerShell のクラスの hidden の項目（handler・locations・labels）は、C# では非公開なので比べない
        $names = { param ($type) @($type.GetProperties() | Where-Object { @("handler", "locations", "labels") -cnotcontains $_.Name } | ForEach-Object { "$($_.Name) $($_.PropertyType)" }) + @($type.GetMethods() | Where-Object { !$_.IsSpecialName -and $_.Name -notmatch '^(add|remove)_' -and $_.DeclaringType -ne [object] } |
                ForEach-Object { "$($_.Name)($(@($_.GetParameters() | ForEach-Object { $_.ParameterType }) -join ','))" }) | Sort-Object -Unique }
        (& $names $core.FileGroup) -join "`n" | Should -Be ((& $names ([FileGroup])) -join "`n")
    }

    It "<name> は、値が変わったときだけ知らせる" -TestCases @(
        @{ name = "SetExpanded"; change = { param ($g) $g.SetExpanded($true); $g.SetExpanded($true) }; expected = "IsExpanded" }
        @{ name = "SetCount"; change = { param ($g) $g.SetCount(3); $g.SetCount(3) }; expected = "ShownCount" }
        @{ name = "SetLocationText"; change = { param ($g) $g.SetLocationText("場所", "前") }; expected = "LocationPrefix,LocationText" }
    ) {
        param ($name, $change, $expected)
        foreach ($group in @($core.FileGroup::new(), [FileGroup]::new())) {
            $raised = New-Object System.Collections.Generic.List[string]
            $group.add_PropertyChanged({ param ($s, $e) $raised.Add($e.PropertyName) }.GetNewClosure())
            & $change $group
            $raised -join "," | Should -Be $expected
        }
    }

    It "口の版が違えば例外にする" {
        $grouping = newNativeResultGrouping $core @{}
        $grouping.Request.Contract = -1
        { groupNativeHits $grouping (New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]') 1 $false 0 } | Should -Throw "*口の版が違います*"
    }
}
