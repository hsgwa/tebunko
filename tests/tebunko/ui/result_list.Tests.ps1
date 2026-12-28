# ［検索］の結果の表（tebunko\ui\result_list.ps1）のテスト。
# 画面の部品（$ui.ResultGrid など）は偽物にして、見出し・行の出し入れと状態の変化を確かめる。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\types.ps1"
    . "${scriptsDir}\tebunko\ui\search\result_types.ps1"
    . "${scriptsDir}\tebunko\ui\search\search_bar_view.ps1"
    . "${scriptsDir}\tebunko\ui\search\result_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\search\open_source_view.ps1"

    # ---- 画面の偽物 ----
    # 読み込み時に登録されるイベントの処理は $handlers に取っておき、テストから呼ぶ
    $handlers = @{}

    function newFakeButton([string]$name) {
        $button = [pscustomobject]@{ Name = $name }
        $button | Add-Member ScriptMethod Add_Click { param ($block) $handlers["$($this.Name).Click"] = $block }
        return $button
    }

    $grid = [pscustomobject]@{
        ItemsSource   = $null
        SelectedItem  = $null
        SelectedItems = @()
        Columns       = New-Object 'System.Collections.Generic.List[object]'
        Scrolled      = New-Object 'System.Collections.Generic.List[object]'
    }
    $grid | Add-Member ScriptMethod Add_LoadingRow { param ($block) $handlers["LoadingRow"] = $block }
    $grid | Add-Member ScriptMethod Add_Sorting { param ($block) $handlers["Sorting"] = $block }
    $grid | Add-Member ScriptMethod AddHandler { param ($event, $handler, $handledToo) $handlers["PreviewMouseUp"] = $handler }
    $grid | Add-Member ScriptMethod ScrollIntoView { param ($item) $this.Scrolled.Add($item) }

    $ui = [pscustomobject]@{
        ResultGrid        = $grid
        ExpandAllButton   = newFakeButton "ExpandAll"
        CollapseAllButton = newFakeButton "CollapseAll"
    }

    # イベント処理が使う画面の共通部品（shared\ui\shell.ps1）の代わり。例外はそのまま出す
    function safeQuiet { param ([scriptblock]$block) & $block }
    function safe {
        param ([scriptblock]$block)
        & $block
    }

    # 結果の表とプレビューの境目を決める処理（preview.ps1）の代わり。呼ばれたときの行数を控える
    $script:paneHeightCalls = @()
    function updateResultPaneHeight {
        param ([int]$itemCount = 0)
        $script:paneHeightCalls += $itemCount
    }

    # 画面のスレッドの分割（startUiWork ほか。絞り込みは仕事 resultTable で回す）。タイマーは偽物
    . "$PSScriptRoot\..\..\helpers\ui_work.ps1"

    . "${scriptsDir}\tebunko\ui\result_list.ps1"
    # 画面では、起動時の裏の仕事が決めた結果を受け取る。DLL を置いた run では、ここで決めておき、このファイルのテストを C# の見出しの型で流す
    [void](getNativeCore)

    # ---- テストの準備 ----

    function resetResults {
        $script:paneHeightCalls = @()
        $script:filterText = ""
        $ui.ResultGrid.SelectedItem = $null
        $ui.ResultGrid.SelectedItems = @()
        $ui.ResultGrid.Columns.Clear()
        $ui.ResultGrid.Scrolled.Clear()
        clearResults "見積" ([regex]"見積")
    }

    function newRun {
        # 場所ごとのまとまり（searchContentIndex の Runs の要素）を作る。行は lineNumbers / lines の組（既定は 1 行）
        param (
            [string]$relDir,
            [string]$book,
            [string]$location,
            [int[]]$lineNumbers,
            [string[]]$lines
        )

        $numbers = New-Object 'System.Collections.Generic.List[int]'
        $numbers.AddRange([int[]]$lineNumbers)
        $texts = New-Object 'System.Collections.Generic.List[string]'
        $texts.AddRange([string[]]$lines)
        return @{
            Root = "C:\tebunko\work\index"; RelPath = "$relDir\$book\$location.tsv"; RelDir = $relDir
            FileName = "$location.tsv"; Book = $book; Location = $location; LineNumbers = $numbers; Lines = $texts
        }
    }

    function addHit {
        # 検索のヒットを 1 件、元のファイルの見出しに足す（検索の処理と同じく、見出しが無ければ作る）
        param (
            [string]$book,
            [string]$location,
            [string]$line,
            [int]$lineNumber = 1,
            [string]$relDir = "営業部\2024"
        )

        $key = "C:\共有\$relDir\$book"
        $group = $null
        if (!$script:fileGroups.TryGetValue($key, [ref]$group)) {
            $group = newFileGroup $key $relDir $book
        }
        # 取り込み（pumpSearch）と同じく、直前のまとまりと同じ場所ならそこに足し、違えば新しいまとまりにする
        $last = $(if ($group.Runs.Count -gt 0) { $group.Runs[$group.Runs.Count - 1] } else { $null })
        if ($null -ne $last -and $last.Location -ceq $location) {
            $last.LineNumbers.Add($lineNumber)
            $last.Lines.Add($line)
        } else {
            $group.RunStarts.Add($group.HitCount)
            $group.Runs.Add((newRun $relDir $book $location $lineNumber $line))
        }
        $group.HitCount++
        [void]$group.AddLocation($location)
        addFileGroupLocation $group $book $location
        [void]$script:dirtyGroups.Add($group)
        $script:hitCount++
        return $group
    }

    function addHitRun {
        # 1 つのファイルの 1 つの場所に、行番号 1..count のヒットをまとめて足す（addHit を count 回呼ぶのと同じ形。速さのため 1 回で作る）
        param (
            [string]$book,
            [string]$location,
            [int]$count
        )

        $key = "C:\共有\営業部\2024\$book"
        $group = $null
        if (!$script:fileGroups.TryGetValue($key, [ref]$group)) {
            $group = newFileGroup $key "営業部\2024" $book
        }
        $numbers = [int[]](1..$count)
        $group.RunStarts.Add($group.HitCount)
        $group.Runs.Add((newRun "営業部\2024" $book $location $numbers ([string[]]@($numbers | ForEach-Object { "見積 $_" }))))
        $group.HitCount += $count
        [void]$group.AddLocation($location)
        addFileGroupLocation $group $book $location
        [void]$script:dirtyGroups.Add($group)
        $script:hitCount += $count
        return $group
    }

    function getItemNames {
        # 表に並んでいる項目を、見出しは「#ファイル名」、行は「ファイル名:行番号」で返す
        return @($script:resultItems | ForEach-Object {
            if ($_.IsFileHeader) { "#$($_.Book)" } else { "$($_.Book):$($_.LineNumber)" }
        })
    }

    function expandExportHits {
        # getExportHits の戻り値（ファイルごとの @{ Runs; Order }）を、書き出す司令のスレッドと同じく 1 件ずつの値にする（expandHitRuns）
        param ($parts)
        $hits = New-Object 'System.Collections.Generic.List[object]'
        foreach ($part in $parts) { $hits.AddRange([object[]](expandHitRuns $part.Runs $part.Order)) }
        return , $hits.ToArray()
    }

    function newSortColumn([string]$path) {
        $column = New-Object System.Windows.Controls.DataGridTextColumn
        $column.SortMemberPath = $path
        return $column
    }
}

Describe "clearResults" -Tag Unit {
    BeforeEach { resetResults }

    It "結果・並べ替えの印を空にし、強調に使う検索ワードを覚える" {
        [void](addHit "見積.xlsx" "4月" "`t見積")
        $column = newSortColumn "Book"
        $column.SortDirection = [System.ComponentModel.ListSortDirection]::Ascending
        $ui.ResultGrid.Columns.Add($column)
        $script:resultSort = @{ Property = "Book"; Descending = $false }
        $script:expandNew = $true

        clearResults "請求" ([regex]"請求")

        $script:hitCount | Should -Be 0
        $script:fileGroups.Count | Should -Be 0
        $script:groupList.Count | Should -Be 0
        $script:dirtyGroups.Count | Should -Be 0
        $script:resultItems.Count | Should -Be 0
        $script:expandNew | Should -Be $false
        $script:rowWord | Should -Be "請求"
        $script:rowPattern.ToString() | Should -Be "請求"
        $null -eq $column.SortDirection | Should -Be $true
        $null -eq $script:resultSort | Should -Be $true
        testResultSorted | Should -Be $false
    }
}

Describe "newFileGroup" -Tag Unit {
    BeforeEach { resetResults }

    It "見つかった順に番号を付け、アプリの種類を決める" {
        $first = newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx"
        $second = newFileGroup "C:\共有\議事録.docx" "" "議事録.docx"

        $first.Order | Should -Be 0
        $second.Order | Should -Be 1
        $first.AppKind | Should -Be "Excel"
        $second.AppKind | Should -Be "Word"
        $second.FullPath | Should -Be "C:\共有\議事録.docx"
        $script:groupList.Count | Should -Be 2
    }

    It "フルパスは大文字と小文字を区別せずに引ける" {
        $group = newFileGroup "C:\共有\Mitsumori.xlsx" "" "Mitsumori.xlsx"
        $script:fileGroups["c:\共有\MITSUMORI.XLSX"] | Should -Be $group
    }

    It "表に出す値（BookDisplay・RelDirDisplay・FullPathDisplay）は、向きを変える文字・制御文字を置き換え、開く・コピー用の値は元のまま" {
        $rlo = [string][char]0x202E
        $group = newFileGroup "C:\共有\営業${rlo}\見積${rlo}slx.xlsx" "営業${rlo}" "見積${rlo}slx.xlsx"

        $group.BookDisplay | Should -Be "見積$([char]0xFFFD)slx.xlsx"
        $group.RelDirDisplay | Should -Be "営業$([char]0xFFFD)"
        $group.FullPathDisplay | Should -Be "C:\共有\営業$([char]0xFFFD)\見積$([char]0xFFFD)slx.xlsx"
        $group.Book | Should -Be "見積${rlo}slx.xlsx"
        $group.FullPath | Should -Be "C:\共有\営業${rlo}\見積${rlo}slx.xlsx"
    }

    It "アプリの種類は、同じ拡張子の 2 つ目からも、拡張子の大文字と小文字が違っても同じ（<Book>）" -ForEach @(
        @{ Book = "見積.xlsx"; Kind = "Excel" }
        @{ Book = "議事録.docx"; Kind = "Word" }
        @{ Book = "提案.pptx"; Kind = "PowerPoint" }
        @{ Book = "メモ.txt"; Kind = "テキスト" }
        @{ Book = "契約書.pdf"; Kind = "PDF" }
        @{ Book = "2024.12.xlsm"; Kind = "Excel" }
        @{ Book = "拡張子なし"; Kind = "" }
        @{ Book = "未対応.zzz"; Kind = "" }
    ) {
        (newFileGroup "C:\共有\$Book" "" $Book).AppKind | Should -Be $Kind
        (newFileGroup "C:\共有\控え_$Book" "" "控え_$Book").AppKind | Should -Be $Kind
        $upper = $Book.ToUpperInvariant()
        (newFileGroup "C:\共有\大_$upper" "" "大_$upper").AppKind | Should -Be $Kind
    }

    It "［すべて開く］のあとに見つかったファイルは開いておく" {
        $script:expandNew = $true
        (newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx").IsExpanded | Should -Be $true
    }
}

Describe "getPlace・addFileGroupLocation" -Tag Unit {
    BeforeEach { resetResults }

    It "同じ場所の名前でも、ファイルの種類ごとに別の表記にする" {
        (getPlace "見積.xlsx" "ページ003" "Excel").Place | Should -Be "[シート]ページ003"
        (getPlace "議事録.docx" "ページ003" "Word").Place | Should -Be "3 ページ（目安）"
        (getPlace "契約書.pdf" "ページ003" "PDF").Place | Should -Be "3 ページ"
        $script:places.Count | Should -Be 3
    }

    It "場所がソフトハイフンだけ違えば、別の場所として表記を求める（覚えた表記を取り違えない）" {
        $shyPlace = "売$([char]0xAD)上"
        (getPlace "見積.xlsx" "売上" "Excel").Place | Should -Be "[シート]売上"
        convertToCharCodes @((getPlace "見積.xlsx" $shyPlace "Excel").Place) | Should -Be (convertToCharCodes @("[シート]$shyPlace"))
    }

    It "見出しの右端に、ヒットした場所を足していく" {
        $group = newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx"
        addFileGroupLocation $group "見積.xlsx" "4月"
        $group.LocationText | Should -Be "[シート]4月"
        $group.LocationPrefix | Should -Be ""
        addFileGroupLocation $group "見積.xlsx" "5月"
        addFileGroupLocation $group "見積.xlsx" "6月"
        $group.LocationText | Should -Be "[シート]4月 ほか 2 か所"
        $group.LocationPrefix | Should -Be "[シート]4月 ほか 2 か所 ・ "
    }

    It "場所が 1 か所だけの見出しは、種類ごとの表記を出し、件数の前には付けない（<Book> の <Location>）" -ForEach @(
        @{ Book = "見積.xlsx"; Location = "売上"; Text = "[シート]売上" }
        @{ Book = "見積.xlsx"; Location = "売上[図形]"; Text = "[シート]売上" }
        @{ Book = "見積.xlsx"; Location = "売$([char]0x202E)上"; Text = "[シート]売$([char]0xFFFD)上" }
        @{ Book = "見積.xlsx"; Location = "売`n上"; Text = "[シート]売$([char]0xFFFD)上" }
        @{ Book = "議事録.docx"; Location = "ページ003"; Text = "3 ページ（目安）" }
        @{ Book = "議事録.docx"; Location = "脚注"; Text = "脚注" }
        @{ Book = "提案.pptx"; Location = "スライド002_ノート"; Text = "スライド 2" }
        @{ Book = "契約書.pdf"; Location = "ページ005"; Text = "5 ページ" }
        @{ Book = "メモ.txt"; Location = "本文"; Text = "" }
    ) {
        # 2 つ目のファイルは、覚えておいた表記を使う
        foreach ($name in @($Book, "控え_$Book")) {
            $group = newFileGroup "C:\共有\$name" "" $name
            addFileGroupLocation $group $name $Location
            $group.LocationText | Should -Be $Text
            $group.LocationPrefix | Should -Be ""
        }
    }

    It "見出しの右端の場所は、シート名の向きを変える文字を置き換える" {
        $rlo = [string][char]0x202E
        $group = newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx"
        addFileGroupLocation $group "見積.xlsx" "4月${rlo}"
        addFileGroupLocation $group "見積.xlsx" "5月"
        $group.LocationText | Should -Be "[シート]4月$([char]0xFFFD) ほか 1 か所"
        $group.LocationPrefix | Should -Be "[シート]4月$([char]0xFFFD) ほか 1 か所 ・ "
        $group.LocationText | Should -Not -Match $rlo
    }

    It "図形の場所は元のシートと同じ表記なので増やさない" {
        $group = newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx"
        addFileGroupLocation $group "見積.xlsx" "4月"
        addFileGroupLocation $group "見積.xlsx" "4月[図形]"
        $group.LocationText | Should -Be "[シート]4月"
        @($group.GetLocations()).Count | Should -Be 1
    }
}

Describe "ensureRows" -Tag Unit {
    BeforeEach { resetResults }

    It "ファイル名検索の行は、場所を「<Place>」・種別を「ファイル名」にし、取り込みの失敗を行に渡す" -ForEach @(
        @{ FolderMatch = $false; Failed = $false; Place = "名前" }
        @{ FolderMatch = $true; Failed = $true; Place = "フォルダ名" }
    ) {
        $group = newFileGroup "C:\共有\営業部\2024\見積.xlsx" "営業部\2024" "見積.xlsx"
        $run = newRun "営業部\2024" "見積.xlsx" "" 0 "2024\見積.xlsx"
        $run.FolderMatch = $FolderMatch
        $run.IngestError = $(if ($Failed) { "開けません" } else { "" })
        $group.IngestFailed = $Failed
        $group.RunStarts.Add(0)
        $group.Runs.Add($run)
        $group.HitCount = 1

        ensureRows $group

        $row = $group.Rows[0]
        $row.IsFileName | Should -Be $true
        $row.PlaceText | Should -Be $Place
        $row.Kind | Should -Be "ファイル名"
        $row.IngestFailed | Should -Be $Failed
        $row.IngestError | Should -Be $run.IngestError
    }

    It "ヒットを表の行にし、場所・種別・見出しを入れる" {
        $group = addHit "見積.xlsx" "4月" "`t見積書" 3
        [void](addHit "見積.xlsx" "4月[図形]" "B2`t見積の注記" 5)
        [void](addHit "見積.xlsx" "4月[ヘッダー・フッター]" "見積の件" 1)

        ensureRows $group

        $group.Rows.Count | Should -Be 3
        $row = $group.Rows[0]
        $row.IndexName | Should -Be "営業部"
        $row.PlaceText | Should -Be "[シート]4月"
        $row.Kind | Should -Be "セル"
        $row.LineNumber | Should -Be 3
        $row.Order | Should -Be 0
        $row.FileGroup | Should -Be $group
        $group.Rows[1].Kind | Should -Be "図形"
        $group.Rows[1].Order | Should -Be 1
        $group.Rows[2].Kind | Should -Be "ヘッダー・フッター"
        $group.Rows[2].Order | Should -Be 2
        $group.ShownRows.Count | Should -Be 3
        # Excel のファイルの行か（行を作る側が決める）
        $group.Rows[0].IsExcel | Should -Be $true
        # 行の先頭がセル番地か（Excel の図形・コメントだけ。ヘッダー・フッターとふつうのセルは違う）
        $group.Rows[0].IsCellPrefixed | Should -Be $false
        $group.Rows[1].IsCellPrefixed | Should -Be $true
        $group.Rows[2].IsCellPrefixed | Should -Be $false
    }

    It "ファイル名検索の行（<Book>）は、場所を「名前」・種別を「ファイル名」にし、セル番地を作らない" -ForEach @(
        @{ Book = "見積.xlsx" }
        @{ Book = "メモ.txt" }
        @{ Book = "議事録.docx" }
    ) {
        $group = addHit $Book "" "2024\見積\$Book" 0
        [void](addHit $Book "本文" "見積の件" 2)
        ensureRows $group
        $row = $group.Rows[0]
        $row.IsFileName | Should -Be $true
        $row.PlaceText | Should -Be "名前"
        $row.Kind | Should -Be "ファイル名"
        prepareHitRow $row
        $row.MatchCell | Should -Be ""
        $row.PlaceDisplay | Should -Be "名前"
        $group.Rows[1].IsFileName | Should -Be $false
    }

    It "Excel 以外のファイルの行は、IsExcel も IsCellPrefixed も偽" {
        $group = addHit "議事録.docx" "ページ003[図形]" "見積の件" 1
        ensureRows $group
        $group.Rows[0].IsExcel | Should -Be $false
        $group.Rows[0].IsCellPrefixed | Should -Be $false
    }

    It "Excel の <Location> の行は、Prepare 後に一致したセルの番地 = 「<Cell>」、該当行 = 「<Shown>」になる" -ForEach @(
        @{ Location = "4月[図形]"; Line = "B2`t見積の注記"; Cell = "B2"; Shown = "見積の注記" }
        @{ Location = "4月[コメント]"; Line = "C3`t見積の確認"; Cell = "C3"; Shown = "見積の確認" }
        @{ Location = "4月[ヘッダー・フッター]"; Line = "見積の件"; Cell = ""; Shown = "見積の件" }
    ) {
        $group = addHit "見積.xlsx" $Location $Line 1
        ensureRows $group

        $group.Rows[0].Prepare()

        $group.Rows[0].MatchCell | Should -Be $Cell
        $group.Rows[0].DisplayLine | Should -Be $Shown
    }

    It "相対フォルダが空・無いときは、インデックス名も空にする" {
        $group = newFileGroup "C:\共有\見積.xlsx" "" "見積.xlsx"
        $run = newRun "" "見積.xlsx" "4月" 1 "`t見積"
        $run.RelPath = "見積.xlsx\4月.tsv"
        $run.RelDir = $null
        $group.RunStarts.Add(0)
        $group.Runs.Add($run)
        $group.HitCount++

        ensureRows $group

        $group.Rows[0].IndexName | Should -Be ""
        $group.Rows[0].RelDir | Should -Be ""
    }

    It "インデックス直下のファイルは、相対パスそのものがインデックス名" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1 "営業部"
        ensureRows $group
        $group.Rows[0].IndexName | Should -Be "営業部"
    }

    It "作り済みの行は作り直さず、増えた分だけ足す" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        ensureRows $group
        $first = $group.Rows[0]
        [void](addHit "見積.xlsx" "4月" "`t見積2" 2)

        ensureRows $group

        $group.Rows.Count | Should -Be 2
        [object]::ReferenceEquals($group.Rows[0], $first) | Should -Be $true
    }

    It "絞り込み中は、ファイル名が合えばそのファイルの行をすべて ShownRows に入れ、合わなければ入れない" {
        $group = addHit "見積.xlsx" "4月" "`t見積 山田" 1
        [void](addHit "見積.xlsx" "4月" "`t見積 佐藤" 2)
        $script:filterText = "見積"

        ensureRows $group

        $group.Rows.Count | Should -Be 2
        $group.ShownRows.Count | Should -Be 2

        $other = addHit "議事録.docx" "ページ001" "見積 佐藤" 1
        ensureRows $other

        $other.Rows.Count | Should -Be 1
        $other.ShownRows.Count | Should -Be 0
    }
}

Describe "updateGroupCount" -Tag Unit {
    BeforeEach { resetResults }

    It "絞り込んでいなければ、行を作っていなくてもヒットの数" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        updateGroupCount $group
        $group.ShownCount | Should -Be 2
        $group.Rows.Count | Should -Be 0
    }

    It "絞り込み中は、ファイル名が合えば<expected>（絞り込み: <text>）" -TestCases @(
        @{ text = "見積"; expected = 2 }
        @{ text = "山田"; expected = 0 }
    ) {
        param ($text, $expected)
        $group = addHit "見積.xlsx" "4月" "`t見積 山田" 1
        [void](addHit "見積.xlsx" "4月" "`t見積 佐藤" 2)
        $script:filterText = $text
        ensureRows $group
        updateGroupCount $group
        $group.ShownCount | Should -Be $expected
    }
}

Describe "flushResults" -Tag Unit {
    BeforeEach { resetResults }

    It "検索直後は見出しだけを末尾に足す" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "見積.xlsx" "5月" "`t見積" 2)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)

        flushResults

        (getItemNames) -join "," | Should -Be "#見積.xlsx,#議事録.docx"
        $script:fileGroups["C:\共有\営業部\2024\見積.xlsx"].ShownCount | Should -Be 2
        $script:dirtyGroups.Count | Should -Be 0
    }

    It "増えたヒットがある回だけ、そのときの行数で、表とプレビューの境目を決め直す" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)
        flushResults
        $script:paneHeightCalls | Should -Be @(2)

        flushResults
        $script:paneHeightCalls | Should -Be @(2) -Because "増えたヒットが無い回は決め直さない"
    }

    It "開いているファイルは、あとから来た行も見出しの下に足す" {
        $script:expandNew = $true
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)
        flushResults
        [void](addHit "見積.xlsx" "4月" "`t見積" 7)

        flushResults

        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:1,見積.xlsx:7,#議事録.docx,議事録.docx:1"
        $script:fileGroups["C:\共有\営業部\2024\見積.xlsx"].DisplayedCount | Should -Be 2
    }

    It "ファイル名が合わないファイルは見出しも出さない" {
        $script:filterText = "議事録"
        [void](addHit "見積.xlsx" "4月" "`t議事録 山田" 1)
        [void](addHit "議事録.docx" "ページ001" "見積 佐藤" 1)

        flushResults

        (getItemNames) -join "," | Should -Be "#議事録.docx"
    }

    It "隠れているファイルに、あとから該当行に絞り込みの語がある行が来ても、隠れたまま" {
        $script:filterText = "議事録"
        [void](addHit "見積.xlsx" "4月" "`t見積 山田" 1)
        [void](addHit "議事録.docx" "ページ001" "見積 佐藤" 1)
        flushResults
        [void](addHit "見積.xlsx" "4月" "`t議事録 佐藤" 2)

        flushResults

        (getItemNames) -join "," | Should -Be "#議事録.docx"
    }
}

Describe "setResultItems" -Tag Unit {
    BeforeEach { resetResults }

    It "選んでいた項目が残っていれば選び直して見えるようにする" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        flushResults
        $ui.ResultGrid.SelectedItem = $group

        setResultItems ([System.Collections.Generic.List[object]]@($group))

        [object]::ReferenceEquals($ui.ResultGrid.ItemsSource, $script:resultItems) | Should -Be $true
        $ui.ResultGrid.SelectedItem | Should -Be $group
        $ui.ResultGrid.Scrolled.Count | Should -Be 1
    }

    It "選んでいた項目が無くなったら選び直さない" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        flushResults
        $ui.ResultGrid.SelectedItem = $group

        setResultItems (New-Object 'System.Collections.Generic.List[object]')

        $group.InView | Should -Be $false
        $ui.ResultGrid.Scrolled.Count | Should -Be 0
    }

    It "開いている見出しは、下に入れた行の数を覚える" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        $group.SetExpanded($true)
        ensureRows $group
        updateGroupCount $group

        setResultItems (getResultItems $script:groupList)

        $group.InView | Should -Be $true
        $group.DisplayedCount | Should -Be 2
    }
}

Describe "toggleFileGroup" -Tag Unit {
    BeforeEach { resetResults }

    It "開くと見出しの下に行を入れ、閉じると取り除く" {
        $mitsumori = addHit "見積.xlsx" "4月" "`t見積" 1
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)
        flushResults

        $script:paneHeightCalls = @()
        toggleFileGroup $mitsumori
        $mitsumori.IsExpanded | Should -Be $true
        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:1,見積.xlsx:2,#議事録.docx"
        $script:paneHeightCalls | Should -Be @(4) -Because "開いたあとの行数で、表とプレビューの境目を決め直す"

        toggleFileGroup $mitsumori
        $mitsumori.IsExpanded | Should -Be $false
        $mitsumori.DisplayedCount | Should -Be 0
        (getItemNames) -join "," | Should -Be "#見積.xlsx,#議事録.docx"
        $script:paneHeightCalls | Should -Be @(4, 2) -Because "閉じたあとの行数で、決め直す"
    }

    It "行が多いときは、1 件ずつ入れずに表を作り直す" {
        $group = $null
        for ($i = 1; $i -le ${rebuildThreshold} + 1; $i++) {
            $group = addHit "見積.xlsx" "4月" "`t見積" $i
        }
        flushResults

        toggleFileGroup $group
        $script:resultItems.Count | Should -Be (${rebuildThreshold} + 2)
        $group.DisplayedCount | Should -Be (${rebuildThreshold} + 1)

        toggleFileGroup $group
        $script:resultItems.Count | Should -Be 1
        $group.IsExpanded | Should -Be $false
    }
}

Describe "結果全体の行の上限" -Tag Unit {
    BeforeAll {
        function addFiles {
            # 合計が totalRowLimit（5,000）を少し超える結果: files 個のファイルに、場所 A・B を 500 件ずつ（1 ファイル 1,000 件）
            param (
                [int]$files = 6,
                [int]$first = 1
            )

            foreach ($f in $first..($first + $files - 1)) {
                [void](addHitRun "f$f.xlsx" "A" 500)
                [void](addHitRun "f$f.xlsx" "B" 500)
            }
        }

        function getDisplayedRowCount {
            return @($script:resultItems | Where-Object { $_ -is [HitRow] }).Count
        }
    }

    BeforeEach { resetResults }

    It "［すべて開く］で合計が上限を超えると、各ファイルに上限 ÷ ファイル数の行を出し、残りは続きの行にする（まとまりの途中で切れる）" {
        addFiles
        flushResults
        setAllFileGroupsExpanded $true

        foreach ($g in $script:groupList) {
            $g.IsExpanded | Should -Be $true
            $g.RowLimit | Should -Be 833
            $g.DisplayedCount | Should -Be 833
            $null -ne $g.MoreRow | Should -Be $true
            # 場所 A の 500 件のあと、場所 B の途中（333 件目）で切れる
            "$($g.Rows[832].Location)/$($g.Rows[832].LineNumber)" | Should -Be "B/333"
        }
        getDisplayedRowCount | Should -Be (833 * 6)
    }

    It "上限で切れたファイルの「続き」は、切れた所の次から残りを出す" {
        addFiles
        flushResults
        setAllFileGroupsExpanded $true
        $g = $script:groupList[0]

        showMoreGroupRows $g

        $g.RowLimit | Should -Be 1833
        $g.DisplayedCount | Should -Be 1000
        $g.MoreRow | Should -BeNullOrEmpty
        @($g.Rows | ForEach-Object { $_.Order }) -join "," | Should -Be ((0..999) -join ",")
        "$($g.Rows[833].Location)/$($g.Rows[833].LineNumber)" | Should -Be "B/334"
    }

    It "合計が上限を超えるとき、閉じたままの並べ替えは行を作らない" {
        addFiles
        flushResults
        $ui.ResultGrid.Columns.Add((newSortColumn "LineNumber"))

        applySort "LineNumber" $true

        foreach ($g in $script:groupList) {
            $g.Rows.Count | Should -Be 0
            $g.IsExpanded | Should -Be $false
        }
    }

    It "［すべて開く］のあと並べ替えても、開いたまま上限を保ち、行は並べ替えた順になる" {
        addFiles
        flushResults
        setAllFileGroupsExpanded $true
        $ui.ResultGrid.Columns.Add((newSortColumn "LineNumber"))

        applySort "LineNumber" $true

        foreach ($g in $script:groupList) {
            $g.IsExpanded | Should -Be $true
            $g.RowLimit | Should -Be 833
            $g.DisplayedCount | Should -Be 833
            $numbers = @($g.ShownRows | Select-Object -First 833 | ForEach-Object { $_.LineNumber })
            $numbers[0] | Should -Be 500
            $numbers[-1] | Should -Be 84
            ($numbers -join ",") | Should -Be (@($numbers | Sort-Object -Descending) -join ",")
        }
        getDisplayedRowCount | Should -Be (833 * 6)
    }

    It "合計が上限を超えても、「続き」で広げた上限は並べ替えで戻す" {
        [void](addHitRun "big.txt" "" 9000)
        [void](addHitRun "small.txt" "" 1)
        flushResults
        $big = $script:groupList[0]
        toggleFileGroup $big
        foreach ($i in 1..6) { showMoreGroupRows $big }
        $big.RowLimit | Should -Be 7000
        $ui.ResultGrid.Columns.Add((newSortColumn "LineNumber"))

        applySort "LineNumber" $true

        $big.RowLimit | Should -Be 0
        $big.DisplayedCount | Should -Be 1000
        $big.ShownRows[0].LineNumber | Should -Be 9000
    }

    It "検索中に［すべて開く］を押したあとに来たファイルも、検索の終わりに上限を配る（並べ替え: <Sorted>）" -TestCases @(
        @{ Sorted = $false }
        @{ Sorted = $true }
    ) {
        [void](addHitRun "f0.xlsx" "A" 1)
        flushResults
        setAllFileGroupsExpanded $true
        if ($Sorted) {
            $script:resultSort = @{ Property = "LineNumber"; Descending = $true }
        }
        addFiles
        flushResults

        finishResults

        # 7 ファイルで 6,001 件。上限は 5,000 ÷ 7 = 714
        foreach ($g in $script:groupList) {
            $g.IsExpanded | Should -Be $true
            $g.RowLimit | Should -Be 714
        }
        getDisplayedRowCount | Should -Be (1 + 714 * 6)
    }

    It "［すべて開く］で上限を配ったあとに検索で来たファイルは、検索の途中から直前に配った上限で行を作る" {
        addFiles
        flushResults
        setAllFileGroupsExpanded $true

        [void](addHitRun "f7.xlsx" "A" 1000)
        flushResults

        $late = $script:groupList[6]
        $late.IsExpanded | Should -Be $true
        $late.RowLimit | Should -Be 833
        $late.Rows.Count | Should -Be 833

        finishResults

        @($script:groupList | ForEach-Object { $_.RowLimit } | Select-Object -Unique) | Should -Be @(714)
        getDisplayedRowCount | Should -Be (714 * 7)
    }

    It "合計が上限以下なら、［すべて開く］は「続き」で広げた上限に触らない" {
        [void](addHitRun "big.txt" "" 3000)
        flushResults
        $big = $script:groupList[0]
        toggleFileGroup $big
        showMoreGroupRows $big
        setAllFileGroupsExpanded $false

        setAllFileGroupsExpanded $true

        $big.RowLimit | Should -Be 2000
        $big.DisplayedCount | Should -Be 2000
    }

    It "［すべて折りたたむ］は［すべて開く］で付けた小さい上限を戻し、あとで 1 つ開くと既定の数の行を出す" {
        addFiles
        flushResults
        setAllFileGroupsExpanded $true

        setAllFileGroupsExpanded $false

        foreach ($g in $script:groupList) {
            $g.RowLimit | Should -Be 0
        }
        $g = $script:groupList[0]
        toggleFileGroup $g
        $g.DisplayedCount | Should -Be 1000
    }
}

Describe "startResultTableWork（開いているファイルの行をまとめて作る）" -Tag Unit {
    BeforeEach {
        resetResults
    }

    It "開いた・閉じた・絞り込みに合わない・上限を超えるファイルが混ざっても、getResultItems と同じ並びになる（並べ替え: <Sorted>）" -TestCases @(
        @{ Sorted = $false }
        @{ Sorted = $true }
    ) {
        [void](addHitRun "a1.xlsx" "S" 3)
        [void](addHitRun "b1.xlsx" "S" 2)
        [void](addHitRun "a2.xlsx" "S" 5)
        [void](addHitRun "a2.xlsx" "T" 4)
        [void](addHitRun "a3.xlsx" "S" 1)
        flushResults
        if ($Sorted) { applySort "LineNumber" $true }
        setAllFileGroupsExpanded $true
        $byName = @{}
        foreach ($g in $script:groupList) { $byName[$g.Book] = $g }
        $byName["a3.xlsx"].SetExpanded($false)
        $byName["a2.xlsx"].RowLimit = 6
        $script:filterText = "a"

        applyResultFilter $script:filterText
        completeUiWork "resultTable"

        $expected = getResultItems $script:groupList
        $script:resultItems.Count | Should -Be $expected.Count
        for ($i = 0; $i -lt $expected.Count; $i++) { [object]::ReferenceEquals($script:resultItems[$i], $expected[$i]) | Should -Be $true }
        $byName["a1.xlsx"].DisplayedCount | Should -Be 3
        $byName["a2.xlsx"].DisplayedCount | Should -Be 6
        $byName["a2.xlsx"].MoreInView | Should -Be $true
        $byName["a2.xlsx"].MoreRow.Text | Should -Be "続きの 3 件を表示（残り 3 件）"
        $byName["a3.xlsx"].DisplayedCount | Should -Be 0
        $byName["b1.xlsx"].InView | Should -Be $false

        # 絞り込みを消すと、合わなかったファイルの行も出る
        $script:filterText = ""
        applyResultFilter ""
        completeUiWork "resultTable"
        $byName["b1.xlsx"].DisplayedCount | Should -Be 2
        $script:resultItems.Contains($byName["b1.xlsx"].ShownRows[1]) | Should -Be $true
    }

    It "行を作る関数は、ファイルごとでなく、まとまり（resultTableChunkSize）ごとに 1 回だけ呼ぶ" {
        $files = $script:resultTableChunkSize * 2 + 1
        foreach ($i in 1..$files) { [void](addHitRun "f$i.xlsx" "S" 2) }
        flushResults
        foreach ($g in $script:groupList) { $g.RowLimit = 1 }   # 「続き」の行も要る形
        # この It の中だけ、本物を呼んで回数を数える関数に置き換える
        $calls = @{ Rows = 0; More = 0 }
        $realRows = ${function:ensureRows}
        $realMore = ${function:updateMoreRow}
        function ensureRows { $calls.Rows++; & $realRows @args }
        function updateMoreRow { $calls.More++; & $realMore @args }

        setAllFileGroupsExpanded $true
        completeUiWork "resultTable"

        $script:resultItems.Count | Should -Be ($files * 3)
        $calls.Rows | Should -Be 3
        $calls.More | Should -Be 3
    }
}

Describe "setAllFileGroupsExpanded" -Tag Unit {
    BeforeEach { resetResults }

    It "すべて開き、このあと見つかるファイルも開いておく" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)
        flushResults

        setAllFileGroupsExpanded $true

        $script:expandNew | Should -Be $true
        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:1,#議事録.docx,議事録.docx:1"

        setAllFileGroupsExpanded $false
        $script:expandNew | Should -Be $false
        (getItemNames) -join "," | Should -Be "#見積.xlsx,#議事録.docx"
    }

    It "［すべて開く］［すべて折りたたむ］のボタンから切り替える" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        flushResults

        & $handlers["ExpandAll.Click"]
        $script:resultItems.Count | Should -Be 2

        & $handlers["CollapseAll.Click"]
        $script:resultItems.Count | Should -Be 1
    }
}

Describe "applyResultFilter" -Tag Unit {
    BeforeEach { resetResults }

    It "開いてから閉じたファイル（行を作ってある）も、合わない間は 0 件、外すと作った行のまま戻る" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        [void](addHit "議事録.docx" "ページ001" "見積の件" 1)
        flushResults
        setAllFileGroupsExpanded $true
        setAllFileGroupsExpanded $false
        $group = $script:groupList[0]
        $rows = @($group.Rows)

        $script:filterText = "議事録"
        applyResultFilter
        (getItemNames) -join "," | Should -Be "#議事録.docx"
        $group.ShownRows.Count | Should -Be 0
        $group.ShownCount | Should -Be 0

        $script:filterText = ""
        applyResultFilter
        (getItemNames) -join "," | Should -Be "#見積.xlsx,#議事録.docx"
        $group.ShownCount | Should -Be 2
        toggleFileGroup $group
        $group.ShownRows.Count | Should -Be 2
        [object]::ReferenceEquals($group.ShownRows[0], $rows[0]) | Should -Be $true
    }

    It "絞り込むとファイル名が合うファイルだけを出し、そのファイルの行は全部残る" {
        $mitsumori = addHit "見積.xlsx" "4月" "`t見積 山田" 1
        [void](addHit "見積.xlsx" "4月" "`t見積 佐藤" 2)
        [void](addHit "議事録.docx" "ページ001" "見積 山田" 1)
        flushResults

        $script:filterText = "見積.x"
        applyResultFilter "見積.x"

        (getItemNames) -join "," | Should -Be "#見積.xlsx"
        $mitsumori.ShownCount | Should -Be 2
        (getShownHitCount) | Should -Be 2

        $script:filterText = "佐藤"
        applyResultFilter "佐藤"

        (getItemNames) -join "," | Should -Be "" -Because "該当行にだけある語では 0 件"
        (getShownHitCount) | Should -Be 0

        $script:filterText = ""
        applyResultFilter ""

        (getItemNames) -join "," | Should -Be "#見積.xlsx,#議事録.docx"
        $mitsumori.ShownCount | Should -Be 2
        (getShownHitCount) | Should -Be 3
    }
}

Describe "applyResultFilter（絞り込みの文字）" -Tag Unit {
    BeforeEach { resetResults }

    It "大文字と小文字を区別しない" {
        [void](addHit "Mitsumori.xlsx" "4月" "`tEstimate" 1)
        [void](addHit "議事録.docx" "ページ001" "見積" 1)
        flushResults

        $script:filterText = "MITSUMORI"
        applyResultFilter "MITSUMORI"

        (getItemNames) -join "," | Should -Be "#Mitsumori.xlsx"
    }

    It "ワイルドカード・正規表現の記号も文字どおりに探す（ファイル名に無ければ 0 件）" {
        [void](addHit "見積[1].xlsx" "4月" "B2`t見積*" 1)
        [void](addHit "見積.xlsx" "4月" "`t見積A" 2)
        flushResults

        $script:filterText = "[1]"
        applyResultFilter "[1]"
        (getShownHitCount) | Should -Be 1

        $script:filterText = "*"
        applyResultFilter "*"
        (getShownHitCount) | Should -Be 0

        $script:filterText = "?"
        applyResultFilter "?"
        (getShownHitCount) | Should -Be 0
    }

    It "出力に使う行（getShownHitRows）は、絞り込み後の行だけになる" {
        [void](addHit "見積.xlsx" "4月" "`t見積の行" 1)
        [void](addHit "議事録.docx" "ページ001" "議事録の行" 1)
        flushResults

        $script:filterText = "議事録"
        applyResultFilter "議事録"
        @(getViewRows | ForEach-Object { $_.Book }) -join "," | Should -Be "議事録.docx"
    }

    It "<name>では絞り込めない" -TestCases @(
        @{ name = "場所の種類"; text = "コメント" }
        @{ name = "場所"; text = "4月" }
        @{ name = "フォルダ名"; text = "営業部" }
    ) {
        param ($name, $text)
        [void](addHit "見積.xlsx" "4月[コメント]" "B2`t見積" 1)
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        flushResults

        $script:filterText = $text
        applyResultFilter $text
        (getShownHitCount) | Should -Be 0
    }
}

Describe "applyResultFilter（予算ぶんずつ回す）" -Tag Unit {
    BeforeAll {
        function addFiveGroups {
            # 見積が 3 つ・議事録が 2 つの見出し（1 件ずつ）を、表に出しておく
            foreach ($book in @("見積1.xlsx", "議事録1.docx", "見積2.xlsx", "議事録2.docx", "見積3.xlsx")) {
                [void](addHit $book "4月" "`t見積" 1)
            }
            flushResults
        }

        function startFilter {
            # 絞り込みを当て始める（2 件目で予算切れの時計なので、その場では回し切らない）。終わりの処理の回数を数える
            param ([string]$text)
            $script:filterText = $text
            applyResultFilter $text { $script:finishCount++ }
        }

        function tickResultTable {
            # 仕事 resultTable のタイマーの Tick を、仕事が終わるまで呼ぶ（偽のタイマー。tests\helpers\ui_work.ps1）
            while (testUiWorkRunning "resultTable") {
                $timer = $script:fakeTimers | Where-Object { $_.Tag -eq "resultTable" -and $_.Running } | Select-Object -Last 1
                & $timer.OnTick $timer $null
            }
        }
    }

    BeforeEach {
        resetResults
        $script:finishCount = 0
        # 1 件ずつ回すようにし、2 件回すと予算切れになる時計にする
        $script:resultTableChunkSize = 1
        $script:clock = 0
        Mock getUiWorkMilliseconds { $script:clock += 40; $script:clock }
        Mock showSortMark { }
    }

    AfterEach {
        stopAllUiWork
        $script:resultTableChunkSize = 200
    }

    It "絞り込みは予算ぶんずつ回し、回し終えてから表を 1 回で差し替える" {
        addFiveGroups
        $before = $script:resultItems

        startFilter "見積"

        [object]::ReferenceEquals($ui.ResultGrid.ItemsSource, $before) | Should -BeTrue
        testUiWorkRunning "resultTable" | Should -BeTrue
        tickResultTable
        (getItemNames) -join "," | Should -Be "#見積1.xlsx,#見積2.xlsx,#見積3.xlsx"
        [object]::ReferenceEquals($ui.ResultGrid.ItemsSource, $script:resultItems) | Should -BeTrue
        Should -Invoke showSortMark -Exactly -Times 1
        $script:finishCount | Should -Be 1
    }

    It "絞り込みの途中で次の文字が来たら、前の分を捨てて最初から" {
        addFiveGroups

        startFilter "見積"
        startFilter "議事録"
        tickResultTable

        (getItemNames) -join "," | Should -Be "#議事録1.docx,#議事録2.docx"
        Should -Invoke showSortMark -Exactly -Times 1
        $script:finishCount | Should -Be 1
    }

    It "合うファイルが前と同じなら表を差し替えない" {
        addFiveGroups
        startFilter "xlsx"
        tickResultTable
        $before = $script:resultItems

        startFilter "xls"
        tickResultTable

        [object]::ReferenceEquals($ui.ResultGrid.ItemsSource, $before) | Should -BeTrue
        @($script:groupList | ForEach-Object { $_.ShownCount }) -join "," | Should -Be "1,0,1,0,1"
        Should -Invoke showSortMark -Exactly -Times 1
        $script:finishCount | Should -Be 2
    }

    It "絞り込みの途中に検索が足した見出しも、終わったときの表に入る" {
        addFiveGroups

        startFilter "見積"
        [void](addHit "見積4.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録3.docx" "4月" "`t見積" 1)
        flushResults
        tickResultTable

        (getItemNames) -join "," | Should -Be "#見積1.xlsx,#見積2.xlsx,#見積3.xlsx,#見積4.xlsx"
    }

    It "絞り込みの途中に、回し終えた開いている見出しへ検索がヒットを足しても、例外が出ず、終わった表は一度に作った表と同じ" {
        foreach ($book in @("見積1.xlsx", "見積2.xlsx", "見積3.xlsx", "見積4.xlsx", "見積5.xlsx")) {
            [void](addHit $book "4月" "`t見積" 1)
        }
        flushResults
        setAllFileGroupsExpanded $true
        $before = $script:resultItems
        $count = $before.Count

        startFilter "見積"
        [void](addHit "見積1.xlsx" "4月" "`t見積" 2)
        { flushResults } | Should -Not -Throw
        [object]::ReferenceEquals($script:resultItems, $before) | Should -BeTrue
        $script:resultItems.Count | Should -Be $count
        tickResultTable

        $whole = getResultItems $script:groupList
        $script:resultItems.Count | Should -Be $whole.Count
        for ($i = 0; $i -lt $whole.Count; $i++) {
            [object]::ReferenceEquals($script:resultItems[$i], $whole[$i]) | Should -BeTrue
        }
        (getItemNames) -join "," | Should -BeLike "#見積1.xlsx,見積1.xlsx:1,見積1.xlsx:2,#見積2.xlsx,*"
    }

    It "閉じた見出しの項目は見出しだけで、getGroupResultItems と同じ" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        [void](addHit "見積.xlsx" "5月" "`t見積" 2)
        flushResults

        startFilter "見積"
        tickResultTable

        $expected = getGroupResultItems $group
        $expected.Count | Should -Be 1
        $script:resultItems.Count | Should -Be 1
        [object]::ReferenceEquals($script:resultItems[0], $expected[0]) | Should -BeTrue
    }

    It "絞り込みの途中に見出しを選ぶと、先に回し切ってから先頭の行を返す（<name>）" -TestCases @(
        @{ name = "合うファイルなら先頭の行"; book = "見積1.xlsx"; expected = "見積1.xlsx:1" }
        @{ name = "合わないファイルなら行が無い"; book = "議事録2.docx"; expected = "" }
    ) {
        param ($name, $book, $expected)
        addFiveGroups

        startFilter "見積"
        $ui.ResultGrid.SelectedItem = $script:fileGroups["C:\共有\営業部\2024\$book"]
        $row = getCurrentHitRow

        testUiWorkRunning "resultTable" | Should -BeFalse
        $(if ($null -eq $row) { "" } else { "$($row.Book):$($row.LineNumber)" }) | Should -Be $expected
    }

    It "絞り込みの途中に見出しを開閉すると、先に絞り込みを回し切る" {
        addFiveGroups
        $group = $script:fileGroups["C:\共有\営業部\2024\見積3.xlsx"]

        startFilter "見積"
        toggleFileGroup $group

        testUiWorkRunning "resultTable" | Should -BeFalse
        (getItemNames) -join "," | Should -Be "#見積1.xlsx,#見積2.xlsx,#見積3.xlsx,見積3.xlsx:1"
    }

    It "絞り込みの途中に検索の終わりの並べ直し（finishResults）が来ても、終わった表は並べ替えた順" {
        $number = 0
        foreach ($book in @("見積1.xlsx", "議事録1.docx", "見積2.xlsx", "議事録2.docx", "見積3.xlsx")) {
            $number++
            [void](addHit $book "4月" "`t見積" $number)
        }
        flushResults
        # 検索中に［該当行の番号］の逆順で並べ替えてあった
        $script:resultSort = @{ Property = "LineNumber"; Descending = $true }

        startFilter "見積"
        finishResults
        tickResultTable

        (getItemNames) -join "," | Should -Be "#見積3.xlsx,#見積2.xlsx,#見積1.xlsx"
        $whole = getResultItems $script:groupList
        $script:resultItems.Count | Should -Be $whole.Count
        for ($i = 0; $i -lt $whole.Count; $i++) {
            [object]::ReferenceEquals($script:resultItems[$i], $whole[$i]) | Should -BeTrue
        }
    }

    It "［すべて開く］は、行を作り終えるまで表を差し替えず、終わると全部の行が出る" {
        foreach ($i in 1..5) { [void](addHit "f$i.xlsx" "4月" "`t見積" $i) }
        flushResults
        $before = $script:resultItems
        Mock getUiWorkMilliseconds { $script:uiWorkClock += 100; return $script:uiWorkClock }
        $script:uiWorkClock = 0
        $script:resultTableChunkSize = 1

        setAllFileGroupsExpanded $true

        testUiWorkRunning "resultTable" | Should -BeTrue
        [object]::ReferenceEquals($script:resultItems, $before) | Should -BeTrue
        $script:groupList[4].IsExpanded | Should -BeTrue
        tickResultTable
        (getItemNames) -join "," | Should -Be "#f1.xlsx,f1.xlsx:1,#f2.xlsx,f2.xlsx:2,#f3.xlsx,f3.xlsx:3,#f4.xlsx,f4.xlsx:4,#f5.xlsx,f5.xlsx:5"
    }

    It "絞り込みの途中に<Name>が来ても、絞り込みは当たり、絞り込みの終わりの処理も 1 回呼ぶ" -TestCases @(
        @{ Name = "並べ替え"; Action = { applySort "LineNumber" $true }; Expected = "#見積3.xlsx,#見積1.xlsx" }
        @{ Name = "［すべて開く］"; Action = { setAllFileGroupsExpanded $true }; Expected = "#見積1.xlsx,見積1.xlsx:1,#見積3.xlsx,見積3.xlsx:3" }
    ) {
        param ($Name, $Action, $Expected)
        [void](addHit "見積1.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録.docx" "ページ001" "見積" 2)
        [void](addHit "見積3.xlsx" "4月" "`t見積" 3)
        flushResults
        $script:filterDoneCalls = 0
        Mock getUiWorkMilliseconds { $script:uiWorkClock += 100; return $script:uiWorkClock }
        $script:uiWorkClock = 0
        $script:resultTableChunkSize = 1
        $script:filterText = "見積"
        applyResultFilter "見積" { $script:filterDoneCalls++ }
        testUiWorkRunning "resultTable" | Should -BeTrue

        & $Action
        tickResultTable

        (getItemNames) -join "," | Should -Be $Expected
        $script:filterDoneCalls | Should -Be 1
    }

    It "［すべて開く］の間に、絞り込みの途中で検索が終わっても（並べ替えなし）、終わった表は配り直した上限の表と同じ" {
        [void](addHitRun "f0.xlsx" "A" 1)
        flushResults
        setAllFileGroupsExpanded $true
        foreach ($f in 1..6) {
            [void](addHitRun "f$f.xlsx" "A" 1000)
        }
        flushResults

        startFilter "f"
        [void](addHitRun "f7.xlsx" "A" 1000)
        finishResults
        tickResultTable

        # 8 ファイルで 7,001 件。上限は 5,000 ÷ 8 = 625。見出し 8・行 1 + 625 × 7・続きの行 7
        @($script:groupList | ForEach-Object { $_.RowLimit } | Select-Object -Unique) | Should -Be @(625)
        $whole = getResultItems $script:groupList
        $whole.Count | Should -Be (8 + 1 + 625 * 7 + 7)
        $script:resultItems.Count | Should -Be $whole.Count
        for ($i = 0; $i -lt $whole.Count; $i++) {
            [object]::ReferenceEquals($script:resultItems[$i], $whole[$i]) | Should -BeTrue
        }
    }

    It "新しい検索は回っている絞り込みを捨てる" {
        addFiveGroups

        startFilter "見積"
        clearResults "見積" ([regex]"見積")

        testUiWorkRunning "resultTable" | Should -BeFalse
        foreach ($timer in @($script:fakeTimers | Where-Object { $_.Tag -eq "resultTable" -and $_.Running })) {
            & $timer.OnTick $timer $null
        }
        $script:resultItems.Count | Should -Be 0
        $script:finishCount | Should -Be 0
    }
}

Describe "sortResults・applySort" -Tag Unit {
    BeforeEach { resetResults }

    It "並べ替えの項目が無い列では何もしない" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        flushResults
        $column = newSortColumn ""
        $ui.ResultGrid.Columns.Add($column)

        sortResults $column

        $null -eq $column.SortDirection | Should -Be $true
        $script:groupList[0].Rows.Count | Should -Be 0
    }

    It "1 回目は昇順、2 回目は降順、3 回目は元の順に戻して印を消し、4 回目はまた昇順にする" {
        [void](addHit "b.docx" "ページ001" "見積" 1)
        [void](addHit "a.docx" "ページ001" "見積" 1)
        [void](addHit "c.docx" "ページ001" "見積" 1)
        flushResults
        $other = newSortColumn "LineNumber"
        $other.SortDirection = [System.ComponentModel.ListSortDirection]::Ascending
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($other)
        $ui.ResultGrid.Columns.Add($column)

        sortResults $column
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Ascending)
        $null -eq $other.SortDirection | Should -Be $true
        (getItemNames) -join "," | Should -Be "#a.docx,#b.docx,#c.docx"

        sortResults $column
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Descending)
        (getItemNames) -join "," | Should -Be "#c.docx,#b.docx,#a.docx"

        sortResults $column
        $null -eq $column.SortDirection | Should -Be $true
        testResultSorted | Should -Be $false
        (getItemNames) -join "," | Should -Be "#b.docx,#a.docx,#c.docx"

        sortResults $column
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Ascending)
        (getItemNames) -join "," | Should -Be "#a.docx,#b.docx,#c.docx"
    }

    It "並べ替えても行の順が変わらないときも、列の印を付ける" {
        [void](addHit "a.docx" "ページ001" "見積" 1)
        [void](addHit "b.docx" "ページ001" "見積" 1)
        flushResults
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($column)
        # 1 回作り直して、表の中身と作り直した結果を同じにしておく（以後は表を差し替えない）
        rebuildResults
        Mock setResultItems { }

        sortResults $column
        Should -Invoke setResultItems -Exactly -Times 0
        (getItemNames) -join "," | Should -Be "#a.docx,#b.docx"
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Ascending)
    }

    It "表の作り直しで列の印が消えても、並べ替えの状態が残り、印を付け直し、次のクリックで逆順になる" {
        [void](addHit "b.docx" "ページ001" "見積" 1)
        [void](addHit "a.docx" "ページ001" "見積" 1)
        flushResults
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($column)
        testResultSorted | Should -Be $false

        sortResults $column
        testResultSorted | Should -Be $true

        # WPF が ItemsSource の入れ替えで消す動きを真似る
        $column.SortDirection = $null
        testResultSorted | Should -Be $true
        rebuildResults
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Ascending)

        $column.SortDirection = $null
        sortResults $column
        $column.SortDirection | Should -Be ([System.ComponentModel.ListSortDirection]::Descending)
        (getItemNames) -join "," | Should -Be "#b.docx,#a.docx"
    }

    It "同じ値のファイル・行は、見つかった順のまま並べる" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 5
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        [void](addHit "議事録.docx" "ページ001" "見積" 1)
        [void](addHit "規程.docx" "ページ001" "見積" 1)
        $group.SetExpanded($true)
        flushResults

        applySort "IndexName" $false
        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:5,見積.xlsx:2,#議事録.docx,#規程.docx"

        applySort "IndexName" $true
        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:5,見積.xlsx:2,#議事録.docx,#規程.docx"
    }

    It "ファイルの中の行も並べ替え、絞り込みを当て直す" {
        $group = addHit "見積.xlsx" "4月" "`t見積 山田" 1
        [void](addHit "見積.xlsx" "4月" "`t見積 佐藤" 2)
        [void](addHit "見積.xlsx" "4月" "`t見積 山田" 3)
        [void](addHit "議事録.docx" "ページ001" "見積" 1)
        $group.SetExpanded($true)
        $script:filterText = "見積"
        flushResults

        applySort "LineNumber" $true

        (getItemNames) -join "," | Should -Be "#見積.xlsx,見積.xlsx:3,見積.xlsx:2,見積.xlsx:1"
    }

    It "表の並べ替えのイベントは、表に任せずファイルごとに並べ替える" {
        [void](addHit "b.docx" "ページ001" "見積" 1)
        [void](addHit "a.docx" "ページ001" "見積" 1)
        flushResults
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($column)
        $e = [pscustomobject]@{ Column = $column; Handled = $false }

        & $handlers["Sorting"] $ui.ResultGrid $e

        $e.Handled | Should -Be $true
        (getItemNames) -join "," | Should -Be "#a.docx,#b.docx"
    }
}

Describe "finishResults" -Tag Unit {
    BeforeEach { resetResults }

    It "検索中に並べ替えていたら、あとから来た行も含めて並べ直す" {
        [void](addHit "b.docx" "ページ001" "見積" 1)
        flushResults
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($column)
        $script:resultSort = @{ Property = "Book"; Descending = $false }
        [void](addHit "a.docx" "ページ001" "見積" 1)

        finishResults

        (getItemNames) -join "," | Should -Be "#a.docx,#b.docx"
    }

    It "終わりに、表とプレビューの境目を 1 回だけ決め直す" {
        [void](addHit "a.docx" "ページ001" "見積" 1)
        [void](addHit "b.docx" "ページ001" "見積" 1)

        finishResults

        $script:paneHeightCalls | Should -Be @(2)
    }

    It "隠れていたファイルに該当行だけ絞り込みの語がある行が来ても、隠れたままにして境目を 1 回決め直す" {
        $script:filterText = "議事録"
        [void](addHit "見積.xlsx" "4月" "`t見積 山田" 1)
        [void](addHit "議事録.docx" "ページ001" "見積 佐藤" 1)
        flushResults
        [void](addHit "見積.xlsx" "4月" "`t議事録 佐藤" 2)
        $script:paneHeightCalls = @()

        finishResults

        (getItemNames) -join "," | Should -Be "#議事録.docx"
        $script:paneHeightCalls | Should -Be @(1)
    }

    It "どちらでもなければ表はそのまま" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        flushResults
        $items = $script:resultItems

        finishResults

        [object]::ReferenceEquals($script:resultItems, $items) | Should -Be $true
    }
}

Describe "getCurrentHitRow" -Tag Unit {
    BeforeEach { resetResults }

    It "見出しを選んでいるときは、そのファイルの先頭の行" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 4
        flushResults
        $ui.ResultGrid.SelectedItem = $group

        (getCurrentHitRow).LineNumber | Should -Be 4
    }

    It "見出しの行がすべて絞り込みで隠れていれば無し" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 4
        $script:filterText = "佐藤"
        $ui.ResultGrid.SelectedItem = $group

        $null -eq (getCurrentHitRow) | Should -Be $true
    }

    It "行を選んでいるときはその行、何も選んでいなければ無し" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 4
        ensureRows $group
        $ui.ResultGrid.SelectedItem = $group.Rows[0]
        (getCurrentHitRow) | Should -Be $group.Rows[0]

        $ui.ResultGrid.SelectedItem = $null
        $null -eq (getCurrentHitRow) | Should -Be $true
    }
}

Describe "getViewRows・getSelectedRows" -Tag Unit {
    BeforeEach { resetResults }

    It "表示中の行は、閉じているファイルの行も含めて表の順に返す" {
        [void](addHit "見積.xlsx" "4月" "`t見積" 1)
        [void](addHit "議事録.docx" "ページ001" "見積" 2)
        flushResults

        $rows = getViewRows

        $rows.Count | Should -Be 2
        $rows[0].Book | Should -Be "見積.xlsx"
        $rows[1].Book | Should -Be "議事録.docx"
    }

    It "結果が無い・何も選んでいないときは空の配列を返す" {
        $view = getViewRows
        $selected = getSelectedRows

        , $view | Should -BeOfType [object[]]
        $view.Count | Should -Be 0
        , $selected | Should -BeOfType [object[]]
        $selected.Count | Should -Be 0
        (getShownHitCount) | Should -Be 0
    }

    It "見出しを選ぶとそのファイルの行をすべて、行を選ぶとその行を、表の順に返す" {
        $mitsumori = addHit "見積.xlsx" "4月" "`t見積" 1
        [void](addHit "見積.xlsx" "4月" "`t見積" 2)
        $gijiroku = addHit "議事録.docx" "ページ001" "見積" 3
        [void](addHit "議事録.docx" "ページ001" "見積" 4)
        ensureRows $gijiroku
        $ui.ResultGrid.SelectedItems = @($gijiroku.Rows[1], $mitsumori)

        $rows = getSelectedRows

        (@($rows | ForEach-Object { $_.LineNumber }) -join ",") | Should -Be "1,2,4"
    }
}

Describe "イベント" -Tag Unit {
    BeforeEach { resetResults }

    It "行が画面に出るときに、表示用の中身を作る" {
        $group = addHit "見積.xlsx" "4月" "`t見積" 1
        ensureRows $group
        $row = $group.Rows[0]
        $e = [pscustomobject]@{ Row = [pscustomobject]@{ Item = $row } }

        & $handlers["LoadingRow"] $ui.ResultGrid $e

        $row.Prepared | Should -Be $true
        $row.MatchCell | Should -Be "B1"
        $row.PlaceDisplay | Should -Be "[シート]4月!B1"
    }
}

Describe "prepareHitRow" -Tag Unit {
    BeforeEach { resetResults }

    It "<name>" -TestCases @(
        @{ name = "Excel のセルはセル番地を足す"; book = "見積.xlsx"; location = "4月"; line = "`t見積書"; expected = "[シート]4月!B1" }
        @{ name = "Excel の図形は左上のセル番地を足す"; book = "見積.xlsx"; location = "4月[図形]"; line = "D5`t見積の注記"; expected = "[シート]4月!D5" }
        @{ name = "Excel のヘッダー・フッターはセル番地が無く、シート名だけ"; book = "見積.xlsx"; location = "4月[ヘッダー・フッター]"; line = "社外秘"; expected = "[シート]4月" }
        @{ name = "Word は場所ごとの表記のまま"; book = "議事録.docx"; location = "ページ003"; line = "見積の件"; expected = "3 ページ（目安）" }
    ) {
        param ($name, $book, $location, $line, $expected)
        $group = addHit $book $location $line 1
        ensureRows $group
        $row = $group.Rows[0]

        prepareHitRow $row

        $row.PlaceDisplay | Should -Be $expected
    }

    It "作り済みなら作り直さない" {
        $group = addHit "見積.xlsx" "4月" "`t見積書" 1
        ensureRows $group
        $row = $group.Rows[0]
        prepareHitRow $row
        $row.PlaceDisplay = "変えた"

        prepareHitRow $row

        $row.PlaceDisplay | Should -Be "変えた"
    }
}

Describe "結果の表の定義（search\result_list.xaml）" -Tag Unit {
    BeforeAll {
        $xaml = [xml](Get-Content -LiteralPath "${scriptsDir}\tebunko\xaml\search\result_list.xaml" -Raw -Encoding UTF8)
        $ns = New-Object System.Xml.XmlNamespaceManager($xaml.NameTable)
        $ns.AddNamespace("p", "http://schemas.microsoft.com/winfx/2006/xaml/presentation")
        $resultGrid = $xaml.SelectSingleNode("//p:DataGrid[@*[local-name()='Name']='ResultGrid']", $ns)
    }

    It "列は「場所」「種別」「該当行」の 3 つだけにする" {
        @($resultGrid.SelectSingleNode("p:DataGrid.Columns", $ns).ChildNodes | Where-Object { $_ -is [System.Xml.XmlElement] } | ForEach-Object { $_.GetAttribute("Header") }) -join "," | Should -Be "場所,種別,該当行"
    }

    It "「場所」の列は、ツールチップで全文を出す" {
        $column = $resultGrid.SelectSingleNode("p:DataGrid.Columns/p:DataGridTextColumn[@Header='場所']", $ns)
        $column.GetAttribute("SortMemberPath") | Should -Be "Location"
        $tip = $column.SelectSingleNode("p:DataGridTextColumn.ElementStyle/p:Style/p:Setter[@Property='ToolTip']", $ns)
        $tip.GetAttribute("Value") | Should -Be "{Binding PlaceDisplay}"
    }

    It "行の名前を付ける（見出しはファイル名、ヒットの行は場所）" {
        $names = @($resultGrid.SelectNodes("p:DataGrid.RowStyle//p:Setter[@Property='AutomationProperties.Name']", $ns) | ForEach-Object { $_.GetAttribute("Value") })
        $names | Should -Be @("{Binding BookDisplay}", "{Binding PlaceDisplay}", "{Binding Text}")
        $resultGrid.SelectNodes("p:DataGrid.RowStyle//p:Setter[@Property='AutomationProperties.HelpText']", $ns).Count | Should -Be 1
    }

    It "使わなくなった列（IndexColumn）を参照するコードが無い" {
        @(Get-ChildItem -LiteralPath $scriptsDir -Recurse -Include *.ps1, *.xaml | Select-String -SimpleMatch "IndexColumn").Count | Should -Be 0
    }
}

Describe "getRowTraits" -Tag Unit {
    BeforeEach { resetResults }

    It "<name>" -TestCases @(
        @{ name = "Excel のセル"; book = "見積.xlsx"; location = "4月"; kind = "Excel"; isText = $false; prefixed = $false }
        @{ name = "Excel の図形（セル番地つきの場所）"; book = "見積.xlsx"; location = "4月[図形]"; kind = "Excel"; isText = $false; prefixed = $true }
        @{ name = "テキストファイル"; book = "メモ.txt"; location = "本文"; kind = "テキスト"; isText = $true; prefixed = $false }
    ) {
        param ($name, $book, $location, $kind, $isText, $prefixed)
        $traits = getRowTraits $book $location
        $traits.FileKind | Should -Be $kind
        $traits.IsText | Should -Be $isText
        $traits.IsCellPrefixed | Should -Be $prefixed
    }

    It "同じファイル・場所なら覚えた判定を返し、新しく検索すると忘れる" {
        $first = getRowTraits "見積.xlsx" "4月"
        [object]::ReferenceEquals((getRowTraits "見積.xlsx" "4月"), $first) | Should -Be $true
        [object]::ReferenceEquals((getRowTraits "見積.xlsx" "5月"), $first) | Should -Be $false

        resetResults
        [object]::ReferenceEquals((getRowTraits "見積.xlsx" "4月"), $first) | Should -Be $false
    }
}

Describe "1 ファイルのヒットが多いとき" -Tag Unit {
    BeforeEach {
        resetResults
        # 1 ファイルに 5,000 件（上限の 1,000 件を超える）。LineNumber は見つかった順に 5000 → 1
        $script:big = $null
        foreach ($n in 5000..1) {
            $script:big = addHit "多.txt" "本文" "見積 $n" $n
        }
        flushResults
    }

    It "開くと行は上限（1,000）までで、表の項目は見出し・行・続きの行" {
        toggleFileGroup $script:big

        $script:big.Rows.Count | Should -Be 1000
        $script:resultItems.Count | Should -Be 1002
        $script:resultItems[1001] -is [MoreRowsItem] | Should -Be $true
        $script:resultItems[1001].Text | Should -Be "続きの 1,000 件を表示（残り 4,000 件）"
        $script:big.ShownCount | Should -Be 5000
    }

    It "続きを出すと 1,000 件ずつ増え、最後まで出すと続きの行が消える" {
        toggleFileGroup $script:big

        showMoreGroupRows $script:big
        $script:big.Rows.Count | Should -Be 2000
        $script:resultItems.Count | Should -Be 2002
        $script:resultItems[2001].Text | Should -Be "続きの 1,000 件を表示（残り 3,000 件）"
        $ui.ResultGrid.Scrolled[$ui.ResultGrid.Scrolled.Count - 1] | Should -Be $script:big.Rows[1000]

        foreach ($i in 1..3) { showMoreGroupRows $script:big }
        $script:big.Rows.Count | Should -Be 5000
        $script:resultItems.Count | Should -Be 5001
        $null -eq $script:big.MoreRow | Should -Be $true
        ($script:resultItems[5000] -is [HitRow]) | Should -Be $true
    }

    It "閉じると続きの行も無くなる" {
        toggleFileGroup $script:big
        toggleFileGroup $script:big

        $script:resultItems.Count | Should -Be 1
        $script:big.MoreInView | Should -Be $false
    }

    It "［すべて開く］でも、作る行は上限まで" {
        setAllFileGroupsExpanded $true

        $script:big.Rows.Count | Should -Be 1000
        $script:resultItems.Count | Should -Be 1002
    }

    It "絞り込みは行を作らず、ファイルごとに決める" {
        $script:filterText = "存在しない"
        applyResultFilter "存在しない"
        $script:big.Rows.Count | Should -Be 0
        $script:big.ShownCount | Should -Be 0
        $script:resultItems.Count | Should -Be 0

        $script:filterText = "多"
        applyResultFilter "多"
        $script:big.Rows.Count | Should -Be 0
        $script:big.ShownCount | Should -Be 5000
        $script:resultItems.Count | Should -Be 1
    }

    It "並べ替えると、上限を超えたファイルは生のヒットを並べ替えて先頭の行を作り、続きも並べ替えた順" {
        [void](addHit "少.txt" "本文" "見積" 20)
        [void](addHit "少.txt" "本文" "見積" 10)
        flushResults
        $script:fileGroups.Values | Where-Object { $_.Book -eq "少.txt" } | ForEach-Object { $small = $_ }
        $script:big.SetExpanded($true)
        $column = newSortColumn "LineNumber"
        $ui.ResultGrid.Columns.Add($column)

        sortResults $column

        $script:big.Rows.Count | Should -Be 1000
        @($script:big.Rows[0..2] | ForEach-Object { $_.LineNumber }) -join "," | Should -Be "1,2,3"
        $small.Rows.Count | Should -Be 0   # 閉じているファイルの行は作らない（要るときに、並べ替えた順で作る）
        ensureRows $small 1
        $small.Rows[0].LineNumber | Should -Be 10
        # ファイルの順は先頭の行の値（多: 1、少: 10）
        @($script:groupList | ForEach-Object { $_.Book }) -join "," | Should -Be "多.txt,少.txt"

        showMoreGroupRows $script:big
        $script:big.Rows.Count | Should -Be 2000
        $script:big.Rows[1000].LineNumber | Should -Be 1001
        $script:big.Rows[1999].LineNumber | Should -Be 2000
    }

    It "種別で並べ替えると、上限を超えたファイルも種別の順に行を作る（昇順と降順で先頭の種別が入れ替わる）" {
        foreach ($n in 1..1200) { $script:xl = addHit "見積.xlsx" "4月" "`t見積" $n }
        foreach ($n in 1..1200) { [void](addHit "見積.xlsx" "4月[図形]" "A1`t見積" $n) }
        flushResults
        toggleFileGroup $script:xl
        $column = newSortColumn "Kind"
        $ui.ResultGrid.Columns.Add($column)
        $firstKinds = @()

        foreach ($i in 1..2) {
            sortResults $column
            $script:xl.Rows.Count | Should -Be 1000
            @($script:xl.Rows | ForEach-Object { $_.Kind } | Select-Object -Unique).Count | Should -Be 1
            $firstKinds += $script:xl.Rows[0].Kind
        }

        @($firstKinds | Select-Object -Unique).Count | Should -Be 2
    }

    It "続きの行を選んで Enter / クリックすると続きが出る。見出しは開閉する。行は対象外" {
        toggleFileGroup $script:big
        activateResultItem $script:big.MoreRow | Should -Be $true
        $script:big.Rows.Count | Should -Be 2000

        activateResultItem $script:big | Should -Be $true
        $script:big.IsExpanded | Should -Be $false
        activateResultItem $script:big.Rows[0] | Should -Be $false
    }

    It "見出しを選ぶと先頭の 1 件だけ作り、続きの行を選んでも行は無い" {
        $ui.ResultGrid.SelectedItem = $script:big
        (getCurrentHitRow).LineNumber | Should -Be 5000
        $script:big.Rows.Count | Should -Be 1

        toggleFileGroup $script:big
        $ui.ResultGrid.SelectedItem = $script:big.MoreRow
        $null -eq (getCurrentHitRow) | Should -Be $true
    }

    It "見出しを選んでコピーするときは、全件の行になる" {
        $ui.ResultGrid.SelectedItems = @($script:big)
        (getSelectedRows).Count | Should -Be 5000
    }

    It "全件の行を作った（コピー・並べ替えての出力）あとも、表に出す行は上限と続きの行のまま" {
        $ui.ResultGrid.SelectedItems = @($script:big)
        (getSelectedRows).Count | Should -Be 5000
        $script:big.Rows.Count | Should -Be 5000

        toggleFileGroup $script:big
        $script:resultItems.Count | Should -Be 1002
        $script:resultItems[1001].Text | Should -Be "続きの 1,000 件を表示（残り 4,000 件）"

        showMoreGroupRows $script:big
        $script:resultItems.Count | Should -Be 2002
        $script:resultItems[2001].Text | Should -Be "続きの 1,000 件を表示（残り 3,000 件）"

        $column = newSortColumn "LineNumber"
        $ui.ResultGrid.Columns.Add($column)
        sortResults $column
        $script:resultItems.Count | Should -Be 1002
        $script:big.Rows.Count | Should -Be 1000
        @($script:big.Rows[0..2] | ForEach-Object { $_.LineNumber }) -join "," | Should -Be "1,2,3"
    }

    It "開いたあとにコピーしても、続きの行の残りの件数は変わらない" {
        toggleFileGroup $script:big
        $ui.ResultGrid.SelectedItems = @($script:big)
        (getSelectedRows).Count | Should -Be 5000

        updateMoreRow $script:big
        $script:big.MoreRow.Text | Should -Be "続きの 1,000 件を表示（残り 4,000 件）"
        $script:resultItems.Count | Should -Be 1002
    }

    It "検索中に、開いているファイルにヒットが届くと、続きの行の残りの件数を更新する" {
        toggleFileGroup $script:big
        foreach ($n in 1..10) {
            [void](addHit "多.txt" "本文" "見積 追加$n" (6000 + $n))
        }

        flushResults

        $script:big.Rows.Count | Should -Be 1000
        $script:resultItems.Count | Should -Be 1002
        $script:resultItems[1001].Text | Should -Be "続きの 1,000 件を表示（残り 4,010 件）"
        $script:big.ShownCount | Should -Be 5010
    }

    It "最後の続きが少ないとき（200 件以下）は、表に 1 件ずつ足し、続きの行が消える" {
        foreach ($n in 1..1150) {
            $script:mid = addHit "中.txt" "本文" "見積 $n" $n
        }
        flushResults
        toggleFileGroup $script:mid
        $script:mid.Rows.Count | Should -Be 1000
        $before = $script:resultItems.Count

        showMoreGroupRows $script:mid

        $script:mid.Rows.Count | Should -Be 1150
        $script:resultItems.Count | Should -Be ($before + 150 - 1)
        $null -eq $script:mid.MoreRow | Should -Be $true
        $script:mid.MoreInView | Should -Be $false
        ($script:resultItems[$script:resultItems.Count - 1] -is [HitRow]) | Should -Be $true
    }
}

Describe "getExportHits" -Tag Unit {
    BeforeEach {
        resetResults
        [void](addHit "b.docx" "ページ001" "見積" 1)
        [void](addHit "b.docx" "ページ001" "見積" 2)
        [void](addHit "a.docx" "ページ001" "見積" 3)
        [void](addHit "c.xlsx" "4月" "`t見積" 4)
        flushResults
        $column = newSortColumn "Book"
        $ui.ResultGrid.Columns.Add($column)
        sortResults $column
    }

    It "<Name>" -ForEach @(
        @{ Name = "上限を超えていない・並べ替えている: 表の順"; Truncated = $false; Filter = ""; Sorted = $true; Expected = "3,1,2,4" }
        @{ Name = "上限を超えていない・並べ替えていない: 検索の順（行の部品を作らない）"; Truncated = $false; Filter = ""; Sorted = $false; Expected = "1,2,3,4" }
        @{ Name = "上限を超えていない・絞り込みあり: 検索の順で、合うファイルだけ"; Truncated = $false; Filter = "docx"; Sorted = $false; Expected = "1,2,3" }
        @{ Name = "上限を超えている: 並べ替えは当てず、検索の順（ファイルの見つかった順 → ファイルの中の順）"; Truncated = $true; Filter = ""; Expected = "1,2,3,4" }
        @{ Name = "上限を超えている: ファイル名の絞り込み（大文字・小文字を区別しない）"; Truncated = $true; Filter = "DOCX"; Expected = "1,2,3" }
        @{ Name = "上限を超えている: 合うファイルが無い"; Truncated = $true; Filter = "存在しない"; Expected = "" }
    ) {
        $hits = expandExportHits (getExportHits $Truncated $Filter ([bool]$Sorted))

        (@($hits | ForEach-Object { $_.LineNumber }) -join ",") | Should -Be $Expected
    }

    It "上限を超えているときは、行の部品（HitRow）を作らず、検索の素の値を返す" {
        $hits = expandExportHits (getExportHits $true "")

        $hits[0].GetType().Name | Should -Not -Be "HitRow"
        $hits[0].Book | Should -Be "b.docx"
    }

    It "画面のスレッドでは 1 件ずつの値を作らず、ファイルごとのまとまりと、書く順の番号（並べ替えているときだけ）を返す（<Name>）" -ForEach @(
        @{ Name = "並べ替えている"; Sorted = $true; Orders = "0|0,1|0" }
        @{ Name = "並べ替えていない"; Sorted = $false; Orders = "-|-|-" }
    ) {
        $parts = getExportHits $false "" $Sorted

        $parts.Count | Should -Be 3
        foreach ($part in $parts) {
            $part | Should -BeOfType [hashtable]
            , $part.Runs | Should -BeOfType [object[]]
        }
        (@($parts | ForEach-Object { if ($null -eq $_.Order) { "-" } else { $_.Order -join "," } }) -join "|") | Should -Be $Orders
    }
}

Describe "場所ごとのまとまりの取り込み" -Tag Unit {
    BeforeEach {
        resetResults
        # pumpSearch の取り込みと同じ（まとまりを見出しの Runs に足し、件数を足す）
        function addRun {
            param ([string]$book, [string]$location, [int[]]$lineNumbers, [string[]]$lines, [string]$relDir = "営業部\2024")
            $key = "C:\共有\$relDir\$book"
            $group = $null
            if (!$script:fileGroups.TryGetValue($key, [ref]$group)) {
                $group = newFileGroup $key $relDir $book
            }
            $group.RunStarts.Add($group.HitCount)
            $group.Runs.Add((newRun $relDir $book $location $lineNumbers $lines))
            $group.HitCount += $lines.Count
            [void]$group.AddLocation($location)
            addFileGroupLocation $group $book $location
            [void]$script:dirtyGroups.Add($group)
            $script:hitCount += $lines.Count
            return $group
        }
    }

    It "まとまりを取り込んでも見出しと行が同じ" {
        # 同じ元のファイルの 2 つの場所のまとまり → 見出し 1 つ・件数は合計・場所の表記は 2 つ・行はまだ作らない
        $group = addRun "見積.xlsx" "4月" @(1, 2) @("`t見積 山田", "`t見積 佐藤")
        [void](addRun "見積.xlsx" "5月" @(7) @("`t見積 鈴木"))

        flushResults

        @($script:resultItems).Count | Should -Be 1
        $script:resultItems[0] | Should -Be $group
        $group.HitCount | Should -Be 3
        $group.ShownCount | Should -Be 3
        $group.Runs.Count | Should -Be 2
        $group.Rows.Count | Should -Be 0
        $group.LocationText | Should -Be "[シート]4月 ほか 1 か所"
        $group.LocationPrefix | Should -Be "[シート]4月 ほか 1 か所 ・ "

        # 開くと、HitRow の値・Order・行の場所の表記が、1 件ずつ取り込んだときと同じ
        toggleFileGroup $group
        $runRows = @($group.Rows | ForEach-Object { "$($_.Book)|$($_.Location)|$($_.PlaceText)|$($_.LineNumber)|$($_.Line)|$($_.Order)" })
        resetResults
        $single = addHit "見積.xlsx" "4月" "`t見積 山田" 1
        [void](addHit "見積.xlsx" "4月" "`t見積 佐藤" 2)
        [void](addHit "見積.xlsx" "5月" "`t見積 鈴木" 7)
        flushResults
        toggleFileGroup $single
        $single.LocationPrefix | Should -Be "[シート]4月 ほか 1 か所 ・ "
        ($runRows -join ";") | Should -Be (@($single.Rows | ForEach-Object { "$($_.Book)|$($_.Location)|$($_.PlaceText)|$($_.LineNumber)|$($_.Line)|$($_.Order)" }) -join ";")
        ($runRows -join ";") | Should -BeLike "*|4月|*|1|*見積 山田|0;*|4月|*|2|*|1;*|5月|*|7|*|2"
    }

    It "開くと、行が値・順そのままに作られる" {
        $group = addRun "見積.xlsx" "4月" @(1, 2) @("`t見積 山田", "`t見積 佐藤")
        [void](addRun "見積.xlsx" "5月" @(7) @("`t見積 鈴木"))
        flushResults

        toggleFileGroup $group

        $group.Rows.Count | Should -Be 3
        (@($group.Rows | ForEach-Object { "$($_.Book)|$($_.Location)|$($_.LineNumber)|$($_.Line)|$($_.Order)" }) -join ";") |
            Should -Be "見積.xlsx|4月|1|`t見積 山田|0;見積.xlsx|4月|2|`t見積 佐藤|1;見積.xlsx|5月|7|`t見積 鈴木|2"
    }

    It "開いたあとに同じ元のファイルの次のまとまりが来ても、行に重複も欠けもなく Order は 0 からの連番<suffix>" -ForEach @(
        @{ suffix = ""; sort = $false }
        @{ suffix = "（並べ替えをはさむ）"; sort = $true }
    ) {
        $group = addRun "見積.xlsx" "4月" @(1, 2) @("`t見積 山田", "`t見積 佐藤")
        flushResults
        ensureRows $group
        $group.Rows.Count | Should -Be 2
        [void](addRun "見積.xlsx" "5月" @(7, 8) @("`t見積 鈴木", "`t見積 高橋"))
        if ($sort) {
            $column = newSortColumn "LineNumber"
            $ui.ResultGrid.Columns.Add($column)
            sortResults $column
        }

        flushResults
        ensureRows $group

        $group.HitCount | Should -Be 4
        $group.Rows.Count | Should -Be 4
        (@($group.Rows | ForEach-Object { $_.Order } | Sort-Object) -join ",") | Should -Be "0,1,2,3"
        (@($group.Rows | ForEach-Object { $_.LineNumber } | Sort-Object) -join ",") | Should -Be "1,2,7,8"
    }

    It "最後のまとまりまで行を作ったあと、同じまとまりに 1 件足されたら、次の ensureRows でその行だけを作る（抜けず、範囲の外を読まない）" {
        $group = addRun "見積.xlsx" "4月" @(1, 2) @("`t見積 山田", "`t見積 佐藤")
        flushResults
        ensureRows $group
        $first = @($group.Rows)
        # 検索中に、同じ場所の 1 件が最後のまとまりに足される（pumpSearch の取り込み）
        $group.Runs[0].LineNumbers.Add(3)
        $group.Runs[0].Lines.Add("`t見積 鈴木")
        $group.HitCount++

        ensureRows $group

        $group.Runs.Count | Should -Be 1
        $group.Rows.Count | Should -Be 3
        [object]::ReferenceEquals($group.Rows[0], $first[0]) | Should -BeTrue
        [object]::ReferenceEquals($group.Rows[1], $first[1]) | Should -BeTrue
        (@($group.Rows | ForEach-Object { "$($_.LineNumber):$($_.Order)" }) -join ",") | Should -Be "1:0,2:1,3:2"

        [void](addRun "見積.xlsx" "5月" @(7) @("`t見積 高橋"))
        ensureRows $group

        (@($group.Rows | ForEach-Object { "$($_.Location):$($_.LineNumber):$($_.Order)" }) -join ",") | Should -Be "4月:1:0,4月:2:1,4月:3:2,5月:7:3"
    }
}

Describe "pumpSearch（検索スレッドのヒットを見出しに取り込む）" -Tag Unit {
    BeforeAll {
        # 関数だけを search_session.ps1 から取り出す（ファイルは画面を作る処理を含むため、そのままは読み込まない）
        $tokens = $null
        $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$tokens, [ref]$errors)
        $definitions = $ast.FindAll({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in @("pumpSearch", "afterPumpSearch", "showSearchProgress") }, $true)
        foreach ($definition in $definitions) { . ([scriptblock]::Create($definition.Extent.Text)) }
        ${searchPumpMilliseconds} = 60000
        $script:searchService = [pscustomobject]@{}
        $script:searchService | Add-Member ScriptMethod IsRunning { return $true }

        function newQueuedHit {
            # 検索スレッドが返す 1 件ずつの形。RelPath は本文インデックスのファイル（1 つに元のファイルがいくつも入る）
            param ([string]$location, [int]$lineNumber, [string]$line, [string]$book = "見積.xlsx")
            return [pscustomobject]@{
                Root = "C:\tebunko\work\index"; RelPath = "営業部\2024\00001.tsv"; RelDir = "営業部\2024"
                FileName = "00001.tsv"; Book = $book; Location = $location; LineNumber = $lineNumber; Line = $line
            }
        }
    }

    BeforeEach {
        resetResults
        $script:pumpQueue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        $script:search = @{ TraceFirstRow = $true; Shared = @{ Queue = $script:pumpQueue; Total = 0; Stop = $false; Finished = $false } }
    }

    AfterAll {
        $script:search = $null
    }

    It "直前のまとまりと同じ Location の 1 件は、そのまとまりに足し、Runs.Count を増やさない" {
        $script:pumpQueue.Enqueue((newQueuedHit "4月" 1 "`t見積 山田"))
        $script:pumpQueue.Enqueue((newQueuedHit "4月" 2 "`t見積 佐藤"))
        $script:pumpQueue.Enqueue((newQueuedHit "5月" 7 "`t見積 鈴木"))
        $script:pumpQueue.Enqueue((newQueuedHit "4月" 9 "`t見積 高橋"))

        pumpSearch

        $group = $script:groupList[0]
        $script:groupList.Count | Should -Be 1
        $group.Runs.Count | Should -Be 3
        ($group.RunStarts -join ",") | Should -Be "0,2,3"
        ($group.Runs[0].LineNumbers -join ",") | Should -Be "1,2"
        $group.HitCount | Should -Be 4
        $script:hitCount | Should -Be 4
        $script:pumpQueue.IsEmpty | Should -BeTrue
    }

    It "同じ場所でも、本文インデックスのファイル（RelPath）が違う 1 件は、新しいまとまりにする（分けたファイルの塊をまたがない）" {
        $first = newQueuedHit "4月" 1 "`t見積 山田"
        $second = newQueuedHit "4月" 2 "`t見積 佐藤"
        $second.RelPath = "営業部\2024\00002.tsv"
        $script:pumpQueue.Enqueue($first)
        $script:pumpQueue.Enqueue($second)

        pumpSearch

        $group = $script:groupList[0]
        $group.Runs.Count | Should -Be 2
        ($group.RunStarts -join ",") | Should -Be "0,1"
        ensureRows $group
        (@($group.Rows | ForEach-Object { "$($_.LineNumber):$($_.RelPath)" }) -join ",") | Should -Be "1:$($first.RelPath),2:$($second.RelPath)"
    }

    It "同じ RelPath・同じ場所で Book だけ違う 2 件は、別の見出しにする" {
        $script:pumpQueue.Enqueue((newQueuedHit "Sheet1" 1 "`t見積 山田" "見積.xlsx"))
        $script:pumpQueue.Enqueue((newQueuedHit "Sheet1" 2 "`t見積 佐藤" "請求.xlsx"))

        pumpSearch

        $script:groupList.Count | Should -Be 2
        (@($script:groupList | ForEach-Object { "$($_.Book):$($_.HitCount):$($_.Runs.Count)" }) -join ",") | Should -Be "見積.xlsx:1:1,請求.xlsx:1:1"
        $script:hitCount | Should -Be 2
    }

    It "1 件ずつの形もまとまりも取り込め、開くと届いた順の行になる" {
        $script:pumpQueue.Enqueue((newQueuedHit "4月" 1 "`t見積 山田"))
        $run = newRun "営業部\2024" "見積.xlsx" "4月" @(5, 6) @("`t見積 佐藤", "`t見積 鈴木")
        $run.RelPath = "営業部\2024\00001.tsv"
        $run.FileName = "00001.tsv"
        $script:pumpQueue.Enqueue($run)
        $script:pumpQueue.Enqueue((newQueuedHit "4月" 8 "`t見積 高橋"))

        pumpSearch

        $group = $script:groupList[0]
        # まとまりはそのまま足す（直前と同じ場所でも、まとまりを組み直さない）。その後の 1 件は、届いたまとまりに足す
        $group.Runs.Count | Should -Be 2
        [object]::ReferenceEquals($group.Runs[1], $run) | Should -BeTrue
        ($group.RunStarts -join ",") | Should -Be "0,1"
        $group.HitCount | Should -Be 4
        ensureRows $group
        (@($group.Rows | ForEach-Object { "$($_.LineNumber):$($_.Order)" }) -join ",") | Should -Be "1:0,5:1,6:2,8:3"
    }
}

Describe "applySort（行を作らない並べ替え）" -Tag Unit {
    BeforeAll {
        $script:defaultTotalRowLimit = ${totalRowLimit}

        function addSortSample {
            # 1 件だけ・複数の場所・大文字と小文字だけが違う値・同じ値・ファイル名のヒット・種別の違う場所を混ぜる
            [void](addHit "c.xlsx" "売上" "`tb" 10)
            [void](addHit "c.xlsx" "売上" "`tA" 9)
            [void](addHit "c.xlsx" "仕入[図形]" "`tz" 1)
            [void](addHit "a.docx" "ページ002" "ABC" 3)
            [void](addHit "b.docx" "ページ002" "abc" 3)
            [void](addHit "名前.docx" "" "名前.docx" 0)
            [void](addHit "名前.docx" "ページ001" "m" 5)
            [void](addHit "だけ.xlsx" "" "だけ.xlsx" 0)
            [void](addHit "d.xlsx" "sheet1" "`tq" 2)
            [void](addHit "d.xlsx" "SHEET1" "`tq" 2)
            [void](addHit "d.xlsx" "Sheet1[コメント]" "`tQ" 1)
            flushResults
        }

        function getSortShape {
            # 見出しの順と、見出しごとのヒットの順（見つかった順の番号）を 1 つの文字列にする
            foreach ($group in $script:groupList) { ensureRows $group }
            return (@($script:groupList | ForEach-Object { "$($_.Order):" + (@($_.Rows | ForEach-Object { $_.Order }) -join ",") }) -join " / ")
        }

        function getExpectedSortShape {
            # 見本: 全部の行を作り、行の値で Sort-Object する（ファイルの順は、並べ替えた後の先頭の行の値）
            param ([string]$property, [bool]$descending)

            $value = @{ Expression = $property; Descending = $descending }
            $keys = if ($property -eq "Location") { @($value, @{ Expression = "LineNumber"; Descending = $descending }, "Order") } else { @($value, "Order") }
            $files = @(foreach ($group in $script:groupList) {
                ensureRows $group
                $rows = @($group.Rows | Sort-Object $keys)
                [pscustomobject]@{ Order = $group.Order; First = $rows[0].$property; Text = (@($rows | ForEach-Object { $_.Order }) -join ",") }
            })
            return (@($files | Sort-Object @{ Expression = "First"; Descending = $descending }, "Order" | ForEach-Object { "$($_.Order):$($_.Text)" }) -join " / ")
        }
    }

    AfterEach { $script:totalRowLimit = $script:defaultTotalRowLimit }

    It "<Property>（降順 <Desc>・合計の上限 <Limit>・行を先に作る <Made>）: 全部の行を作って並べるのと同じ順" -TestCases @(
        foreach ($property in "Location", "Kind", "Line", "LineNumber") {
            foreach ($desc in $false, $true) {
                @{ Property = $property; Desc = $desc; Limit = 5000; Made = $false }
                @{ Property = $property; Desc = $desc; Limit = 5000; Made = $true }
                @{ Property = $property; Desc = $desc; Limit = 3; Made = $false }
            }
        }
    ) {
        param ($Property, $Desc, $Limit, $Made)
        resetResults
        addSortSample
        $expected = getExpectedSortShape $Property $Desc
        resetResults
        addSortSample
        $script:totalRowLimit = $Limit
        if ($Made) { ensureAllRows }

        applySort $Property $Desc

        getSortShape | Should -Be $expected
    }

    It "元の順に戻す（<Property>・合計の上限 <Limit>・行を先に作る <Made>・並べ替えたあとに先頭だけ作る <Head>）: 並べ替える前と同じ順になる" -TestCases @(
        foreach ($property in "Location", "Kind", "Line") {
            foreach ($limit in 5000, 3) {
                @{ Property = $property; Limit = $limit; Made = $false; Head = $false }
                @{ Property = $property; Limit = $limit; Made = $false; Head = $true }
                @{ Property = $property; Limit = $limit; Made = $true; Head = $false }
            }
        }
    ) {
        param ($Property, $Limit, $Made, $Head)
        resetResults
        addSortSample
        $expected = getSortShape
        resetResults
        addSortSample
        $script:totalRowLimit = $Limit
        if ($Made) { ensureAllRows }
        applySort $Property $true
        if ($Head) { foreach ($group in $script:groupList) { ensureRows $group 1 } }

        applySort "Order" $false

        getSortShape | Should -Be $expected
    }

    It "元の順に戻すとき、閉じているファイルの行は作らない" {
        resetResults
        addSortSample
        applySort "Location" $true
        applySort "Order" $false
        ($script:groupList | ForEach-Object { $_.Rows.Count } | Measure-Object -Sum).Sum | Should -Be 0
    }

    It "検索中に元の順へ戻したあとに来たヒットは、見つかった順で後ろに付く" {
        resetResults
        [void](addHit "b.docx" "ページ002" "見積" 1)
        [void](addHit "b.docx" "ページ001" "見積" 2)
        flushResults
        toggleFileGroup $script:groupList[0]
        applySort "Location" $false
        applySort "Order" $false
        [void](addHit "b.docx" "ページ000" "見積" 3)
        [void](addHit "a.docx" "ページ001" "見積" 1)

        finishResults

        (getItemNames) -join "," | Should -Be "#b.docx,b.docx:1,b.docx:2,b.docx:3,#a.docx"
    }

    It "閉じているファイルの行は、合計が上限以下でも作らない" {
        resetResults
        addSortSample
        applySort "Location" $true
        ($script:groupList | ForEach-Object { $_.Rows.Count } | Measure-Object -Sum).Sum | Should -Be 0
    }

    It "並べ替えたあとに先頭の行だけ作り、別の列で並べ替えても、行が抜けず重ならない" {
        resetResults
        addSortSample
        $expected = getExpectedSortShape "Line" $false
        resetResults
        addSortSample
        applySort "Location" $true
        foreach ($group in $script:groupList) { ensureRows $group 1 }

        applySort "Line" $false

        getSortShape | Should -Be $expected
    }

    It "開いているファイルの選んだ行は、並べ替えても選んだまま" {
        resetResults
        addSortSample
        toggleFileGroup $script:groupList[0]
        $selected = $script:groupList[0].ShownRows[0]
        $ui.ResultGrid.SelectedItem = $selected

        applySort "Location" $true

        [object]::ReferenceEquals($ui.ResultGrid.SelectedItem, $selected) | Should -BeTrue
        $script:resultItems.Contains($selected) | Should -BeTrue

        applySort "Order" $false

        [object]::ReferenceEquals($ui.ResultGrid.SelectedItem, $selected) | Should -BeTrue
        $script:resultItems.Contains($selected) | Should -BeTrue
    }
}

Describe "getExportHits（並べ替え・上限内は、行を作らず表の順）" -Tag Unit {
    BeforeEach {
        resetResults
    }

    It "<Name>: 出力の順と中身が、行を作る経路（getViewRows）と同じ" -ForEach @(
        @{ Name = "場所・昇順"; Property = "Location"; Desc = $false; Filter = "" }
        @{ Name = "場所・降順"; Property = "Location"; Desc = $true; Filter = "" }
        @{ Name = "種別"; Property = "Kind"; Desc = $false; Filter = "" }
        @{ Name = "該当行・昇順"; Property = "Line"; Desc = $false; Filter = "" }
        @{ Name = "該当行・降順・絞り込みあり"; Property = "Line"; Desc = $true; Filter = "docx" }
    ) {
        foreach ($i in 1..4) { [void](addHit "b.docx" "ページ00$i" "見積$(5 - $i)" $i) }
        [void](addHit "a.docx" "ページ001" "請求" 7)
        [void](addHit "c.xlsx" "4月" "`t見積" 4)
        [void](addHit "c.xlsx" "3月" "合計" 2)
        flushResults
        $column = newSortColumn $Property
        $ui.ResultGrid.Columns.Add($column)
        if ($Desc) { $column.SortDirection = [System.ComponentModel.ListSortDirection]::Descending }
        $script:filterText = $Filter
        applySort $Property $Desc

        $hits = expandExportHits (getExportHits $false $Filter $true)
        $old = getViewRows

        $hits.Count | Should -Be $old.Count
        for ($i = 0; $i -lt $old.Count; $i++) {
            foreach ($name in "RelDir", "Book", "Location", "LineNumber", "Line") {
                $hits[$i].$name | Should -Be $old[$i].$name
            }
        }
    }

    It "ヒットが多いファイルと少ないファイルが混ざっても、同じ順で、行を作らない" {
        foreach ($i in 1..2500) { [void](addHit "big.docx" "ページ$("{0:D4}" -f (2501 - $i))" "語" $i) }
        [void](addHit "small.docx" "ページ002" "語" 1)
        [void](addHit "small.docx" "ページ001" "語" 2)
        flushResults
        $column = newSortColumn "Location"
        $ui.ResultGrid.Columns.Add($column)
        applySort "Location" $false
        $before = @($script:groupList | ForEach-Object { $_.Rows.Count })

        $hits = expandExportHits (getExportHits $false "" $true)

        @($script:groupList | ForEach-Object { $_.Rows.Count }) -join "," | Should -Be ($before -join ",")
        $hits.Count | Should -Be 2502
        $old = getViewRows
        (@($hits | ForEach-Object { "$($_.Book)/$($_.Location)/$($_.LineNumber)" }) -join "|") | Should -Be ((@($old | ForEach-Object { "$($_.Book)/$($_.Location)/$($_.LineNumber)" })) -join "|")
    }

    It "行が 1 件だけで hitOrder が無いファイルも出る" {
        [void](addHit "one.docx" "ページ001" "語" 1)
        flushResults
        $column = newSortColumn "Location"
        $ui.ResultGrid.Columns.Add($column)
        applySort "Location" $false

        @(expandExportHits (getExportHits $false "" $true)).Count | Should -Be 1
    }

    It "RelDir・Line が `$null の素のヒットでも、行の経路と同じく空として出る" {
        $group = addHit "n.docx" "ページ001" "x" 1
        $group.Runs[0].RelDir = $null
        $group.Runs[0].Lines[0] = $null
        flushResults
        $column = newSortColumn "Location"
        $ui.ResultGrid.Columns.Add($column)
        applySort "Location" $false

        $hit = @(expandExportHits (getExportHits $false "" $true))[0]
        $row = (getViewRows)[0]

        "$($hit.RelDir)" | Should -Be $row.RelDir
        "$($hit.Line)" | Should -Be $row.Line
    }
}

Describe "writeResultTrace（結果の表の処理の記録）" -Tag Io {
    AfterEach {
        initTrace ""
    }

    It "区分 result が切りなら、ほかの区分の控えがあってもファイルを作らない" {
        $workspace = [pscustomobject]@{ TraceDir = (Join-Path $TestDrive "trace_off") }
        initTrace "search"
        markTrace "search" "ほかの区分"
        markTrace "result" "切りの区分"
        writeResultTrace
        Test-Path -LiteralPath $workspace.TraceDir | Should -Be $false
    }

    It "区分 result が入りなら、控えを trace フォルダに書く" {
        $workspace = [pscustomobject]@{ TraceDir = (Join-Path $TestDrive "trace_on") }
        initTrace "result"
        markTrace "result" "並べ替え: 始め"
        writeResultTrace
        $files = @(Get-ChildItem -LiteralPath $workspace.TraceDir -Filter "*.tsv")
        $files.Count | Should -Be 1
        [System.IO.File]::ReadAllText($files[0].FullName) | Should -Match "result`t並べ替え: 始め"
    }
}
