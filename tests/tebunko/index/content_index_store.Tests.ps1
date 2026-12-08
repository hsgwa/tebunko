# 本文インデックスのファイルの書き出し（tebunko\index\content_index_store.ps1 の publishIndexFolders）のテスト。
# 書き出し待ちのフォルダの 1 つが失敗しても、ほかのフォルダの書き出しと状態ファイルが続くことを確かめる
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newPublishTree {
        # index\A・B・C の 3 つのフォルダに、TSV（元のファイルごとのフォルダ）を置く。書き出し待ちの表（フォルダ → 無くなった元のファイル名）を返す
        param ([string]$root)
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($name in "A", "B", "C") {
            newTsv "$root\index\$name\新規.xlsx\$(toIndexFileName "S")" @("$name の単価")
            $pending["$root\index\$name"] = @()
        }
        return $pending
    }

    function script:publishTree {
        param ($pending, [string]$root)
        return publishIndexFolders $pending "$root\index"
    }

    function script:moveBooksToMemory {
        # フォルダ folder の直下の元のファイルごとのフォルダ（<元のファイル名>\<場所>.tsv）を読み、本文のまとめにメモリで渡す形
        # （convertFolderToContentIndex の memoryBooks）にして返し、読んだフォルダを消す
        param ([string]$folder)
        $books = New-Object System.Collections.Generic.List[hashtable]
        foreach ($sub in [System.IO.Directory]::GetDirectories($folder)) {
            if (!(testIndexBookDir $sub)) { continue }
            $places = New-Object System.Collections.Generic.List[hashtable]
            foreach ($path in [System.IO.Directory]::GetFiles($sub, "*.tsv")) {
                $places.Add(@{ Place = (convertIndexFileNameToPlace ([System.IO.Path]::GetFileNameWithoutExtension($path))); Text = [System.IO.File]::ReadAllText($path) })
            }
            $books.Add(@{ Name = [System.IO.Path]::GetFileName($sub); Places = $places.ToArray() })
            [System.IO.Directory]::Delete($sub, $true)
        }
        return , $books.ToArray()
    }

    function script:getFileHash {
        param ([string]$path)
        return (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash
    }
}

Describe "publishIndexFolders: 1 つのフォルダが失敗しても残りを続ける" -Tag Io {
    BeforeEach {
        Mock writeIndexerLog {}
    }

    It "前の本文インデックスのファイルが壊れたフォルダ（<kind>）は何も書き換えずに飛ばし、ほかのフォルダは書き出して状態ファイルに入れる" -TestCases @(
        @{ kind = "版の違い" },
        @{ kind = "版なし" },
        @{ kind = "ファイル名の行に改行が無い" },
        @{ kind = "開けない" }
    ) {
        param ($kind)
        $root = Join-Path $TestDrive ("broken_" + [guid]::NewGuid().ToString("N"))
        $pending = newPublishTree $root
        $mark = [string]${contentIndexMark}
        $broken = "$root\index\B\content_index.xlsx.001.tsv"
        $text = switch ($kind) {
            "版の違い" { "$mark 版=1`n" }
            "版なし" { "壊れた中身`n" }
            "ファイル名の行に改行が無い" { "$mark 版=${contentIndexVersion}`n$mark ファイル名=古い.xlsx" }
            default { "$mark 版=${contentIndexVersion}`n" }
        }
        writeContentIndexFile $broken $text
        $before = getFileHash $broken
        # 開けないファイルは、ほかが共有なしで開いたままにして作る（C# の部品の道も PowerShell の道も、本物の読みで失敗する）
        $lock = $null
        if ($kind -eq "開けない") {
            $lock = [System.IO.File]::Open($broken, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
        }

        try {
            $result = publishTree $pending $root
        } finally {
            if ($null -ne $lock) { $lock.Dispose() }
        }

        $result.Count | Should -Be 2
        @($result.Skipped).Count | Should -Be 1
        $result.Skipped[0].Rel | Should -Be "B"
        $result.Skipped[0].Stage | Should -Be "インデックスの書き出し"
        @($result.Published | Sort-Object) | Should -Be @("$root\index\A", "$root\index\C")
        foreach ($name in "A", "C") {
            [System.IO.File]::Exists("$root\index\$name\content_index.xlsx.001.tsv") | Should -Be $true
            @([System.IO.Directory]::GetDirectories("$root\index\$name")).Count | Should -Be 0
        }
        getFileHash $broken | Should -Be $before
        [System.IO.Directory]::Exists("$root\index\B\新規.xlsx") | Should -Be $true
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { $text -like "*インデックスにまとめられなかったフォルダがあります（B）: インデックスの書き出し: *インデックスを作り直すと直ります" -and $color -eq "Yellow" }
    }
}

Describe "検索の上限（contentIndexSearchMaxBytes）を超える本文インデックスのファイルを作らない・直す" -Tag Io {
    BeforeAll {
        . "${scriptsDir}\tebunko\indexer\indexer_lib.ps1"

        function script:newBigBookTsv {
            # 上限（4KB に下げて使う）を超える元のファイルの TSV を作る
            param ([string]$dir)
            newTsv "$dir\$(toIndexFileName "S")" @(1..200 | ForEach-Object { "巨大な行の単価 $_ " + ("あ" * 20) })
        }

        function script:newOversizeContentIndexFile {
            # A.xlsx・B.xlsx を入れた、上限（4KB）を超える前の本文インデックスのファイルを dir に作る
            param ([string]$dir)
            $big = (1..200 | ForEach-Object { "巨大な行の単価 $_ " + ("あ" * 20) }) -join "`n"
            $books = @(
                @{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "小さい単価`n" }) }
                @{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = "$big`n" }) }
            )
            [System.IO.Directory]::CreateDirectory($dir) | Out-Null
            writeContentIndexFile "$dir\content_index.xlsx.001.tsv" (convertToContentIndexText $books)
        }
    }

    BeforeEach {
        Mock writeIndexerLog {}
    }

    It "(a) 上限を超える元のファイルは取り込みの失敗にせず、塊に分けて入れる。どのファイルも上限以下で、小さな元のファイルも分けた元のファイルも検索に出る" {
        ${contentIndexSearchMaxBytes} = 4KB
        ${contentIndexFileMaxBytes} = 2KB
        $workspace = newTestWorkspace @{} "$TestDrive\fit_ws"
        $tmpDir = "$TestDrive\fit_ws\tmp"
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        $pending["$($workspace.IndexDir)\営業"] = @()
        newTsv "$tmpDir\$(toIndexFileName "S")" @("小さい単価")
        publishTsv (getBookDir "営業\A.xlsx")
        Remove-Item -LiteralPath "$tmpDir\*" -Force
        newBigBookTsv $tmpDir
        { publishTsv (getBookDir "営業\B.xlsx") } | Should -Not -Throw

        $result = publishIndexFolders $pending $workspace.IndexDir
        @($result.Skipped).Count | Should -Be 0
        @($result.Requeued).Count | Should -Be 0
        $found = getContentIndexFiles @($workspace.IndexDir)
        foreach ($file in $found.ContentIndexFiles) { $file.Size | Should -BeLessOrEqual ${contentIndexSearchMaxBytes} }
        $search = searchContentIndex "単価" $found.ContentIndexFiles $true
        @($search.Hits | Where-Object { $_.Book -eq "A.xlsx" }).Count | Should -Be 1
        @($search.Hits | Where-Object { $_.Book -eq "B.xlsx" }).Count | Should -Be 200
        @($search.Skipped).Count | Should -Be 0
        $last = @($search.Hits | Where-Object { $_.Book -eq "B.xlsx" -and $_.Line -like "*単価 150 *" })
        $last.Count | Should -Be 1
        $last[0].LineNumber | Should -Be 150
    }

    It "(a) 1 行がそれだけで上限を超える元のファイルだけは、取り込みの失敗にする（同じフォルダの小さな元のファイルは検索に出る）" {
        ${contentIndexSearchMaxBytes} = 4KB
        ${contentIndexFileMaxBytes} = 2KB
        $workspace = newTestWorkspace @{} "$TestDrive\fit_ws_line"
        $tmpDir = "$TestDrive\fit_ws_line\tmp"
        newTsv "$tmpDir\$(toIndexFileName "S")" @("前の行", ("あ" * 3000), "後の行")
        $caught = $null
        try { publishTsv (getBookDir "営業\B.xlsx") } catch { $caught = $_.Exception.Message }
        $caught | Should -Be "ファイルの文字が多すぎるため更新できません（上限 64 MB）。"
        [System.IO.Directory]::Exists("$($workspace.IndexDir)\営業\B.xlsx") | Should -Be $false
    }

    It "分けた元のファイルを小さくして取り込み直すと、分けた塊のファイルは消え、版 2 のファイルに戻る。無くなったときも塊をすべて外す" {
        ${contentIndexSearchMaxBytes} = 4KB
        ${contentIndexFileMaxBytes} = 2KB
        $dir = Join-Path $TestDrive "split_again\営業"
        newTsv "$dir\A.xlsx\$(toIndexFileName "S")" @("小さい単価")
        newBigBookTsv "$dir\B.xlsx"
        [void](convertFolderToContentIndex $dir $dir @() $true)
        $files = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.*.tsv" | Sort-Object Name)
        $files.Count | Should -BeGreaterThan 2
        $versions = @($files | ForEach-Object { getContentIndexTextVersion (readContentIndexText $_.FullName) })
        $versions[0] | Should -Be 2
        @($versions | Select-Object -Skip 1 | Select-Object -Unique) | Should -Be @(3)

        newTsv "$dir\B.xlsx\$(toIndexFileName "S")" @("小さくなった単価")
        [void](convertFolderToContentIndex $dir $dir @() $true)
        $after = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.*.tsv")
        $after.Count | Should -Be 1
        getContentIndexTextVersion (readContentIndexText $after[0].FullName) | Should -Be 2
        (readContentIndexText $after[0].FullName) | Should -BeLike "*小さくなった単価*"

        newBigBookTsv "$dir\B.xlsx"
        [void](convertFolderToContentIndex $dir $dir @() $true)
        @(Get-ChildItem -LiteralPath $dir -Filter "content_index.*.tsv").Count | Should -BeGreaterThan 2
        [void](convertFolderToContentIndex $dir $dir @("B.xlsx") $false)
        $final = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.*.tsv")
        $final.Count | Should -Be 1
        (readContentIndexText $final[0].FullName) | Should -Not -BeLike "*巨大な行*"
    }

    It "readContentIndexLinesAcrossParts: 塊の切れ目をまたぐ行・続きの塊の途中の行を、場所の中の通しの番号で返す。分けていないファイルは readContentIndexLines と同じ" {
        ${contentIndexSearchMaxBytes} = 4KB
        ${contentIndexFileMaxBytes} = 2KB
        $dir = Join-Path $TestDrive "split_lines\営業"
        newTsv "$dir\A.xlsx\$(toIndexFileName "S")" @("小さい単価")
        newBigBookTsv "$dir\B.xlsx"
        [void](convertFolderToContentIndex $dir $dir @() $true)
        $files = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.xlsx.*.tsv" | Sort-Object Name)
        $second = $files[2].FullName
        $secondFirst = (readContentIndexPlaces (readContentIndexText $second))[0].FirstLine
        $secondFirst | Should -BeGreaterThan 1

        # 2 つ目の塊の最初の行の前後（前の塊にまたがる）
        $around = readContentIndexLinesAcrossParts $second "B.xlsx" "S" ($secondFirst - 3) 6
        @($around.Rows | ForEach-Object { $_.LineNumber }) | Should -Be @(($secondFirst - 3)..($secondFirst + 2))
        $around.Rows[0].Line | Should -BeLike "巨大な行の単価 $($secondFirst - 3) *"
        $around.Rows[5].Line | Should -BeLike "巨大な行の単価 $($secondFirst + 2) *"
        $around.End | Should -Be $false

        # 3 つ目以降へ続けて読み、場所の終わりでは End になる
        $tail = readContentIndexLinesAcrossParts $second "B.xlsx" "S" 190 50
        @($tail.Rows | ForEach-Object { $_.LineNumber }) | Should -Be @(190..200)
        $tail.End | Should -Be $true

        # 控え（Marks）を渡して続けて読んでも同じ
        $again = readContentIndexLinesAcrossParts $second "B.xlsx" "S" ($secondFirst - 3) 6 $null $tail.Marks
        @($again.Rows | ForEach-Object { $_.LineNumber }) | Should -Be @(($secondFirst - 3)..($secondFirst + 2))

        # 分けていないファイル
        $small = readContentIndexLinesAcrossParts $files[0].FullName "A.xlsx" "S" 1 5
        @($small.Rows | ForEach-Object { $_.LineNumber }) | Should -Be @(1)
        $small.End | Should -Be $true
    }

    It "(b) 上限を超える前の本文インデックスのファイルがあるフォルダは、書き出しが失敗せず、ファイルを外して中の元のファイルを取り込み直しにする" {
        ${contentIndexSearchMaxBytes} = 4KB
        $root = "$TestDrive\fit_b"
        newOversizeContentIndexFile "$root\index\営業"
        newTsv "$root\index\営業\C.xlsx\$(toIndexFileName "S")" @("新しい単価")
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        $pending["$root\index\営業"] = @()

        $result = publishIndexFolders $pending "$root\index"

        @($result.Skipped).Count | Should -Be 0
        $result.Count | Should -Be 1
        @($result.Requeued | Sort-Object) | Should -Be @("営業\A.xlsx", "営業\B.xlsx")
        $files = @(findContentIndexFiles "$root\index")
        $files.Count | Should -Be 1
        $files[0].Size | Should -BeLessOrEqual ${contentIndexSearchMaxBytes}
        $search = searchContentIndex "新しい単価" (getContentIndexFiles @("$root\index")).ContentIndexFiles $true
        @($search.Hits).Count | Should -Be 1
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { $text -like "*大きすぎるインデックスのファイルを外しました（営業\content_index.xlsx.001.tsv）。中の 2 件は次の更新で取り込み直します" -and $color -eq "Yellow" }
    }

    It "(b) この回に入れ替える元のファイルは、上限超えのファイルを外しても取り込み直しにしない" {
        ${contentIndexSearchMaxBytes} = 4KB
        $root = "$TestDrive\fit_b2"
        newOversizeContentIndexFile "$root\index\営業"
        newTsv "$root\index\営業\A.xlsx\$(toIndexFileName "S")" @("入れ替えた単価")
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        $pending["$root\index\営業"] = @("B.xlsx")

        $result = publishIndexFolders $pending "$root\index"

        @($result.Requeued) | Should -Be @()
        $search = searchContentIndex "入れ替えた単価" (getContentIndexFiles @("$root\index")).ContentIndexFiles $true
        @($search.Hits | Where-Object { $_.Book -eq "A.xlsx" }).Count | Should -Be 1
    }

    It "(c) 新しく入れる元のファイルが 1 つで上限を超えるときは、入れずに取り込み直しにし、前のコピーも外す" {
        ${contentIndexSearchMaxBytes} = 4KB
        $dir = Join-Path $TestDrive "fit_c\営業"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        writeContentIndexFile "$dir\content_index.xlsx.001.tsv" (convertToContentIndexText @(@{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = "前の中身`n" }) }))
        newBigBookTsv "$dir\B.xlsx"
        newTsv "$dir\A.xlsx\$(toIndexFileName "S")" @("小さい単価")

        $result = convertFolderToContentIndex $dir $dir @() $true

        @($result.Requeued) | Should -Be @("B.xlsx")
        $result.Books | Should -Be 1
        $text = readContentIndexText "$dir\content_index.xlsx.001.tsv"
        $text | Should -BeLike "*小さい単価*"
        $text | Should -Not -BeLike "*前の中身*"
        $text | Should -Not -BeLike "*巨大な行*"
        (measureContentIndexPartBytes @(@{ Block = $text })) | Should -BeLessThan 4KB
    }

    It "上限を超える前のファイルは、丸ごとは読まない" {
        $dir = Join-Path $TestDrive "bigfile\営業"
        newTsv "$dir\A.xlsx\$(toIndexFileName "S")" @("A の単価")
        $old = "$dir\content_index.xlsx.001.tsv"
        writeContentIndexFile $old (convertToContentIndexText @(@{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = ("前の中身`n" * 300) }) }))
        Mock readContentIndexText { throw "読んではいけない" }
        ${contentIndexSearchMaxBytes} = 1KB

        $result = convertFolderToContentIndex $dir $dir

        @($result.Requeued) | Should -Be @("B.xlsx")
        Should -Invoke readContentIndexText -Times 0 -Exactly -Scope It
    }

    It "readPreviousContentIndexParts / getOversizeRequeueNames: 上限以下のファイルは読んで Parts に入れ、上限を超えるファイルは名前だけを読んで、keep に無い元のファイルを取り込み直し・ファイルを消す対象にする" {
        ${contentIndexSearchMaxBytes} = 4KB
        $dir = "$TestDrive\fit_prev"
        newOversizeContentIndexFile $dir
        writeContentIndexFile "$dir\content_index.docx.001.tsv" (convertToContentIndexText @(@{ Name = "D.docx"; Places = @(@{ Place = "ページ001"; Text = "x`n" }) }))
        $keep = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        [void]$keep.Add("a.xlsx")

        $previous = readPreviousContentIndexParts $dir $keep

        @($previous.Parts).Count | Should -Be 1
        @($previous.Parts)[0].Extension | Should -Be "docx"
        @($previous.Requeue) | Should -Be @("B.xlsx")
        @($previous.Remove) | Should -Be @("content_index.xlsx.001.tsv")
        @($previous.Dropped).Count | Should -Be 1
        $previous.Dropped[0].Count | Should -Be 1
        (getOversizeRequeueNames "$dir\content_index.xlsx.001.tsv" $keep) | Should -Be @("B.xlsx")
    }

    It "readNewContentIndexBooks: 1 つで上限を超える元のファイルは TooLarge に分け、小さいものはまとまりにして TSV の数を数える" {
        ${contentIndexSearchMaxBytes} = 4KB
        $dir = "$TestDrive\fit_new"
        newTsv "$dir\A.xlsx\$(toIndexFileName "S")" @("小さい単価")
        newBigBookTsv "$dir\B.xlsx"

        $new = readNewContentIndexBooks (getIndexFolderBooks $dir)

        @($new.Books | ForEach-Object { $_.Name }) | Should -Be @("A.xlsx")
        @($new.TooLarge) | Should -Be @("B.xlsx")
        $new.Tsv | Should -Be 2
    }

    It "findOversizeContentIndexFolders: 上限を超える本文インデックスのファイルがあるフォルダだけを返す" {
        ${contentIndexSearchMaxBytes} = 4KB
        $root = "$TestDrive\fit_find"
        newOversizeContentIndexFile "$root\営業"
        [System.IO.Directory]::CreateDirectory("$root\総務") | Out-Null
        writeContentIndexFile "$root\総務\content_index.xlsx.001.tsv" (convertToContentIndexText @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "x`n" }) }))
        @(findOversizeContentIndexFolders $root) | Should -Be @("$root\営業")
    }

    It "assertContentIndexBookFits: 1 行がそれだけで上限を超えるときだけ落ちる。大きさの数え方は書き出す本文インデックスのファイルと同じ（上限ちょうどは通り、1 バイト少ないと落ちる）" {
        $dir = "$TestDrive\fit_exact"
        newTsv "$dir\$(toIndexFileName "S")" @("単価 1")
        $text = [System.IO.File]::ReadAllText("$dir\$(toIndexFileName "S")")
        $exact = measureContentIndexPartBytes @(@{ Block = (convertBookToContentIndexBlock @{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = $text }) }) })
        { assertContentIndexBookFits $dir "A.xlsx" $exact } | Should -Not -Throw
        { assertContentIndexBookFits $dir "A.xlsx" ($exact - 2) } | Should -Throw "ファイルの文字が多すぎるため更新できません（上限 64 MB）。"
    }
}

Describe "publishIndexFolders: 書き終えたフォルダ（Published）" -Tag Io {
    BeforeEach {
        Mock writeIndexerLog {}
    }

    It "置き場の外を指すリンクのフォルダは飛ばし、Published に入れない" {
        $root = Join-Path $TestDrive "linked"
        $outside = Join-Path $TestDrive "linked_outside"
        newTsv "$root\index\A\新規.xlsx\$(toIndexFileName "S")" @("A の単価")
        newTsv "$outside\新規.xlsx\$(toIndexFileName "S")" @("外の単価")
        if (!(newTestJunction "$root\index\L" $outside)) {
            Set-ItResult -Skipped -Because "ジャンクションを作れない"
            return
        }
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        $pending["$root\index\A"] = @()
        $pending["$root\index\L"] = @()

        $result = publishTree $pending $root

        @($result.Published) | Should -Be @("$root\index\A")
    }

    It "書き出すフォルダが無ければ、Published は空" {
        $root = Join-Path $TestDrive "nothing"
        $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'

        $result = publishTree $pending $root

        @($result.Published).Count | Should -Be 0
    }
}

Describe "名前がハイフン・全角半角・かな・アクセントなどだけ違う元のファイルを、別のファイルとしてまとめる" -Tag Io {
    BeforeAll {
        function script:readPlaceList {
            # 本文インデックスのファイルの場所を「元のファイル名|場所」の並びで返す
            param ([string]$path)
            $places = readContentIndexPlaces (readContentIndexText $path)
            return @($places | ForEach-Object { "$($_.Book)|$($_.Location)" })
        }

        function script:readBookNames {
            # 本文インデックスのファイルに書かれた元のファイル名を、書かれた順に返す
            param ([string]$path)
            $books = splitContentIndexTextByBook (readContentIndexText $path)
            return @($books | ForEach-Object { $_.Name })
        }
    }

    It "<case>: どちらの元のファイルのシートも本文インデックスのファイルに入り、元のファイルごとに 1 つのまとまりになる" -TestCases @(
        @{ case = "ハイフン"; first = "a-b.xlsx"; second = "ab.xlsx" },
        @{ case = "ソフトハイフン"; first = "ab.xlsx"; second = "a$([char]0xAD)b.xlsx" },
        @{ case = "全角半角"; first = "A1.xlsx"; second = "$([char]0xFF21)$([char]0xFF11).xlsx" },
        @{ case = "ひらがなとカタカナ"; first = "あ.xlsx"; second = "ア.xlsx" },
        @{ case = "アクセント"; first = "e.xlsx"; second = "$([char]0xE9).xlsx" }
    ) {
        param ($case, $first, $second)
        $dir = Join-Path $TestDrive ("collide_" + [guid]::NewGuid().ToString("N"))
        newTsv "$dir\$first\$(toIndexFileName "A")" @("一の単価")
        newTsv "$dir\$first\$(toIndexFileName "B")" @("二の単価")
        newTsv "$dir\$second\$(toIndexFileName "A")" @("三の単価")
        newTsv "$dir\$second\$(toIndexFileName "C")" @("四の単価")

        $books = getIndexFolderBooks $dir
        $result = updateFolderContentIndex $dir

        @($books | ForEach-Object { $_.Name }).Count | Should -Be 2
        $result.Books | Should -Be 2
        $path = "$dir\content_index.xlsx.001.tsv"
        $places = readPlaceList $path
        $places.Count | Should -Be 4
        # -Contain はカルチャの比べなので、文字コードの並びで比べる
        convertToCharCodes @($places | Sort-Object { convertToCharCodes $_ }) |
            Should -Be (convertToCharCodes @("$first|A", "$first|B", "$second|A", "$second|C" | Sort-Object { convertToCharCodes $_ }))
        # 元のファイルのまとまりは 1 つずつ（場所が混ざって同じ名前のまとまりが 2 つにならない）
        $names = @(splitContentIndexTextByBook (readContentIndexText $path) | ForEach-Object { $_.Name })
        $names.Count | Should -Be 2
        [string]::Equals($names[0], $names[1], [System.StringComparison]::Ordinal) | Should -Be $false
        @([System.IO.Directory]::GetDirectories($dir)).Count | Should -Be 0
    }

    It "ふつうの名前の並びは前と同じ（元のファイルの名前の順、元のファイルの中は場所の順。現在のカルチャ・大文字と小文字を区別しない）" {
        $dir = Join-Path $TestDrive "collide_order"
        foreach ($name in "b.xlsx", "A.xlsx", "あ.xlsx", "a1.xlsx") {
            foreach ($place in "S2", "s1") { newTsv "$dir\$name\$(toIndexFileName $place)" @("$name $place") }
        }

        $books = getIndexFolderBooks $dir

        @($books | ForEach-Object { $_.Name }) | Should -Be @("A.xlsx", "a1.xlsx", "b.xlsx", "あ.xlsx")
        foreach ($book in $books) {
            @($book.Places | ForEach-Object { $_.Place }) | Should -Be @("s1", "S2")
        }
    }

    It "<case>: カルチャの比べで同じになる名前は、本文インデックスのファイルに序数の順で書く" -TestCases @(
        @{ case = "ソフトハイフン"; names = @("ab.xlsx", "a$([char]0xAD)b.xlsx") },
        @{ case = "ß と ss"; names = @("strasse.xlsx", "stra$([char]0xDF)e.xlsx") },
        @{ case = "NFD と NFC"; names = @("e$([char]0x301).xlsx", "$([char]0xE9).xlsx") }
    ) {
        param ($case, $names)
        # 前提: 現在のカルチャの比べで同じ。names は序数の順
        [System.StringComparer]::CurrentCultureIgnoreCase.Compare($names[0], $names[1]) | Should -Be 0
        [string]::CompareOrdinal($names[0], $names[1]) | Should -BeLessThan 0
        $dir = Join-Path $TestDrive ("same_" + [guid]::NewGuid().ToString("N"))
        foreach ($name in $names) { newTsv "$dir\$name\$(toIndexFileName "S")" @("$name の単価") }

        [void](updateFolderContentIndex $dir)

        convertToCharCodes (readBookNames "$dir\content_index.xlsx.001.tsv") | Should -Be (convertToCharCodes $names)
    }
}

Describe "メモリで渡した元のファイルの本文（PowerShell の道）" -Tag Io {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        setNativeCoreEnabled $false
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "置き場の TSV のときと同じ本文インデックスのファイルと戻り値になる（前の本文インデックスとまぜる・外す）" {
        $results = @{}
        foreach ($way in "disk", "memory") {
            $dir = Join-Path $TestDrive "memory_same\$way"
            newTsv "$dir\前.xlsx\$(toIndexFileName "S")" @("前の単価")
            newTsv "$dir\外す.docx\$(toIndexFileName "ページ001")" @("外す")
            [void](convertFolderToContentIndex $dir $dir @() $true)
            newTsv "$dir\見積.xlsx\$(toIndexFileName "S")" @("品名`t数量", "鉛筆`t3")
            newTsv "$dir\見積.xlsx\$(toIndexFileName "売上[図形]")" @("B2`t注意")
            newTsv "$dir\報告.docx\$(toIndexFileName "ページ001")" @("本文")
            newTsv "$dir\前.xlsx\$(toIndexFileName "S")" @("入れ替えた単価")
            $memory = if ($way -eq "memory") { moveBooksToMemory $dir } else { $null }
            $result = convertFolderToContentIndex $dir $dir @("外す.docx") $true ${contentIndexFileMaxBytes} $memory
            $files = [ordered]@{}
            foreach ($path in @([System.IO.Directory]::GetFiles($dir, "*", [System.IO.SearchOption]::AllDirectories) | Sort-Object)) {
                $files[$path.Substring($dir.Length)] = [System.IO.File]::ReadAllText($path)
            }
            $results[$way] = @{ Result = $result; Files = $files }
        }
        $results.memory.Files.Keys -join "|" | Should -BeExactly ($results.disk.Files.Keys -join "|")
        foreach ($name in $results.disk.Files.Keys) { $results.memory.Files[$name] | Should -BeExactly $results.disk.Files[$name] }
        foreach ($key in @("Books", "Tsv", "Chars", "Files", "Written")) {
            $results.memory.Result[$key] | Should -Be $results.disk.Result[$key] -Because $key
        }
        $results.memory.Result.Tsv | Should -Be 4
    }

    It "publishIndexFolders は、フォルダごとのメモリの本文（memory）を渡し、無いフォルダは置き場の TSV だけでまとめる" {
        $root = Join-Path $TestDrive "memory_publish"
        $pending = newPublishTree $root
        $memory = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $memory["$root\index\A"] = @(@{ Name = "メモリ.xlsx"; Places = @(@{ Place = "S"; Text = "メモリの単価`r`n" }) })
        $result = publishIndexFolders $pending "$root\index" $memory
        $result.Count | Should -Be 3
        $a = readContentIndexText "$root\index\A\$(getContentIndexFileName "xlsx" 1)"
        $a | Should -Match "メモリの単価"
        $a | Should -Match "A の単価"
        readContentIndexText "$root\index\B\$(getContentIndexFileName "xlsx" 1)" | Should -Not -Match "メモリの単価"
    }
}

Describe "readContentIndexBookNamesStreaming" -Tag Io {
    BeforeAll {
        function script:writeUtf16 {
            param ([string]$path, [string]$text)
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            [System.IO.File]::WriteAllText($path, $text, [System.Text.Encoding]::Unicode)
        }
        $script:rs = [string][char]0x1E
    }

    It "複数の元のファイルの名前を順に返す（版の行・場所の行・本文は名前にしない。% で符号化した値は戻す）" {
        $text = "$rs 版=2`n$rs ファイル名=A社.xlsx`n$rs シート=Sheet1`n本文`n$rs ファイル名=見積%25B.xlsx`r`n本文2`n"
        writeUtf16 "$TestDrive\names\ok.tsv" $text

        $names = readContentIndexBookNamesStreaming "$TestDrive\names\ok.tsv"

        ($names -join "|") | Should -Be "A社.xlsx|見積%B.xlsx"
    }

    It "版の行だけなら空の配列" {
        writeUtf16 "$TestDrive\names\only.tsv" "$rs 版=2`n"
        $names = readContentIndexBookNamesStreaming "$TestDrive\names\only.tsv"
        @($names).Count | Should -Be 0
    }

    It "行の長さの上限を超える行は飛ばし、その行の続きを次の名前と取り違えない（読み込みの区切りをまたぐ長い行も同じ）" {
        $long = "あ" * 100000
        $text = "$rs ファイル名=前.xlsx`n$rs ファイル名=$long`n$long`n$rs ファイル名=後.xlsx`n"
        writeUtf16 "$TestDrive\names\long.tsv" $text

        $names = readContentIndexBookNamesStreaming "$TestDrive\names\long.tsv" 1000

        ($names -join "|") | Should -Be "前.xlsx|後.xlsx"
    }

    It "最後の行に改行が無くても読む。読めないファイルは空の配列" {
        writeUtf16 "$TestDrive\names\last.tsv" "$rs ファイル名=最後.xlsx"
        ((readContentIndexBookNamesStreaming "$TestDrive\names\last.tsv") -join "|") | Should -Be "最後.xlsx"
        $none = readContentIndexBookNamesStreaming "$TestDrive\names\none.tsv"
        @($none).Count | Should -Be 0
    }
}

Describe "分けた塊のファイルの部品（writeContentIndexPart・readContentIndexHeadPlace・getContentIndexSplitChain）" -Tag Io {
    BeforeAll {
        function script:newSplitFolder {
            # 約 4KB の元のファイルを 2KB の塊に分けた本文インデックスのファイルを作り、フォルダを返す
            param ([string]$name)
            ${contentIndexSearchMaxBytes} = 3KB
            ${contentIndexFileMaxBytes} = 2KB
            $dir = Join-Path $TestDrive $name
            newTsv "$dir\A.csv\$(toIndexFileName "S")" @("小さい")
            newTsv "$dir\B.csv\$(toIndexFileName "S")" @(1..80 | ForEach-Object { "行 $_ " + ("あ" * 20) })
            [void](convertFolderToContentIndex $dir $dir @() $true)
            return $dir
        }
    }

    It "writeContentIndexPart: 書き直しが要るときは part の版で書いて中身を返し、要らないときは書かずに前の中身を返す" {
        $dir = Join-Path $TestDrive "part_write"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $part = @{ Extension = "csv"; Part = 2; Books = @(@{ Name = "B.csv"; Block = ("$([char]0x1E) ファイル名=B.csv`n") }); Changed = $true; Version = ${contentIndexSplitVersion} }

        $text = writeContentIndexPart $part $dir @{}

        $text | Should -BeLike "$([char]0x1E) 版=3`n*"
        (readContentIndexText "$dir\content_index.csv.002.tsv") | Should -BeExactly $text
        $part.Changed = $false
        writeContentIndexPart $part $dir @{ "content_index.csv.002.tsv" = "前の中身" } | Should -BeExactly "前の中身"
    }

    It "readContentIndexHeadPlace: 分けた塊のファイルは Split と最初の場所（開始行つき）を返し、分けないファイルは Split が偽、読めなければ null" {
        $dir = newSplitFolder "head_place"
        $files = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.csv.*.tsv" | Sort-Object Name)

        (readContentIndexHeadPlace $files[0].FullName).Split | Should -Be $false
        $second = readContentIndexHeadPlace $files[2].FullName
        $second.Split | Should -Be $true
        $second.Place.Book | Should -Be "B.csv"
        $second.Place.FirstLine | Should -BeGreaterThan 1
        readContentIndexHeadPlace "$dir\無い.tsv" | Should -BeNullOrEmpty
    }

    It "readContentIndexHeadPlace: 頭の場所が開いてよい名前でない元のファイル（<Head>）のときは、後ろの場所を最初の場所にしない" -ForEach @(
        @{ Head = "evil.hta"; Expected = $null }
        @{ Head = "c:d.csv"; Expected = $null }
        @{ Head = "B.csv"; Expected = "B.csv" }
    ) {
        $dir = Join-Path $TestDrive "head_place_skip"
        [void][System.IO.Directory]::CreateDirectory($dir)
        $rs = [string][char]0x1E
        $path = Join-Path $dir "content_index.csv.002.tsv"
        writeContentIndexFile $path ((@("$rs 版=3", "$rs ファイル名=$Head", "$rs 部分=本文", "$rs 開始行=5", "x", "$rs ファイル名=B.csv", "$rs 部分=本文", "$rs 開始行=9", "y") -join "`n") + "`n")

        $result = readContentIndexHeadPlace $path

        $result.Split | Should -Be $true
        if ($null -eq $Expected) { $result.Place | Should -BeNullOrEmpty } else { $result.Place.Book | Should -Be $Expected; $result.Place.FirstLine | Should -Be 5 }
    }

    It "readContentIndexHeadPlace: 頭の場所の名前の行が改行なしで末尾にあっても、その場所を返す" {
        $dir = Join-Path $TestDrive "head_place_end"
        [void][System.IO.Directory]::CreateDirectory($dir)
        $rs = [string][char]0x1E
        $path = Join-Path $dir "content_index.csv.002.tsv"
        writeContentIndexFile $path ((@("$rs 版=3", "$rs ファイル名=B.csv", "$rs 部分=本文") -join "`n"))

        $result = readContentIndexHeadPlace $path

        $result.Split | Should -Be $true
        $result.Place.Book | Should -Be "B.csv"
    }

    It "getContentIndexSplitChain: 同じ場所の塊のファイルを、場所の中の位置の順に返す。先頭の場所が違うときは、そのファイルだけ" {
        $dir = newSplitFolder "split_chain"
        $files = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.csv.*.tsv" | Sort-Object Name)
        $head = readContentIndexHeadPlace $files[2].FullName

        $chain = getContentIndexSplitChain $files[2].FullName "B.csv" "S" $head

        $chain.Count | Should -Be ($files.Count - 1)
        @($chain | ForEach-Object { $_.FirstLine }) | Should -Be @($chain | ForEach-Object { $_.FirstLine } | Sort-Object)
        $chain[0].FirstLine | Should -Be 1
        $other = getContentIndexSplitChain $files[2].FullName "A.csv" "S" $head
        @($other).Count | Should -Be 1
        $other[0].Path | Should -Be $files[2].FullName
    }

    It "getContentIndexSplitChain: 名前がソフトハイフンだけ違う元のファイルの塊は、同じ鎖に入れない" {
        ${contentIndexSearchMaxBytes} = 3KB
        ${contentIndexFileMaxBytes} = 2KB
        $soft = "a$([char]0xAD)b.csv"
        $dir = Join-Path $TestDrive "split_chain_soft"
        foreach ($name in "ab.csv", $soft) {
            newTsv "$dir\$name\$(toIndexFileName "S")" @(1..80 | ForEach-Object { "$name 行 $_ " + ("あ" * 20) })
        }
        [void](convertFolderToContentIndex $dir $dir @() $true)
        $files = @(Get-ChildItem -LiteralPath $dir -Filter "content_index.csv.*.tsv" | Sort-Object Name)
        $own = @($files | Where-Object { [string]::Equals((readContentIndexHeadPlace $_.FullName).Place.Book, $soft, [System.StringComparison]::Ordinal) })
        $own.Count | Should -BeGreaterThan 1
        $files.Count | Should -BeGreaterThan $own.Count

        $chain = getContentIndexSplitChain $own[0].FullName $soft "S" (readContentIndexHeadPlace $own[0].FullName)

        @($chain | ForEach-Object { $_.Path } | Sort-Object) | Should -Be @($own | ForEach-Object { $_.FullName } | Sort-Object)
    }

    It "findContentIndexBookHead: 元のファイル（<Book>）の最初の場所の、本文インデックスのファイルと場所を返す。無ければ null" -ForEach @(
        @{ Book = "A.csv"; Part = 1; Found = $true }
        @{ Book = "B.csv"; Part = 0; Found = $true }
        @{ Book = "無い.csv"; Part = 0; Found = $false }
        @{ Book = "A.xlsx"; Part = 0; Found = $false }
    ) {
        $dir = newSplitFolder "book_head"

        $head = findContentIndexBookHead $TestDrive "book_head" $Book

        if (!$Found) {
            $head | Should -BeNullOrEmpty
            return
        }
        $head.Location | Should -Be "S"
        # 分けた元のファイル（B.csv）は、場所の 1 行目がある塊のファイル
        $places = readContentIndexPlaces (readContentIndexText $head.Path)
        @($places | Where-Object { $_.Book -eq $Book -and $_.FirstLine -eq 1 }).Count | Should -Be 1
        if ($Part -gt 0) { [System.IO.Path]::GetFileName($head.Path) | Should -Be (getContentIndexFileName "csv" $Part) }
        [System.IO.Path]::GetDirectoryName($head.Path) | Should -Be $dir
    }

    It "findContentIndexBookHead: 検索のキャッシュに内容があれば、ファイルを読み直さない。フォルダが無ければ null" {
        $dir = newSplitFolder "book_head_cache"
        $cache = newTsvTextCache
        $path = Join-Path $dir (getContentIndexFileName "csv" 1)
        $info = [System.IO.FileInfo]::new($path)
        $rs = [string][char]0x1E
        $text = ((@("$rs 版=2", "$rs ファイル名=A.csv", "$rs 部分=キャッシュ", "x") -join "`n") + "`n")
        [void]$cache.Texts.TryAdd((toLongPath $path), [object[]]@($info.LastWriteTimeUtc.Ticks, $info.Length, $text, $null, 0))

        (findContentIndexBookHead $TestDrive "book_head_cache" "A.csv" $cache).Location | Should -Be "キャッシュ"
        findContentIndexBookHead $TestDrive "無いフォルダ" "A.csv" | Should -BeNullOrEmpty
    }
}
