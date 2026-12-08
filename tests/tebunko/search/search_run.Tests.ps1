# インデックスの検索（tebunko\search\search_run.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "readIngestedRelPaths" -Tag Io {
    It "状態が「済」と「失敗」の行を返し、「失敗」の行は「エラー」の列を理由に持つ" {
        $path = Join-Path $TestDrive "status_names.tsv"
        writeStatusFile @([pscustomobject]@{ Path = "C:\data"; Name = "data" }) @(
            (newStatusRow "data\済.xlsx" -state ${stateDone})
            (newStatusRow "data\失敗.xlsx" -state ${stateFailed} -errorMessage "読み取りパスワードが設定されているため開けません")
            (newStatusRow "data\新規.xlsx" -state ${stateNew})
        ) $path
        $script:searchFileNameCache = @{ Path = ""; Stamp = ""; RelPaths = $null; Errors = $null }

        $ingested = readIngestedRelPaths $path

        # 取り込み一覧の行の順のまま（並べるのは selectFileNameTargets）
        @($ingested.RelPaths) | Should -Be @("data\済.xlsx", "data\失敗.xlsx")
        $ingested.Errors.Count | Should -Be 1
        $ingested.Errors["DATA\失敗.xlsx"] | Should -Be "読み取りパスワードが設定されているため開けません"
        $ingested.Stamp | Should -Not -Be ""
        # 取り込み一覧が変わらなければ使い回す（理由も同じ）
        (readIngestedRelPaths $path).Errors["data\失敗.xlsx"] | Should -Be "読み取りパスワードが設定されているため開けません"
    }

    It "取り込み一覧が無ければ空" {
        $ingested = readIngestedRelPaths (Join-Path $TestDrive "none.tsv")
        $ingested.RelPaths.Count | Should -Be 0
        $ingested.Errors.Count | Should -Be 0
    }
}

Describe "toResultLine" -Tag Io {
    It "ブック名・場所・種別・行番号・該当行をタブ区切りにする（場所・種別は画面と同じ表示）" {
        toResultLine "book.xlsx" "Sheet1" 12 "時刻`t12:34:56" | Should -Be "book.xlsx`t[シート]Sheet1`tセル`t12`t時刻`t12:34:56"
    }

    It "Excelのセル内改行を改行に戻す" {
        toResultLine "book.xlsx" "Sheet1" 3 "a`t`"1行目${cellNewLine}2行目`"`tb" | Should -Be "book.xlsx`t[シート]Sheet1`tセル`t3`ta`t`"1行目`n2行目`"`tb"
    }

    It "シート名のタブ・改行はスペースにする（列・行が分かれないようにする）" {
        toResultLine "book.xlsx" "タブ`tあり" 1 "x" | Should -Be "book.xlsx`t[シート]タブ あり`tセル`t1`tx"
        toResultLine "book.xlsx" "改行`nあり" 2 "y" | Should -Be "book.xlsx`t[シート]改行 あり`tセル`t2`ty"
    }

    It 'Word・PowerPointの行は、" で始まるセルだけを " で囲む' {
        toResultLine "doc.docx" "ページ001" 1 "`"引用`"と言った" | Should -Be "doc.docx`t1 ページ（目安）`t本文`t1`t`"`"`"引用`"`"と言った`""
        toResultLine "doc.docx" "ページ001" 2 "彼は`"引用`"と言った" | Should -Be "doc.docx`t1 ページ（目安）`t本文`t2`t彼は`"引用`"と言った"
        toResultLine "doc.docx" "ページ001" 3 "表`t`"見出し`"`tx" | Should -Be "doc.docx`t1 ページ（目安）`t本文`t3`t表`t`"`"`"見出し`"`"`"`tx"
    }
}

Describe "ファイル名検索のヒットの行（場所と行番号は空・種別は「ファイル名」）" -Tag Unit {
    It "toResultLine（コピー・<Book>）" -ForEach @(
        @{ Book = "見積一覧.xlsx" }
        @{ Book = "A社.docx" }
        @{ Book = "メモ.txt" }
    ) {
        toResultLine $Book "" 0 "2024\見積\$Book" | Should -Be "${Book}`t`tファイル名`t`t2024\見積\$Book"
    }

    It "toResultCells（<Format>・<Book>）" -ForEach @(
        foreach ($format in "xlsx", "csv", "tsv") { foreach ($book in "見積一覧.xlsx", "A社.docx", "メモ.txt", "p.pdf") { @{ Format = $format; Book = $book } } }
    ) {
        $cells = toResultCells "営業\2024" $Book "" 0 "2024\$Book" $Format
        ($cells -join "|") | Should -Be "営業\2024\$Book||ファイル名||2024\$Book"
    }

    It "toResultCsvLine は toCsvLine (toResultCells ...) と同じ（<Book>・<Delimiter> 区切り）" -ForEach @(
        foreach ($book in "見積一覧.xlsx", "A,社.docx") { foreach ($d in @(",", "`t")) { @{ Book = $book; Delimiter = $d } } }
    ) {
        $format = $(if ($Delimiter -eq ",") { "csv" } else { "tsv" })
        $count = -1
        $actual = toResultCsvLine "営業" $Book "" 0 "2024\$Book" $Delimiter ([ref]$count)
        $actual | Should -BeExactly (toCsvLine (toResultCells "営業" $Book "" 0 "2024\$Book" $format) $Delimiter)
        $count | Should -Be 1
    }

    It "同じファイルの本文のヒット（場所が空でも行番号が 1 以上）とは、場所の表記の入れ物を分ける" {
        $book = "分け$([guid]::NewGuid().ToString('N')).xlsx"
        $name = toResultCells "d" $book "" 0 "x" "csv"
        $content = toResultCells "d" $book "" 3 "x" "csv"
        $nameAgain = toResultCsvLine "d" $book "" 0 "x" "," ([ref]$null)
        $name[2] | Should -Be "ファイル名"
        $content[2] | Should -Be "セル"
        $content[3] | Should -Be "3"
        $nameAgain | Should -Be "d\$book,,ファイル名,,x"
    }

    It "testFileNameHit: 場所が空で行番号が 0 のときだけ真（<Location>・<LineNumber>）" -ForEach @(
        @{ Location = ""; LineNumber = 0; Expected = $true }
        @{ Location = ""; LineNumber = 1; Expected = $false }
        @{ Location = "本文"; LineNumber = 0; Expected = $false }
    ) {
        testFileNameHit $Location $LineNumber | Should -Be $Expected
    }
}

Describe "testIndexExists / getIndexSummary" -Tag Io {
    BeforeAll {
        $index = Join-Path $TestDrive "index[1]"
        $other = Join-Path $TestDrive "other"
        foreach ($item in @(@{ Folder = "$index"; Name = "b.xlsx" }, @{ Folder = "$index\sub"; Name = "a.xlsx" }, @{ Folder = "$other"; Name = "c.docx" })) {
            [void][System.IO.Directory]::CreateDirectory($item.Folder)
            writeContentIndexFile "$($item.Folder)\$(getContentIndexFileName (getContentIndexExtension $item.Name))" (convertToContentIndexText @(@{ Name = $item.Name; Places = @(@{ Place = "S"; Text = "x" }) }))
        }
        (Get-Item -LiteralPath "$other\content_index.docx.001.tsv").LastWriteTime = [datetime]"2030-01-02 03:04:05"
        # 本文インデックスにする前の TSV（インデックス作成の途中）は数えない
        newTsv "$other\d.xlsx\S.tsv" @("d")
        $missing = Join-Path $TestDrive "missing"
    }

    It "本文インデックスのファイルの有無を判定する" {
        testIndexExists @($missing, $other) | Should -Be $true
        testIndexExists @($missing) | Should -Be $false
    }

    It "有無を調べた直後に、下のフォルダを移動できる（起動直後の上書きのインポート）" {
        # 1 件見つけたところでやめても、下のフォルダを掴んだまま残さないこと（残るとインポートの上書きで移動できない）
        $root = Join-Path $TestDrive "exists_handle"
        foreach ($name in @("a.xlsx", "b.xlsx")) {
            [void][System.IO.Directory]::CreateDirectory("$root\営業\見積")
            writeContentIndexFile "$root\営業\見積\$(getContentIndexFileName (getContentIndexExtension $name))" (convertToContentIndexText @(@{ Name = $name; Places = @(@{ Place = "S"; Text = "x" }) }))
        }
        newTsv "$root\営業\見積\c.xlsx\S.tsv" @("c")

        testIndexExists @($root) | Should -Be $true

        { [System.IO.Directory]::Move("$root\営業", "$TestDrive\exists_handle_moved") } | Should -Not -Throw
    }

    It "本文インデックスのファイルの件数・最新の更新日時・存在しないフォルダを返す" {
        $summary = getIndexSummary @($index, $other, $missing, $index)
        $summary.Count | Should -Be 3
        $summary.LastWrite | Should -Be ([datetime]"2030-01-02 03:04:05")
        $summary.Missing.Count | Should -Be 1
    }

    It "本文インデックスのファイルの無いフォルダ・存在しないフォルダだけなら、なし・件数 0・更新日時なし" {
        $empty = Join-Path $TestDrive "empty_index"
        New-Item -ItemType Directory -Path "$empty\sub" -Force | Out-Null
        newTsv "$empty\sub\e.xlsx\S.tsv" @("e")
        testIndexExists @($empty, $missing) | Should -Be $false
        testIndexExists @() | Should -Be $false
        $summary = getIndexSummary @($empty)
        $summary.Count | Should -Be 0
        $summary.LastWrite | Should -Be $null
        @($summary.Missing).Count | Should -Be 0
    }
}

Describe "検索結果の行（本文インデックスのファイルのヒット）" -Tag Io {
    It "ファイル名に .xlsx_ を含んでも、元のファイル名と場所で組み立てる" {
        $index = Join-Path $TestDrive "search_dir"
        newTsv "$index\A社.xlsx_old.xlsx\$(toIndexFileName "Sheet1")" @("りんご`t200")
        foreach ($folder in (findIndexFoldersWithBooks $index)) { [void](updateFolderContentIndex $folder) }
        $hit = @((searchContentIndex "りんご" (getContentIndexFiles @($index)).ContentIndexFiles $true).Hits)[0]
        $hit.Book | Should -Be "A社.xlsx_old.xlsx"
        (toSearchResultLines @($hit)).Lines[0] | Should -Be "A社.xlsx_old.xlsx`t[シート]Sheet1`tセル`t1`tりんご`t200"
    }

    It "Excel の図形の場所（名前に [ ] を含む）も検索でき、セル内改行を戻して出力する" {
        $objectIndex = Join-Path $TestDrive "search_object"
        newTsv "$objectIndex\[確定]見積.xlsx\$(toIndexFileName "見積[図形]")" @("F2`t`"納期は$([char]0x2028)別途`"")
        foreach ($folder in (findIndexFoldersWithBooks $objectIndex)) { [void](updateFolderContentIndex $folder) }
        $hit = @((searchContentIndex "納期" (getContentIndexFiles @($objectIndex)).ContentIndexFiles $true).Hits)[0]
        $hit.Book | Should -Be "[確定]見積.xlsx"
        $hit.Location | Should -Be "見積[図形]"
        (toSearchResultLines @($hit)).Lines[0] | Should -Be "[確定]見積.xlsx`t[シート]見積`t図形`t1`tF2`t`"納期は`n別途`""
    }
}
Describe "getSearchResultLine / getSearchResultColumnCount" -Tag Unit {
    It "相対フォルダがあればファイル名の前に付け、無ければ付けない" -ForEach @(
        @{ RelDir = ""; Expected = "A社.xlsx`t[シート]Sheet1`tセル`t3`tりんご" }
        @{ RelDir = "営業部\2024"; Expected = "営業部\2024\A社.xlsx`t[シート]Sheet1`tセル`t3`tりんご" }
    ) {
        getSearchResultLine $RelDir "A社.xlsx" "Sheet1" 3 "りんご" | Should -Be $Expected
    }

    It "列の数は、ファイル名・場所・種別・行番号の 4 列を除いたセルの数" -ForEach @(
        @{ Line = "a`tb`tセル`t1`tx"; Expected = 1 }
        @{ Line = "a`tb`tセル`t1`tx`ty`tz"; Expected = 3 }
    ) {
        getSearchResultColumnCount $Line | Should -Be $Expected
    }
}

Describe "toSearchResultLines" -Tag Io {
    BeforeAll {
        $index = Join-Path $TestDrive "result"
        newTsv "$index\x\A社.xlsx\Sheet1.tsv" @("a`t`"りんご${cellNewLine}みかん`"`tc")
        newTsv "$index\文書.docx\ページ001.tsv" @("`"引用`"で始まる りんご")
        foreach ($folder in (findIndexFoldersWithBooks $index)) { [void](updateFolderContentIndex $folder) }
        $hits = @((searchContentIndex "りんご" (getContentIndexFiles @($index)).ContentIndexFiles $true).Hits | Sort-Object RelDir -Descending)
    }

    It "相対フォルダ付きのファイル名・場所・行番号・該当行にし、見出しに最大セル数分の列名を付ける" {
        $result = toSearchResultLines $hits
        $result.Header | Should -Be "ファイル名`t場所`t種別`t行`tA`tB`tC"
        $result.Lines[0] | Should -Be "x\A社.xlsx`t[シート]Sheet1`tセル`t1`ta`t`"りんご`nみかん`"`tc"
        $result.Lines[1] | Should -Be "文書.docx`t1 ページ（目安）`t本文`t1`t`"`"`"引用`"`"で始まる りんご`""
    }
}

Describe "toResultCells" -Tag Unit {
    BeforeDiscovery {
        $nl = [string][char]0x2028
        $xl = "a`t`"1行目${nl}2行目`"`tc"
        $wd = "表`t`"見出し`"`tx"
        $cases = @(
            @{ name = "xlsx: Excel の行は セルを ` │ ` でつなぎ 1 セルにする"; Format = "xlsx"; Book = "A.xlsx"; Line = $xl; Rest = @("a │ 1行目`n2行目 │ c") }
            @{ name = "csv: Excel の行は 囲みを外し セルに分ける"; Format = "csv"; Book = "A.xlsx"; Line = $xl; Rest = @("a", "1行目`n2行目", "c") }
            @{ name = "tsv: Excel の行は csv と同じ列になる"; Format = "tsv"; Book = "A.xlsx"; Line = $xl; Rest = @("a", "1行目`n2行目", "c") }
            @{ name = "xlsx: Word の行は タブを ` │ ` にする"; Format = "xlsx"; Book = "d.docx"; Line = $wd; Rest = @("表 │ `"見出し`" │ x") }
            @{ name = "csv: Word の行は タブで分けるだけ（`" を加工しない）"; Format = "csv"; Book = "d.docx"; Line = $wd; Rest = @("表", "`"見出し`"", "x") }
            @{ name = "tsv: Word の行は csv と同じ"; Format = "tsv"; Book = "d.docx"; Line = $wd; Rest = @("表", "`"見出し`"", "x") }
            @{ name = "csv: セルの中の CR は LF にそろえる"; Format = "csv"; Book = "d.docx"; Line = "a`r`nb`rc"; Rest = @("a`nb`nc") }
            @{ name = "xlsx: セルの中の CR は LF にそろえる"; Format = "xlsx"; Book = "d.docx"; Line = "a`r`nb`rc"; Rest = @("a`nb`nc") }
        )
    }

    It "<name>" -ForEach $cases {
        $described = describePlace $Book "S"
        $cells = toResultCells "" $Book "S" 3 $Line $Format
        $expected = @($Book, $described.Place, $described.Kind, "3") + $Rest
        $cells.Count | Should -Be $expected.Count
        for ($i = 0; $i -lt $expected.Count; $i++) { $cells[$i] | Should -Be $expected[$i] }
    }

    It "相対フォルダを付け、ファイル名・相対フォルダ・場所の制御文字はスペースにする（<_>）" -ForEach @("xlsx", "csv", "tsv") {
        $cells = toResultCells "営`t業\x`r`n" "A`tB.xlsx" "シ`tート`n名" 5 "x" $_
        $cells[0] | Should -Be "営 業\x  \A B.xlsx"
        $cells[1] | Should -Not -Match '[\x00-\x1F]'
        $cells[3] | Should -Be "5"
    }
}

Describe "toResultCsvLine（csv・tsv の 1 行。toCsvLine (toResultCells ...) と同じ）" -Tag Unit {
    BeforeDiscovery {
        $nl = [string][char]0x2028
        $cases = @(
            @{ name = "Excel: 囲んだセル・"" ・セル内改行（U+2028）"; RelDir = "営業"; Book = "A.xlsx"; Location = "S"; Line = "a`t`"1行目${nl}2行目`"`t`"346,965`"`t`"x`"`"y`"" }
            @{ name = "Excel: 囲みが無い行"; RelDir = ""; Book = "A.xlsx"; Location = "S[図形]"; Line = "a`tb`tc" }
            @{ name = "Excel: 閉じていない囲み・囲みの後ろに続く文字"; RelDir = ""; Book = "A.xlsx"; Location = "S[コメント]"; Line = "`"a`"`"b`t`"c`"d`te`"f" }
            @{ name = "Excel: CR・CRLF・空のセル・末尾のタブ"; RelDir = ""; Book = "A.xlsx"; Location = "S"; Line = "a`r`nb`t`t`"c`rd`"`t" }
            @{ name = "Excel: 空の行"; RelDir = ""; Book = "A.xlsx"; Location = "S"; Line = "" }
            @{ name = "Excel: 閉じた囲みの後ろに LF（末尾の 1 つ・途中）"; RelDir = ""; Book = "A.xlsx"; Location = "S"; Line = "`"a`"b`n`t`"c`"d`ne`tf" }
            @{ name = "Excel: 閉じた囲みの後ろに U+2028・CR"; RelDir = ""; Book = "A.xlsx"; Location = "S"; Line = "`"a`"b${nl}c`t`"d`"e`rf`tg" }
            @{ name = "Word: タブで分けるだけ（`" を加工しない）・CR"; RelDir = "総務"; Book = "d.docx"; Location = "ページ003"; Line = "表`t`"見出し`"`tx`r`ny,z" }
            @{ name = "PowerPoint: ノート"; RelDir = ""; Book = "p.pptx"; Location = "スライド002_ノート"; Line = "a`tb" }
            @{ name = "テキスト: 場所は空"; RelDir = ""; Book = "m.txt"; Location = "本文"; Line = "あ,い`tう" }
            @{ name = "PDF"; RelDir = ""; Book = "x.pdf"; Location = "ページ001"; Line = "a`tb" }
            @{ name = "制御文字・区切り文字・改行を含む名前と場所"; RelDir = "営`t業\x`r`n"; Book = "A`tB,C.xlsx"; Location = "シ`tート`n名"; Line = "x,y`t`"p`nq`"" }
        )
    }

    It "<name>（<Delimiter> 区切り）" -ForEach @(
        foreach ($c in $cases) { foreach ($d in @(",", "`t")) { $c + @{ Delimiter = $d } } }
    ) {
        $format = $(if ($Delimiter -eq ",") { "csv" } else { "tsv" })
        $cells = toResultCells $RelDir $Book $Location 7 $Line $format
        $count = -1
        $actual = toResultCsvLine $RelDir $Book $Location 7 $Line $Delimiter ([ref]$count)
        $actual | Should -BeExactly (toCsvLine $cells $Delimiter)
        $count | Should -Be ($cells.Count - 4)
    }

    It "同じ組の 2 回目以降は入れ物から引き、場所の表記を求め直さない（1 件ごとの組み立てを速くするための確かめ。引き当てのキーが getResultCellsPlaceInfo と同じ形であること）" {
        Mock describePlace { return @{ Place = "p"; Kind = "k" } }
        $unique = "キー確認$([guid]::NewGuid().ToString('N')).docx"
        foreach ($i in 1..5) { [void](toResultCsvLine "d" $unique "場所" $i "x" "," ([ref]$null)) }
        Should -Invoke describePlace -Times 1 -Exactly -Scope It
    }

    It "同じ元のファイル名・場所の組を何度呼んでも、別の組を挟んでも、結果は変わらない（組ごとの入れ物に持つのは、相対フォルダ・元のファイル名・場所の組から決まる値だけ）" {
        $first = toResultCsvLine "a" "A.xlsx" "S" 1 "x`ty" "," ([ref]$null)
        $other = toResultCsvLine "b" "A.xlsx" "S" 1 "x`ty" "," ([ref]$null)
        $otherLocation = toResultCsvLine "a" "A.xlsx" "S[図形]" 1 "x`ty" "," ([ref]$null)
        $again = toResultCsvLine "a" "A.xlsx" "S" 1 "x`ty" "," ([ref]$null)
        $again | Should -BeExactly $first
        $other | Should -Not -BeExactly $first
        $otherLocation | Should -Not -BeExactly $first
        $first | Should -BeExactly "a\A.xlsx,[シート]S,セル,1,x,y"
    }
}
