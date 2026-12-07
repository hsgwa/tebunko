# gram 索引の決まり（tebunko\index\gram_index.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newSegment {
        # 区画（新しい順に並べて渡す）。names は大文字と小文字を区別せず昇順
        param ([string[]]$names, [long]$ticks, [long]$size, [int[]]$candidates)
        $count = $names.Count
        return @{
            Names = $names
            Ticks = [long[]]@(1..$count | ForEach-Object { $ticks })
            Sizes = [long[]]@(1..$count | ForEach-Object { $size })
            Candidates = [System.Collections.Generic.HashSet[int]]::new([int[]]$candidates)
        }
    }

    function script:newItem {
        param ([string]$rel, [long]$ticks = 5, [long]$size = 7)
        return @{ RelPath = $rel; Ticks = $ticks; Size = $size }
    }
}

Describe "testGramFilterUsable" -Tag Unit {
    It "検索語から作った条件: <name>" -TestCases @(
        @{ name = "2-gram があれば使える"; word = "ab"; simple = $true; expected = $true }
        @{ name = "2-gram が作れない語は使えない"; word = "a"; simple = $true; expected = $false }
        @{ name = "正規表現から取り出した文字に 2-gram があれば使える"; word = "見積.*書"; simple = $false; expected = $true }
        @{ name = "取り出せない正規表現は使えない"; word = '^\d{5}\t'; simple = $false; expected = $false }
    ) {
        testGramFilterUsable (newSearchFilter $word $simple) | Should -Be $expected
    }

    It "今の索引で引けない条件は使えない: <name>" -TestCases @(
        @{ name = "条件が無い"; change = "null" }
        @{ name = "欄がファイル名"; change = "field" }
        @{ name = "欄の名前の大小が違う"; change = "fieldCase" }
        @{ name = "文字のそろえ方の名前が違う"; change = "fold" }
        @{ name = "そろえ方の名前の大小が違う"; change = "foldCase" }
        @{ name = "いくつ以上を数える節（必要な数が集まりより少ない）"; change = "need" }
        @{ name = "2-gram の無い節"; change = "empty" }
        @{ name = "節の並びが空"; change = "noClause" }
        @{ name = "節の並びが null"; change = "nullClause" }
    ) {
        $filter = newSearchFilter "見積書" $true
        switch ($change) {
            "null" { $filter = $null }
            "field" { $filter.Field = "name" }
            "fieldCase" { $filter.Field = "Content" }
            "fold" { $filter.Fold = "lower-invariant-v2" }
            "foldCase" { $filter.Fold = "Lower-Invariant-V1" }
            "need" { $filter.Clauses[0].Need = 1 }
            "empty" { $filter.Clauses = @(@{ Grams = [uint32[]]@(); Need = 0 }) }
            "noClause" { $filter.Clauses = @() }
            "nullClause" { $filter.Clauses = $null }
        }
        testGramFilterUsable $filter | Should -BeFalse
    }

    It "節が 2 つでも、どれも全部を含む節なら使える" {
        $filter = newSearchFilter "見積書" $true
        $filter.Clauses = @($filter.Clauses[0], (newSearchFilter "東京" $true).Clauses[0])
        testGramFilterUsable $filter | Should -BeTrue
    }
}

Describe "getGramRecordQueryLayout（行まで引ける区画か）" -Tag Unit {
    It "記録まで の区画は、C# の部品に渡す部分の場所を返す" {
        # 文書 2・名前 10 バイト・2-gram 3・組 4。記録の一覧は 16 + 8 × 3 + 塊 5 バイト
        $layout = newGramSegmentLayout 2 10 3 4 "record" @(@{ Tag = "RECL"; Length = 45 })
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader $layout)
        $got = getGramRecordQueryLayout $header
        $docs = $layout.Parts[0].Offset
        $got.FileCount | Should -Be 2
        $got.GramCount | Should -Be 3
        $got.RecordsPos | Should -Be ($docs + 32)
        $got.GramsPos | Should -Be $layout.Parts[1].Offset
        $got.OffsetsPos | Should -Be ($layout.Parts[1].Offset + 12)
        $got.PostingsPos | Should -Be $layout.Parts[2].Offset
        $got.RecordListPos | Should -Be $layout.Parts[3].Offset
        $got.RecordListLength | Should -Be 45
    }

    It "行まで引けない区画は null: <name>" -TestCases @(
        @{ name = "見出しが無い"; granularity = ""; parts = @() }
        @{ name = "文書まで の区画"; granularity = "document"; parts = @() }
        @{ name = "文書まで の区画が記録の一覧を持つ"; granularity = "document"; parts = @(@{ Tag = "RECL"; Length = 45 }) }
        @{ name = "記録まで なのに記録の一覧が無い"; granularity = "record"; parts = @(@{ Tag = "RECT"; Length = 8 }) }
        @{ name = "記録の一覧が塊の始まりの表より短い"; granularity = "record"; parts = @(@{ Tag = "RECL"; Length = 39 }) }
    ) {
        param ($name, $granularity, $parts)
        $header = $null
        if ($granularity) {
            $header = convertFromGramSegmentHeader (convertToGramSegmentHeader (newGramSegmentLayout 2 10 3 4 $granularity $parts))
        }
        getGramRecordQueryLayout $header | Should -BeNullOrEmpty
    }

    It "記録の一覧が文書の一覧より前を指す区画は null" {
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader (newGramSegmentLayout 2 10 3 4 "record" @(@{ Tag = "RECL"; Length = 45 })))
        $header.Parts["RECL"].Offset = $header.Layout.PostingsPos
        getGramRecordQueryLayout $header | Should -BeNullOrEmpty
    }
}

Describe "区画の見出しと部分の一覧" -Tag Unit {
    BeforeAll {
        function script:newHeaderBytes {
            # 見出しのバイト列を作り、edit（scriptblock。バイト列を受け取る）で書き換えて返す
            param ([scriptblock]$edit = $null, [object[]]$extraParts = @(), [string]$granularity = ${gramGranularityDocument})
            $bytes = convertToGramSegmentHeader (newGramSegmentLayout 3 20 5 9 $granularity $extraParts)
            if ($edit) { & $edit $bytes }
            return , $bytes
        }
        function script:setInt {
            param ([byte[]]$bytes, [int]$position, [long]$value, [int]$size = 4)
            $source = if ($size -eq 8) { [System.BitConverter]::GetBytes([long]$value) } else { [System.BitConverter]::GetBytes([int]$value) }
            [System.Array]::Copy($source, 0, $bytes, $position, $size)
        }
    }

    It "見出しを作って読み戻せる（欄・細かさ・文字のそろえ方の名前と、部分の場所）" {
        $layout = newGramSegmentLayout 3 20 5 9
        $bytes = convertToGramSegmentHeader $layout
        $bytes.Length | Should -Be $layout.HeaderBytes
        getGramSegmentHeaderLength $bytes | Should -Be $layout.HeaderBytes
        $header = convertFromGramSegmentHeader $bytes
        $header.FileCount | Should -Be 3
        $header.NameBytes | Should -Be 20
        $header.GramCount | Should -Be 5
        $header.PostingCount | Should -Be 9
        $header.Field | Should -BeExactly "content"
        $header.Granularity | Should -BeExactly "document"
        $header.Fold | Should -BeExactly ${gramFoldName}
        @($header.Parts.Keys | Sort-Object) -join "," | Should -Be "DICT,DOCL,DOCS"
        $start = $layout.HeaderBytes
        $header.Layout.TicksPos | Should -Be $start
        $header.Layout.SizesPos | Should -Be ($start + 8 * 3)
        $header.Layout.RecordsPos | Should -Be ($start + 16 * 3)
        $header.Layout.NamesPos | Should -Be ($start + 20 * 3)
        $header.Layout.GramsPos | Should -Be ($start + 20 * 3 + 20)
        $header.Layout.OffsetsPos | Should -Be ($start + 20 * 3 + 20 + 4 * 5)
        $header.Layout.PostingsPos | Should -Be ($start + 20 * 3 + 20 + 4 * 5 + 4 * 6)
        $header.Layout.End + 4 | Should -Be $layout.Length
        $layout.Length | Should -Be ($start + 20 * 3 + 20 + 4 * 5 + 4 * 6 + 4 * 9 + 4)
    }

    It "部分の種類は ASCII の 4 文字で、書いて読み戻せる" {
        convertToGramPartTag "DOCS" | Should -Be ([uint32](0x53434F44))
        convertFromGramPartTag (convertToGramPartTag "RECL") | Should -BeExactly "RECL"
    }

    It "知らない種類の部分は飛ばし、記録まで の区画も文書までの部分を読める" {
        $bytes = newHeaderBytes -extraParts @(@{ Tag = "RECL"; Length = 100 }, @{ Tag = "ZZZZ"; Length = 7 }) -granularity ${gramGranularityRecord}
        $header = convertFromGramSegmentHeader $bytes
        $header | Should -Not -BeNullOrEmpty
        $header.Granularity | Should -BeExactly "record"
        $header.Parts["RECL"].Length | Should -Be 100
        $header.Layout.End | Should -Be ($header.Parts["ZZZZ"].Offset + 7)
        $header.Layout.TicksPos | Should -Be $header.HeaderBytes
    }

    It "<name>見出しは読めない" -TestCases @(
        @{ name = "印が違う"; edit = { param ($b) $b[0] = 0 } }
        @{ name = "版が違う（前の版の形）"; edit = { param ($b) setInt $b 4 1 } }
        @{ name = "見出しの長さが短すぎる"; edit = { param ($b) setInt $b 8 31 } }
        @{ name = "見出しの長さが上限を超える"; edit = { param ($b) setInt $b 8 (${gramSegmentHeaderMax} + 1) } }
        @{ name = "見出しの長さが中身に合わない"; edit = { param ($b) setInt $b 8 ($b.Length - 1) } }
        @{ name = "部分の数が負"; edit = { param ($b) setInt $b 12 -1 } }
        @{ name = "文書の数が負"; edit = { param ($b) setInt $b 16 -1 } }
        @{ name = "2-gram の数が負"; edit = { param ($b) setInt $b 20 -1 } }
        @{ name = "組の数が負"; edit = { param ($b) setInt $b 24 -1 } }
        @{ name = "欄が違う"; edit = { param ($b) $b[32] = [byte][char]'C' } }
        @{ name = "文字のそろえ方の名前が違う"; edit = { param ($b) $b[$b.Length - 3 * 24 - 1] = [byte][char]'2' } }
        @{ name = "辞書の長さが 2-gram の数に合わない"; edit = { param ($b) setInt $b 20 6 } }
        @{ name = "文書の一覧の長さが組の数に合わない"; edit = { param ($b) setInt $b 24 10 } }
        @{ name = "文書の表が文書の数より短い"; edit = { param ($b) setInt $b 16 5 } }
        @{ name = "部分の場所が見出しの中"; edit = { param ($b) setInt $b ($b.Length - 3 * 24 + 8) 0 8 } }
        @{ name = "部分の長さが負"; edit = { param ($b) setInt $b ($b.Length - 3 * 24 + 16) -1 8 } }
        @{ name = "同じ種類の部分が 2 つ"; edit = { param ($b) [System.Array]::Copy($b, $b.Length - 3 * 24, $b, $b.Length - 2 * 24, 4) } }
        @{ name = "辞書が無い（種類が違う）"; edit = { param ($b) $b[$b.Length - 2 * 24] = [byte][char]'X' } }
        @{ name = "文書の一覧の場所が辞書を指す（場所だけが化けた）"; edit = { param ($b) setInt $b ($b.Length - 24 + 8) ([System.BitConverter]::ToInt64($b, $b.Length - 2 * 24 + 8)) 8 } }
        @{ name = "辞書の場所が文書の表に重なる"; edit = { param ($b) setInt $b ($b.Length - 2 * 24 + 8) ([System.BitConverter]::ToInt64($b, $b.Length - 3 * 24 + 8) + 1) 8 } }
    ) {
        convertFromGramSegmentHeader (newHeaderBytes $edit) | Should -BeNullOrEmpty
    }

    It "細かさを知らない・文書が 0 なのに文書の表が空でない見出しは読めない" {
        $layout = newGramSegmentLayout 1 4 1 1 "position"
        convertFromGramSegmentHeader (convertToGramSegmentHeader $layout) | Should -BeNullOrEmpty
        $empty = newGramSegmentLayout 0 4 1 1
        convertFromGramSegmentHeader (convertToGramSegmentHeader $empty) | Should -BeNullOrEmpty
    }

    It "空・短いバイト列は読めない" {
        convertFromGramSegmentHeader $null | Should -BeNullOrEmpty
        convertFromGramSegmentHeader ([byte[]]@(1, 2, 3)) | Should -BeNullOrEmpty
        getGramSegmentHeaderLength ([byte[]]@(1, 2, 3)) | Should -Be -1
        $bytes = newHeaderBytes
        convertFromGramSegmentHeader ([byte[]]$bytes[0..($bytes.Length - 2)]) | Should -BeNullOrEmpty
    }

    It "壊れていないかを長さ・目録の長さ・末尾の印で確かめる" {
        $layout = newGramSegmentLayout 1 4 1 1
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader $layout)
        $length = $layout.Length
        $footer = [int]${gramSegmentFooter}
        testGramSegmentIntact $header $length $length $footer | Should -BeTrue
        testGramSegmentIntact $header ($length - 1) ($length - 1) $footer | Should -BeFalse
        testGramSegmentIntact $header ($length + 1) ($length + 1) $footer | Should -BeFalse
        testGramSegmentIntact $header $length ($length + 1) $footer | Should -BeFalse
        testGramSegmentIntact $header $length $length 0 | Should -BeFalse
        testGramSegmentIntact $null $length $length $footer | Should -BeFalse
    }
}

Describe "目録" -Tag Unit {
    It "書いて読み戻せる" {
        $toc = @{
            Next = 4
            Segments = @(@{ Name = (getGramSegmentName 1); Length = 100 }, @{ Name = (getGramSegmentName 3); Length = 200 })
            Old = @((getGramSegmentName 2))
        }
        $back = convertFromGramToc (convertToGramToc $toc)
        $back.Next | Should -Be 4
        $back.Segments.Count | Should -Be 2
        $back.Segments[1].Name | Should -Be "c0000000003.seg"
        $back.Segments[1].Length | Should -Be 200
        $back.Old[0] | Should -Be "c0000000002.seg"
        (convertToGramToc $toc)[0] | Should -BeExactly "tebunko-gram`t2"
    }

    It "<name>は読めない" -TestCases @(
        @{ name = "空"; lines = @() }
        @{ name = "印が違う"; lines = @("other`t2") }
        @{ name = "版が違う"; lines = @("tebunko-gram`t3") }
        @{ name = "前の版の形"; lines = @("tebunko-gram`t1", "next`t2", "seg`tg0000000001.seg`t499") }
        @{ name = "前の版の区画の名前"; lines = @("tebunko-gram`t2", "seg`tg0000000001.seg`t1") }
        @{ name = "区画の名前が使えない"; lines = @("tebunko-gram`t2", "seg`t..\x.seg`t1") }
        @{ name = "長さが数でない"; lines = @("tebunko-gram`t2", "seg`tc0000000001.seg`tx") }
        @{ name = "長さが負"; lines = @("tebunko-gram`t2", "seg`tc0000000001.seg`t-1") }
        @{ name = "知らない行"; lines = @("tebunko-gram`t2", "foo`t1") }
        @{ name = "番号が 0"; lines = @("tebunko-gram`t2", "next`t0") }
        @{ name = "列が足りない"; lines = @("tebunko-gram`t2", "seg`tc0000000001.seg") }
    ) {
        convertFromGramToc $lines | Should -BeNullOrEmpty
    }

    It "区画の名前は c（本文の欄）と 10 桁の数字と .seg だけ" -TestCases @(
        @{ name = "c0000000001.seg"; expected = $true }
        @{ name = "g0000000001.seg"; expected = $false }
        @{ name = "c000000001.seg"; expected = $false }
        @{ name = "C0000000001.seg"; expected = $false }
        @{ name = "c0000000001.seg.tmp"; expected = $false }
        @{ name = "..\c0000000001.seg"; expected = $false }
        @{ name = ""; expected = $false }
    ) {
        testGramSegmentName $name | Should -Be $expected
    }
}

Describe "共通部分と選び方" -Tag Unit {
    It "intersectGramRows は共通のファイルの番号を返す" {
        $set = intersectGramRows @(, @(1, 2, 3))
        @($set | Sort-Object) -join "," | Should -Be "1,2,3"
        $set = intersectGramRows @([int[]]@(1, 2, 3), [int[]]@(2, 3, 4), [int[]]@(3, 9))
        @($set) -join "," | Should -Be "3"
    }

    It "intersectGramRows は載っていない 2-gram があれば空" {
        (intersectGramRows @([int[]]@(1, 2), $null)).Count | Should -Be 0
        (intersectGramRows @([int[]]@(1, 2), [int[]]@())).Count | Should -Be 0
        (intersectGramRows @([int[]]@(1), [int[]]@(2))).Count | Should -Be 0
        (intersectGramRows @()).Count | Should -Be 0
    }

    It "selectGramFiles は候補に無い同じ版のファイルだけを外す" {
        $segment = newSegment @("a.tsv", "b.tsv", "c.tsv") 5 7 @(1)
        $items = @((newItem "a.tsv"), (newItem "b.tsv"), (newItem "c.tsv"))
        $selected = selectGramFiles $items @($segment)
        @($selected.Files | ForEach-Object { $_.RelPath }) -join "," | Should -Be "b.tsv"
        $selected.Excluded | Should -Be 2
    }

    It "selectGramFiles は更新日時か大きさが違う・載っていないファイルを必ず残す" {
        $segment = newSegment @("a.tsv") 5 7 @()
        $items = @((newItem "a.tsv" 6 7), (newItem "a.tsv" 5 8), (newItem "z.tsv"))
        $selected = selectGramFiles $items @($segment)
        $selected.Files.Count | Should -Be 3
        $selected.Excluded | Should -Be 0
    }

    It "selectGramFiles は区画が無ければすべて残す" {
        (selectGramFiles @((newItem "a.tsv")) @()).Files.Count | Should -Be 1
    }

    It "selectGramFiles は新しい区画の記録を優先する（古い区画の候補は使わない）" {
        $newer = newSegment @("a.tsv") 5 7 @()
        $older = newSegment @("a.tsv") 5 7 @(0)
        (selectGramFiles @((newItem "a.tsv")) @($newer, $older)).Files.Count | Should -Be 0
        (selectGramFiles @((newItem "a.tsv")) @($older, $newer)).Files.Count | Should -Be 1
    }

    It "selectGramFiles は新しい区画の版が違えば、古い区画で外さない" {
        $newer = newSegment @("a.tsv") 9 7 @(0)
        $older = newSegment @("a.tsv") 5 7 @()
        (selectGramFiles @((newItem "a.tsv" 5 7)) @($newer, $older)).Files.Count | Should -Be 1
    }

    It "selectGramFiles は名前の大文字と小文字を区別しない" {
        $segment = newSegment @("A.tsv") 5 7 @()
        (selectGramFiles @((newItem "a.tsv")) @($segment)).Files.Count | Should -Be 0
    }

    It "getGramFilesToAdd は載っていない・版の違うファイルだけを返す" {
        $segment = newSegment @("a.tsv", "b.tsv") 5 7 @()
        $items = @((newItem "a.tsv"), (newItem "b.tsv" 6 7), (newItem "c.tsv"))
        @(getGramFilesToAdd $items @($segment) | ForEach-Object { $_.RelPath }) -join "," | Should -Be "b.tsv,c.tsv"
        (getGramFilesToAdd $items @()).Count | Should -Be 3
    }
}

Describe "区切りとまとめ直し" -Tag Unit {
    It "splitGramBatches は組の数の合計が上限を超えないように前から区切る" {
        $batches = splitGramBatches ([int[]]@(5, 5, 5, 5)) 10
        $batches.Count | Should -Be 2
        $batches[0].Start | Should -Be 0
        $batches[0].Count | Should -Be 2
        $batches[1].Start | Should -Be 2
        $batches[1].Count | Should -Be 2
    }

    It "splitGramBatches は 1 つで上限を超えるファイルを分けない" {
        $batches = splitGramBatches ([int[]]@(1, 50, 1)) 10
        @($batches | ForEach-Object { $_.Count }) -join "," | Should -Be "1,1,1"
        (splitGramBatches ([int[]]@()) 10).Count | Should -Be 0
    }

    It "testGramMergeNeeded は<name>" -TestCases @(
        @{ name = "区画が上限以下ならまとめない"; count = 8; postings = 10; limit = 100; expected = $false }
        @{ name = "上限を超え、まとめると減るならまとめる"; count = 9; postings = 10; limit = 100; expected = $true }
        @{ name = "まとめても同じ数に分かれるならまとめない"; count = 9; postings = 900; limit = 100; expected = $false }
        @{ name = "まとめたあとの数が 8 以上でも、上限の分を超えるまでは次の 1 本でまとめない"; count = 15; postings = 800; limit = 100; expected = $false }
        @{ name = "まとめたあとの数が 8 以上で、上限の分だけ増えたらまとめる"; count = 16; postings = 800; limit = 100; expected = $true }
        @{ name = "まとめたあとの数が 1 のとき、9 本でまとめる"; count = 9; postings = 100; limit = 100; expected = $true }
    ) {
        testGramMergeNeeded $count $postings $limit | Should -Be $expected
    }

    It "getGramIndexNames はパスにつなげない名前を外す" {
        (getGramIndexNames @("a", "..\b", "")) -join "," | Should -Be "a"
    }
}

Describe "sortGramItemsByName・testGramNamesSorted" -Tag Unit {
    It "相対パスを、大文字と小文字を区別しない順（文字コードの順）に並べる。「部署1」は「部署10」の後（\ が 0 より後）" {
        $items = @("p\部署1\a.tsv", "p\部署10\a.tsv", "p\部署0\a.tsv", "p\Zeta\a.tsv", "p\alpha\a.tsv") | ForEach-Object { @{ RelPath = $_ } }
        $sorted = sortGramItemsByName $items
        ($sorted | ForEach-Object { $_.RelPath }) -join "|" | Should -Be "p\alpha\a.tsv|p\Zeta\a.tsv|p\部署0\a.tsv|p\部署10\a.tsv|p\部署1\a.tsv"
        $names = [string[]]@($sorted | ForEach-Object { $_.RelPath })
        foreach ($item in $items) { [Array]::BinarySearch($names, [string]$item.RelPath, [System.StringComparer]::OrdinalIgnoreCase) | Should -BeGreaterOrEqual 0 }
        $empty = sortGramItemsByName @()
        $empty.Count | Should -Be 0
    }

    It "名前が昇順に並んでいるかを調べる（<name>）" -TestCases @(
        @{ name = "昇順"; names = @("a", "B", "c"); expected = $true }
        @{ name = "空・1 つ"; names = @("a"); expected = $true }
        @{ name = "大文字と小文字は区別しない"; names = @("a", "B", "c", "D"); expected = $true }
        @{ name = "並んでいない（部署1 が 部署10 の前）"; names = @("p\部署1\a", "p\部署10\a"); expected = $false }
    ) {
        testGramNamesSorted ([string[]]$names) | Should -Be $expected
    }
}

Describe "作る細かさと 記録まで の区画の書き方の決まり" -Tag Unit {
    It "C# の部品が使えるときは 記録まで、使えないときは 文書まで を作る" {
        getGramBuildGranularity $true | Should -BeExactly "record"
        getGramBuildGranularity $false | Should -BeExactly "document"
    }

    It "全部を作り直すのは、記録まで を作るときに 文書まで の区画が残っているときだけ（<name>）" -TestCases @(
        @{ name = "C# の部品を後から入れた"; target = "record"; kinds = @("record", "document"); expected = $true }
        @{ name = "全部 記録まで"; target = "record"; kinds = @("record", "record"); expected = $false }
        @{ name = "区画が無い"; target = "record"; kinds = @(); expected = $false }
        @{ name = "C# の部品が使えなくなった（記録まで の区画は作り直さない）"; target = "document"; kinds = @("record", "document"); expected = $false }
    ) {
        testGramGranularityRebuild $target ([string[]]$kinds) | Should -Be $expected
    }

    It "C# の部品が書いた部分の長さと書き終えた位置が、見出しの並びと合うか（<name>）" -TestCases @(
        @{ name = "合う"; lengths = @(0, 0, 0, 0); shift = 0; expected = $true }
        @{ name = "記録の一覧の長さが違う"; lengths = @(0, 0, 0, 1); shift = 0; expected = $false }
        @{ name = "書き終えた位置が違う"; lengths = @(0, 0, 0, 0); shift = 1; expected = $false }
        @{ name = "部分の数が違う"; lengths = @(0, 0, 0); shift = 0; expected = $false }
    ) {
        $layout = newGramSegmentLayout 2 10 3 4 "record" @(@{ Tag = "RECL"; Length = 50 })
        $real = @($layout.Parts | ForEach-Object { $_.Length })
        $given = New-Object 'long[]' $lengths.Count
        for ($i = 0; $i -lt $lengths.Count; $i++) { $given[$i] = $real[$i] + $lengths[$i] }
        testGramPartsWritten $layout $given ($layout.Length - 4 + $shift) | Should -Be $expected
    }

    It "記録まで の区画は、文書の一覧の後ろに 記録の一覧・記録の表・場所の表 の順で部分を足す" {
        $layout = newGramSegmentLayout 2 10 3 4 "record" (getGramRecordParts 50 20 30)
        (@($layout.Parts | ForEach-Object { "$($_.Tag)=$($_.Length)" }) -join ",") | Should -Be "DOCS=50,DICT=28,DOCL=16,RECL=50,RECT=20,PLAC=30"
        $layout.Length | Should -Be ($layout.HeaderBytes + 50 + 28 + 16 + 50 + 20 + 30 + 4)
    }

    It "C# の部品で作るのに失敗した印があるときに、作り直しを試すか（<name>）" -TestCases @(
        @{ name = "印が無い"; failed = ""; mark = "a"; expected = $true }
        @{ name = "同じ DLL の版"; failed = "a"; mark = "a"; expected = $false }
        @{ name = "DLL の版が変わった"; failed = "a"; mark = "b"; expected = $true }
    ) {
        testGramNativeRetry $failed $mark | Should -Be $expected
    }

    It "C# の部品で作れなかったことを知らせる 1 行に、インデックス名と理由が入る" {
        getGramNativeFailedText "営業" "壊れています" | Should -BeExactly "高速化モジュールで gram 索引を作れなかったため、高速化モジュールを使わずに作りました（営業。高速化モジュールを入れ直すまで、このインデックスは作り直しません）: 壊れています"
    }

    It "区画を足した後の目録（足す・まとめ直す・目録が無かった）" {
        $toc = @{ Segments = @(@{ Name = "c0000000001.seg"; Length = 10 }); Old = @("c0000000000.seg"); Next = 2 }
        $new = @(@{ Name = "c0000000002.seg"; Length = 20 })
        $added = newGramTocAfter $toc $false @("c0000000001.seg") $new 3
        (@($added.Segments | ForEach-Object { $_.Name }) -join ",") | Should -Be "c0000000001.seg,c0000000002.seg"
        $added.Old.Count | Should -Be 0
        $added.Next | Should -Be 3
        $merged = newGramTocAfter $toc $true @("c0000000001.seg") $new 3
        (@($merged.Segments | ForEach-Object { $_.Name }) -join ",") | Should -Be "c0000000002.seg"
        ($merged.Old -join ",") | Should -Be "c0000000001.seg"
        $fresh = newGramTocAfter $null $false @() $new 3
        (@($fresh.Segments | ForEach-Object { $_.Name }) -join ",") | Should -Be "c0000000002.seg"
    }
}
