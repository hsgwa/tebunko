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
        # 記録の表と場所の表が無い区画は、表の場所が -1（照合はその区画の文書を頭から全部読む）
        $got.RecordTablePos | Should -Be -1
        $got.PlaceTablePos | Should -Be -1
    }

    It "記録の表と場所の表があれば、その場所と長さも返す（tables が偽なら返さない: <tables>）" -TestCases @(
        @{ tables = $true }
        @{ tables = $false }
    ) {
        param ($tables)
        $layout = newGramSegmentLayout 2 10 3 4 "record" (getGramRecordParts 45 24 30)
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader $layout)
        $got = getGramRecordQueryLayout $header $tables
        $got.RecordListLength | Should -Be 45
        if ($tables) {
            $got.RecordTablePos | Should -Be $layout.Parts[4].Offset
            $got.RecordTableLength | Should -Be 24
            $got.PlaceTablePos | Should -Be $layout.Parts[5].Offset
            $got.PlaceTableLength | Should -Be 30
        } else {
            $got.RecordTablePos | Should -Be -1
            $got.RecordTableLength | Should -Be 0
            $got.PlaceTablePos | Should -Be -1
            $got.PlaceTableLength | Should -Be 0
        }
    }

    It "記録の表か場所の表の片方が無い・文書の一覧より前を指す区画は、表の場所を返さない（<name>）" -TestCases @(
        @{ name = "場所の表が無い"; parts = @(@{ Tag = "RECL"; Length = 45 }, @{ Tag = "RECT"; Length = 24 }); move = "" }
        @{ name = "記録の表が無い"; parts = @(@{ Tag = "RECL"; Length = 45 }, @{ Tag = "PLAC"; Length = 30 }); move = "" }
        @{ name = "記録の表が文書の一覧より前"; parts = @(@{ Tag = "RECL"; Length = 45 }, @{ Tag = "RECT"; Length = 24 }, @{ Tag = "PLAC"; Length = 30 }); move = "RECT" }
        @{ name = "場所の表が文書の一覧より前"; parts = @(@{ Tag = "RECL"; Length = 45 }, @{ Tag = "RECT"; Length = 24 }, @{ Tag = "PLAC"; Length = 30 }); move = "PLAC" }
    ) {
        param ($name, $parts, $move)
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader (newGramSegmentLayout 2 10 3 4 "record" $parts))
        if ($move) { $header.Parts[$move].Offset = $header.Layout.PostingsPos }
        $got = getGramRecordQueryLayout $header
        $got | Should -Not -BeNullOrEmpty
        $got.RecordTablePos | Should -Be -1
        $got.PlaceTablePos | Should -Be -1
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

    It "selectGramFiles は残したファイルごとに、決めた区画の番号と区画の中の番号を返す（区画で決めなかったものは -1）" {
        $newer = newSegment @("b.tsv", "c.tsv") 5 7 @(1)
        $older = newSegment @("a.tsv", "b.tsv", "d.tsv") 5 7 @(0, 1)
        $items = @((newItem "a.tsv"), (newItem "b.tsv"), (newItem "c.tsv"), (newItem "d.tsv" 6 7), (newItem "z.tsv"))
        $selected = selectGramFiles $items @($newer, $older)
        @($selected.Files | ForEach-Object { $_.RelPath }) -join "," | Should -Be "a.tsv,c.tsv,d.tsv,z.tsv"
        @($selected.Segments) -join "," | Should -Be "1,0,-1,-1"
        @($selected.Positions) -join "," | Should -Be "0,1,-1,-1"
    }

    It "getGramLiveFiles は載っていない・版の違うファイルを足す側に分け、区画ごとの生きている記録を数える" {
        $newer = newSegment @("b.tsv") 5 7 @()
        $older = newSegment @("a.tsv", "b.tsv", "d.tsv") 5 7 @()
        $items = @((newItem "a.tsv"), (newItem "b.tsv"), (newItem "c.tsv"), (newItem "D.tsv" 6 7))
        $live = getGramLiveFiles $items @($newer, $older)
        @($live.Todo | ForEach-Object { $_.RelPath }) -join "," | Should -Be "c.tsv,D.tsv"
        ($live.Owners -join ",") | Should -Be "1,0,-1,-1"
        # b.tsv は新しい区画のものだけが生きている。d.tsv は版が違うので古い区画の記録は生きていない
        ($live.LiveBytes -join ",") | Should -Be "7,7"
        ($live.LiveFiles -join ",") | Should -Be "1,1"
        (getGramLiveFiles $items @()).Todo.Count | Should -Be 4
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

    It "区画を足した後の目録（<name>）" -TestCases @(
        @{ name = "足すだけ"; keep = 2; segments = "c0000000001.seg,c0000000002.seg,c0000000003.seg"; old = "" }
        @{ name = "後ろの 1 つをまとめ直す"; keep = 1; segments = "c0000000001.seg,c0000000003.seg"; old = "c0000000002.seg" }
        @{ name = "全部を作り直す"; keep = 0; segments = "c0000000003.seg"; old = "c0000000001.seg,c0000000002.seg" }
    ) {
        $toc = @{ Segments = @(@{ Name = "c0000000001.seg"; Length = 10 }, @{ Name = "c0000000002.seg"; Length = 15 }); Old = @("c0000000000.seg"); Next = 3 }
        $after = newGramTocAfter $toc $keep @(@{ Name = "c0000000003.seg"; Length = 20 }) 4
        (@($after.Segments | ForEach-Object { $_.Name }) -join ",") | Should -Be $segments
        ($after.Old -join ",") | Should -Be $old
        $after.Next | Should -Be 4
    }

    It "区画を足した後の目録（目録が無かった）" {
        $fresh = newGramTocAfter $null 0 @(@{ Name = "c0000000002.seg"; Length = 20 }) 3
        (@($fresh.Segments | ForEach-Object { $_.Name }) -join ",") | Should -Be "c0000000002.seg"
        $fresh.Old.Count | Should -Be 0
    }
}

Describe "段階的なまとめ直し" -Tag Unit {
    BeforeAll {
        function script:newMergeSegment {
            # getGramMergeStart に渡す区画の大きさ
            param ([long]$live, [long]$listed = $live, [long]$postings = 10, [bool]$finer = $false)
            return @{ LiveBytes = $live; ListedBytes = $listed; Postings = $postings; Finer = $finer }
        }

        function script:newFakeSegment {
            # getGramUpdatePlan に渡す区画（items の並びのファイルを載せる。名前は大文字と小文字を区別せず昇順に並べる）
            param ([object[]]$items, [string]$granularity = "document", [long]$postingsPerByte = 0)
            $sorted = sortGramItemsByName $items
            $postings = 0L
            foreach ($item in $sorted) { $postings += [long]$item.Size }
            if ($postingsPerByte -gt 0) { $postings = [long]($postings / $postingsPerByte) }
            return @{
                Names = [string[]]@($sorted | ForEach-Object { [string]$_.RelPath })
                Ticks = [long[]]@($sorted | ForEach-Object { [long]$_.Ticks })
                Sizes = [long[]]@($sorted | ForEach-Object { [long]$_.Size })
                Header = @{ Granularity = $granularity; PostingCount = $postings }
            }
        }

        function script:invokeGramRuns {
            # インデックス作成の回を runs 回重ねたときの、getGramUpdatePlan の決めた数え直しを、ファイルを書かずにまねる。
            # 始めに base 個のファイル（大きさ size）で区画を 1 つ作り、回ごとに change（引数: ファイルの表（名前 → @{ RelPath; Ticks; Size }）・回の番号）で
            # ファイルを足す・変える・消す。区画は数えたファイルから作り、組の数（大きさ / postingsPerByte）が gramBatchPostings を超えれば分ける。
            # 回ごとの @{ Recounted; Todo; Items; Segments; Rebuild; Added（足す側のファイルの数） } の並びを返す
            param ([int]$base, [long]$size, [int]$runs, [scriptblock]$change, [long]$postingsPerByte = 100)
            $files = [ordered]@{}
            for ($i = 0; $i -lt $base; $i++) {
                $name = "base\f{0:D5}.tsv" -f $i
                $files[$name] = @{ RelPath = $name; Ticks = 1L; Size = $size }
            }
            $oldestFirst = New-Object System.Collections.Generic.List[object]
            $log = New-Object System.Collections.Generic.List[hashtable]
            for ($run = 0; $run -le $runs; $run++) {
                if ($run -gt 0) { & $change $files $run }
                $items = [object[]]@($files.Values)
                $newestFirst = [object[]]@($oldestFirst.ToArray()); [Array]::Reverse($newestFirst)
                $toc = if ($oldestFirst.Count -gt 0) { @{ Segments = @($oldestFirst | ForEach-Object { @{ Name = "x" } }) } } else { $null }
                $plan = getGramUpdatePlan $items $newestFirst $toc "document"
                $kept = @(); if ($plan.Keep -gt 0) { $kept = $oldestFirst.GetRange(0, $plan.Keep).ToArray() }
                $oldestFirst = New-Object System.Collections.Generic.List[object]
                foreach ($segment in $kept) { $oldestFirst.Add($segment) }
                $todo = [object[]]@($plan.Todo)
                if ($todo.Count -gt 0) {
                    $counts = [int[]]@($todo | ForEach-Object { [int]([long]$_.Size / $postingsPerByte) })
                    foreach ($batch in (splitGramBatches $counts)) {
                        $oldestFirst.Add((newFakeSegment $todo[$batch.Start..($batch.Start + $batch.Count - 1)] "document" $postingsPerByte))
                    }
                }
                $log.Add(@{ Recounted = $plan.Recounted; Todo = $todo.Count; Items = $items.Count; Segments = $oldestFirst.Count; Rebuild = $plan.Rebuild; Added = $todo.Count - $plan.Recounted })
            }
            return , $log.ToArray()
        }
    }

    It "getGramMergeStart: <name>" -TestCases @(
        @{ name = "足すものも空きも無ければまとめない"; sizes = @(100, 10); added = 0; expected = 2 }
        @{ name = "すぐ前の区画が足す量の ratio 倍より大きければまとめない"; sizes = @(100, 30); added = 10; expected = 2 }
        @{ name = "すぐ前の区画が ratio 倍以下ならまとめる"; sizes = @(100, 20); added = 10; expected = 1 }
        @{ name = "まとめた量を足して、さらに前へ進む"; sizes = @(200, 50, 20); added = 10; expected = 1 }
        @{ name = "いちばん古い区画も、まとめる量の ratio 倍以下ならまとめる"; sizes = @(60, 20); added = 10; expected = 0 }
        @{ name = "目録が空なら足すだけ"; sizes = @(); added = 10; expected = 0 }
    ) {
        $segments = [object[]]@($sizes | ForEach-Object { newMergeSegment $_ })
        getGramMergeStart $segments $added 2 0 | Should -Be $expected
    }

    It "getGramMergeStart: 小さい区画（floorBytes 以下）は、足す量が小さくても毎回まとめる" {
        getGramMergeStart @((newMergeSegment 1000), (newMergeSegment 30), (newMergeSegment 15)) 1 2 20 | Should -Be 1
        getGramMergeStart @((newMergeSegment 1000), (newMergeSegment 30), (newMergeSegment 15)) 1 2 0 | Should -Be 3
    }

    It "getGramMergeStart: いっぱいの区画と、作る細かさより細かい区画の手前で止める" {
        # 生きている組の数（組の数 × 生きている大きさ / 載っている大きさ）が上限の半分以上ならいっぱい
        ${gramBatchPostings} = 100
        getGramMergeStart @((newMergeSegment 10 10 50), (newMergeSegment 5)) 100 2 0 | Should -Be 1
        getGramMergeStart @((newMergeSegment 10 20 50), (newMergeSegment 5)) 100 2 0 | Should -Be 0
        getGramMergeStart @((newMergeSegment 10 10 10 $true), (newMergeSegment 5)) 100 2 0 | Should -Be 1
    }

    It "getGramMergeStart: 載っている大きさの半分以上が生きていない区画があれば、そこから後ろをまとめる（細かい区画は見ない）" {
        getGramMergeStart @((newMergeSegment 1000), (newMergeSegment 400 1000), (newMergeSegment 900)) 0 2 0 | Should -Be 1
        getGramMergeStart @((newMergeSegment 1000), (newMergeSegment 500 1000), (newMergeSegment 900)) 0 2 0 | Should -Be 3
        getGramMergeStart @((newMergeSegment 1000), (newMergeSegment 400 1000 10 $true), (newMergeSegment 900)) 0 2 0 | Should -Be 3
        getGramMergeStart @((newMergeSegment 0 1000)) 0 2 0 | Should -Be 0
    }

    It "getGramMergeStart: まとめた後の区画の数が上限にかかるなら、かからなくなるまで前へ広げる" {
        # 大きさが 3 倍ずつ育った 9 個の区画（段ではまとめない。まとめた後の数は 1）。足すと 10 個になり上限（まとめた後の数 + 8）にかかるので、
        # 後ろの 2 つと一緒にまとめて 8 個にする
        $segments = [object[]]@(8, 7, 6, 5, 4, 3, 2, 1, 0 | ForEach-Object { newMergeSegment ([long][Math]::Pow(3, $_ + 2)) })
        getGramMergeStart $segments 1 2 0 | Should -Be 7
        getGramMergeStart $segments 0 2 0 | Should -Be 9
    }

    It "testGramSegmentFull: <name>" -TestCases @(
        @{ name = "生きている組が上限の半分以上"; live = 10; listed = 10; postings = 50; expected = $true }
        @{ name = "生きている組が上限の半分より少ない"; live = 10; listed = 10; postings = 49; expected = $false }
        @{ name = "生きていない分を除くと半分より少ない"; live = 5; listed = 10; postings = 60; expected = $false }
        @{ name = "載っている大きさが 0"; live = 0; listed = 0; postings = 60; expected = $false }
    ) {
        testGramSegmentFull (newMergeSegment $live $listed $postings) 100 | Should -Be $expected
    }

    It "getGramMergeSegments は新しい順の区画を古い順の大きさにし、作る細かさより細かい区画に印を付ける" {
        $older = newFakeSegment @((newItem "a.tsv" 5 7), (newItem "b.tsv" 5 3)) "record"
        $newer = newFakeSegment @((newItem "c.tsv" 5 4)) "document"
        $live = @{ LiveBytes = [long[]]@(4, 7) }
        $list = getGramMergeSegments @($newer, $older) $live "document"
        ($list | ForEach-Object { "$($_.LiveBytes)/$($_.ListedBytes)/$($_.Postings)/$($_.Finer)" }) -join "," | Should -Be "7/10/10/True,4/4/4/False"
        (getGramMergeSegments @($newer, $older) $live "record" | ForEach-Object { $_.Finer }) -join "," | Should -Be "False,False"
    }

    It "getGramAddedBytes は、数えられない大きさのファイルを除いて足す" {
        ${contentIndexSearchMaxBytes} = 100
        getGramAddedBytes @((newItem "a.tsv" 5 40), (newItem "b.tsv" 5 101), (newItem "c.tsv" 5 100)) | Should -Be 140
        getGramAddedBytes @() | Should -Be 0
    }

    It "getGramUpdatePlan: 足すファイルと、まとめる後ろの区画に生きている記録のあるファイルだけを数え直す" {
        $items = @((newItem "a.tsv" 5 100), (newItem "b.tsv" 5 10), (newItem "c.tsv" 6 10), (newItem "d.tsv" 5 10))
        $base = newFakeSegment @((newItem "a.tsv" 5 100), (newItem "c.tsv" 5 10))
        $small = newFakeSegment @((newItem "b.tsv" 5 10))
        $toc = @{ Segments = @(@{ Name = "c0000000001.seg" }, @{ Name = "c0000000002.seg" }) }
        ${gramMergeFloorBytes} = 0
        $plan = getGramUpdatePlan $items @($small, $base) $toc "document"
        $plan.Rebuild | Should -BeFalse
        $plan.Merge | Should -BeTrue
        $plan.Keep | Should -Be 1
        $plan.Recounted | Should -Be 1
        @($plan.Todo | ForEach-Object { $_.RelPath }) -join "," | Should -Be "b.tsv,c.tsv,d.tsv"
    }

    It "getGramUpdatePlan: 名前が昇順でない区画・作る細かさにそろっていない区画があれば、全部を作り直す" {
        $items = @((newItem "a.tsv"), (newItem "b.tsv"))
        $toc = @{ Segments = @(@{ Name = "c0000000001.seg" }) }
        $unsorted = newFakeSegment @((newItem "a.tsv"), (newItem "b.tsv"))
        $unsorted.Names = [string[]]@("b.tsv", "a.tsv")
        $plan = getGramUpdatePlan $items @($unsorted) $toc "document"
        $plan.Rebuild | Should -BeTrue
        $plan.Keep | Should -Be 0
        $plan.Todo.Count | Should -Be 2
        $document = newFakeSegment @((newItem "a.tsv"), (newItem "b.tsv"))
        $plan = getGramUpdatePlan $items @($document) $toc "record"
        $plan.Rebuild | Should -BeTrue
        $plan.Recounted | Should -Be 2
        (getGramUpdatePlan $items @($document) $toc "document").Todo.Count | Should -Be 0
    }

    It "getGramUpdatePlan: 目録が無ければ全部を足す（まとめ直しではない）" {
        $plan = getGramUpdatePlan @((newItem "a.tsv"), (newItem "b.tsv")) @() $null "record"
        $plan.Rebuild | Should -BeFalse
        $plan.Merge | Should -BeFalse
        $plan.Todo.Count | Should -Be 2
        $plan.Recounted | Should -Be 0
    }

    It "インデックス作成を 100 回重ねて 1 つずつ足しても、古い大きな区画は数え直さず、区画の数も増え続けない" {
        # 300 ファイル（150 MB）の区画に、回ごとに 500 KB のファイルを 1 つ足す（100 回で 50 MB。古い区画の生きている大きさの半分に届かない）
        $log = invokeGramRuns 300 500KB 100 { param ($files, $run) $name = "new\f{0:D5}.tsv" -f $run; $files[$name] = @{ RelPath = $name; Ticks = 1L; Size = 500KB } }
        $runs = $log[1..($log.Count - 1)]
        @($runs | Where-Object { $_.Rebuild }).Count | Should -Be 0
        # 古い区画の 300 ファイルは 1 回も数え直さない（数え直すのは、その後に足したファイルだけ）
        @(for ($run = 1; $run -lt $log.Count; $run++) { if ($log[$run].Recounted -gt $run - 1) { $run } }).Count | Should -Be 0
        ($runs | ForEach-Object { $_.Segments } | Measure-Object -Maximum).Maximum | Should -BeLessOrEqual 5
        # 100 回で数え直した文書の合計は、足した文書の数（100）の数倍に収まる（全部を毎回数え直すと 3 万を超える）
        ($runs | ForEach-Object { $_.Recounted } | Measure-Object -Sum).Sum | Should -BeLessOrEqual 1000
    }

    It "同じファイルを 100 回変えても、数え直す文書の数と区画の数は増えない" {
        $log = invokeGramRuns 300 500KB 100 { param ($files, $run) $files["base\f00007.tsv"] = @{ RelPath = "base\f00007.tsv"; Ticks = [long](1 + $run); Size = 500KB } }
        $runs = $log[1..($log.Count - 1)]
        ($runs | ForEach-Object { $_.Recounted } | Measure-Object -Maximum).Maximum | Should -Be 0
        ($runs | ForEach-Object { $_.Segments } | Measure-Object -Maximum).Maximum | Should -BeLessOrEqual 2
    }

    It "全部を数え直すのは、足した量が古い区画の生きている大きさの半分に届いてから" {
        # 40 ファイル（20 MB）の区画に、回ごとに 500 KB のファイルを 1 つ足す。足した分が 10 MB（20 ファイル）に届くまでは古い区画を数え直さない
        $log = invokeGramRuns 40 500KB 30 { param ($files, $run) $name = "new\f{0:D5}.tsv" -f $run; $files[$name] = @{ RelPath = $name; Ticks = 1L; Size = 500KB } }
        $first = @(for ($run = 1; $run -lt $log.Count; $run++) { if ($log[$run].Recounted -ge 40) { $run } })[0]
        $first | Should -BeGreaterOrEqual 20
        $log[$first].Rebuild | Should -BeFalse
    }

    It "大きいインデックス（いっぱいの区画）は、足した量が増えても、いっぱいの区画を数え直さない" {
        # 組の数の上限を、古い区画がいっぱいになる大きさにする（20 MB = 組 20 万。上限 30 万の半分以上）
        ${gramBatchPostings} = 300000
        $log = invokeGramRuns 40 500KB 60 { param ($files, $run) $name = "new\f{0:D5}.tsv" -f $run; $files[$name] = @{ RelPath = $name; Ticks = 1L; Size = 500KB } }
        $runs = $log[1..($log.Count - 1)]
        @($runs | Where-Object { $_.Rebuild }).Count | Should -Be 0
        @(for ($run = 1; $run -lt $log.Count; $run++) { if ($log[$run].Recounted -gt $run - 1) { $run } }).Count | Should -Be 0
        ($runs | ForEach-Object { $_.Segments } | Measure-Object -Maximum).Maximum | Should -BeLessOrEqual 6
    }

    It "ファイルの半分を消すと、その区画の生きているファイルだけを数え直してまとめる" {
        $log = invokeGramRuns 40 500KB 2 { param ($files, $run)
            if ($run -eq 1) { for ($i = 0; $i -lt 20; $i++) { $files.Remove(("base\f{0:D5}.tsv" -f $i)) } }
            if ($run -eq 2) { for ($i = 20; $i -lt 21; $i++) { $files.Remove(("base\f{0:D5}.tsv" -f $i)) } }
        }
        # ちょうど半分が生きている間はまとめない。半分より少なくなったらまとめる
        $log[1].Todo | Should -Be 0
        $log[2].Recounted | Should -Be 19
        $log[2].Segments | Should -Be 1
    }
}
