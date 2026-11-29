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

Describe "testGramIndexUsable" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "2-gram があれば使える"; word = "ab"; expected = $true }
        @{ name = "2-gram が作れない語は使えない"; word = "a"; expected = $false }
        @{ name = "正規表現から取り出した文字に 2-gram があれば使える"; word = "見積 書"; expected = $true }
        @{ name = "取り出せない正規表現は使えない"; word = ""; expected = $false }
    ) {
        testGramIndexUsable (getSearchGramValues $word) | Should -Be $expected
    }
}

Describe "区画の先頭と節の目次" -Tag Unit {
    It "版 2 の見出しと節の目次を書いて読み戻せる" {
        $bytes = convertToGramSegmentHeader @(@{ Kind = 1; Length = 100 }, @{ Kind = 2; Length = 200 }, @{ Kind = 3; Length = 0 })
        getGramSegmentHeaderSize $bytes[0..15] | Should -Be $bytes.Length
        $header = convertFromGramSegmentHeader $bytes
        $header.Version | Should -Be 2
        $header.Normalization | Should -Be 1
        $header.HeaderBytes | Should -Be (16 + 20 * 3)
        $header.Sections.Count | Should -Be 3
        $header.Sections[1].Pos | Should -Be (16 + 20 * 3)
        $header.Sections[1].Length | Should -Be 100
        $header.Sections[2].Pos | Should -Be (16 + 20 * 3 + 100)
        $header.Sections[3].Length | Should -Be 0
        $header.Length | Should -Be (16 + 20 * 3 + 300 + 4)
    }

    It "知らない種類の節を飛ばして読む" {
        $bytes = convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 }, @{ Kind = 99; Length = 50 }, @{ Kind = 2; Length = 8 })
        $header = convertFromGramSegmentHeader $bytes
        # 知らない種類の節も位置は進む。要る種類の節は、種類で引ける
        $header.Sections[2].Pos | Should -Be (16 + 20 * 3 + 8 + 50)
        $header.Sections.ContainsKey(99) | Should -BeTrue
        $header.Sections.ContainsKey(3) | Should -BeFalse
        testGramSegmentCurrent $header | Should -BeFalse
    }

    It "場所の一覧とブロック表の節があれば今の区画として使える" {
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 }, @{ Kind = 2; Length = 8 }, @{ Kind = 3; Length = 16 }, @{ Kind = 4; Length = 8 }))
        testGramSegmentCurrent $header | Should -BeTrue
        testGramSegmentCurrent $null | Should -BeFalse
    }

    It "版 1 の先頭（24 バイト）も読める。今の区画ではない" {
        $bytes = New-Object byte[] 24
        [System.Buffer]::BlockCopy([int[]]@([int]${gramSegmentMagic}, 1, 3, 20, 5, 9), 0, $bytes, 0, 24)
        getGramSegmentHeaderSize $bytes | Should -Be 24
        $header = convertFromGramSegmentHeader $bytes
        $header.Version | Should -Be 1
        $header.FileCount | Should -Be 3
        $header.Layout.Length | Should -Be (24 + 16 * 3 + 20 + 4 * 5 + 4 * 6 + 4 * 9 + 4)
        testGramSegmentCurrent $header | Should -BeFalse
    }

    It "印・版が違う、短い、数が負・節が重なる先頭は読めない" {
        convertFromGramSegmentHeader $null | Should -BeNullOrEmpty
        convertFromGramSegmentHeader ([byte[]]@(1, 2, 3)) | Should -BeNullOrEmpty
        $good = convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 })
        $badMagic = [byte[]]$good.Clone(); $badMagic[0] = 0
        convertFromGramSegmentHeader $badMagic | Should -BeNullOrEmpty
        $badVersion = [byte[]]$good.Clone(); $badVersion[4] = 9
        convertFromGramSegmentHeader $badVersion | Should -BeNullOrEmpty
        $badCount = [byte[]]$good.Clone(); $badCount[12] = 255
        convertFromGramSegmentHeader $badCount | Should -BeNullOrEmpty
        $badLength = [byte[]]$good.Clone(); $badLength[16 + 12 + 7] = 255
        convertFromGramSegmentHeader $badLength | Should -BeNullOrEmpty
        $duplicate = convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 }, @{ Kind = 1; Length = 8 })
        convertFromGramSegmentHeader $duplicate | Should -BeNullOrEmpty
        $overlap = [byte[]](convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 }, @{ Kind = 2; Length = 8 }))
        $overlap[16 + 20 + 4] = 1
        convertFromGramSegmentHeader $overlap | Should -BeNullOrEmpty
    }

    It "壊れていないかを長さ・目録の長さ・末尾の印で確かめる" {
        $header = convertFromGramSegmentHeader (convertToGramSegmentHeader @(@{ Kind = 1; Length = 8 }))
        $length = $header.Length
        $footer = [int]${gramSegmentFooter}
        testGramSegmentIntact $header $length $length $footer | Should -BeTrue
        testGramSegmentIntact $header ($length - 1) ($length - 1) $footer | Should -BeFalse
        testGramSegmentIntact $header $length ($length + 1) $footer | Should -BeFalse
        testGramSegmentIntact $header $length $length 0 | Should -BeFalse
        testGramSegmentIntact $null $length $length $footer | Should -BeFalse
    }
}

Describe "場所の一覧とブロック表の作り方" -Tag Unit {
    BeforeAll {
        function script:newPlaces {
            # text の中の場所（名前・開始行つき）を、readContentIndexPlaces と同じ形で作る
            param ($defs)
            $list = New-Object System.Collections.Generic.List[hashtable]
            foreach ($d in $defs) {
                $list.Add(@{ Book = $d.Book; Location = $d.Location; CellPrefixed = [bool]$d.Cell; FirstLine = $d.FirstLine; Start = $d.Start; End = $d.End })
            }
            return , $list
        }
    }

    It "場所の一覧を配列にして、名前は 1 回ずつ置く" {
        $data = convertToGramPlaceData (newPlaces @(
                @{ Book = "A.xlsx"; Location = "S1"; FirstLine = 1; Start = 10; End = 20 }
                @{ Book = "A.xlsx"; Location = "S2"; FirstLine = 5; Start = 30; End = 40; Cell = $true }))
        $data.Count | Should -Be 2
        $data.Names | Should -Be @("A.xlsx", "S1", "S2")
        $data.Book | Should -Be @(0, 0)
        $data.Location | Should -Be @(1, 2)
        $data.FirstLine | Should -Be @(1, 5)
        $data.Cell | Should -Be @(0, 1)
    }

    It "区画から読んだ表から、ファイルごとの場所を readContentIndexPlaces と同じ形で取り出せる" {
        $data = convertToGramPlaceData (newPlaces @(@{ Book = "A.xlsx"; Location = "S1"; FirstLine = 3; Start = 10; End = 20; Cell = $true }))
        $table = @{ FileStarts = [int[]]@(0, 0, 1); Names = $data.Names; Book = $data.Book; Location = $data.Location; Start = $data.Start; End = $data.End; FirstLine = $data.FirstLine; Cell = $data.Cell }
        (getGramFilePlaces $table 0).Count | Should -Be 0
        $places = getGramFilePlaces $table 1
        $places.Count | Should -Be 1
        $places[0].Book | Should -Be "A.xlsx"
        $places[0].Location | Should -Be "S1"
        $places[0].CellPrefixed | Should -BeTrue
        $places[0].FirstLine | Should -Be 3
        $places[0].Start | Should -Be 10
        $places[0].End | Should -Be 20
    }

    It "ブロック表のアンカー（ブロックの先頭以降で最初の行の先頭）と行番号を、全文を数えた値と合わせる" {
        # 2 つの場所。1 行 9 文字 + 改行。ブロックを 25 文字にして、行の途中・場所の境目・場所の外を通る
        $line = "abcdefgh`n"
        $first = $line * 6
        $text = "XX`n" + $first + "YY`n" + ($line * 4)
        $firstStart = 3
        $firstEnd = $firstStart + $first.Length
        $secondStart = $firstEnd + 3
        $secondEnd = $text.Length
        $data = convertToGramPlaceData (newPlaces @(
                @{ Book = "A"; Location = "S1"; FirstLine = 1; Start = $firstStart; End = $firstEnd }
                @{ Book = "A"; Location = "S2"; FirstLine = 7; Start = $secondStart; End = $secondEnd }))
        $blocks = getGramBlockAnchors $text $data 25
        $blocks.Count | Should -Be ([Math]::Ceiling($text.Length / 25))
        for ($b = 0; $b -lt $blocks.Count; $b++) {
            if ($blocks.Place[$b] -lt 0) { continue }
            $c = $blocks.Char[$b]
            $c | Should -BeGreaterOrEqual ($b * 25)
            # 行の先頭であり、その場所の中
            ($c -eq $data.Start[$blocks.Place[$b]] -or $text[$c - 1] -eq "`n") | Should -BeTrue
            $c | Should -BeLessThan $data.End[$blocks.Place[$b]]
            # 行番号は、場所の先頭から数えた値と同じ
            $k = $blocks.Place[$b]
            $expected = $data.FirstLine[$k] + ($text.Substring($data.Start[$k], $c - $data.Start[$k]).ToCharArray() | Where-Object { $_ -eq "`n" }).Count
            $blocks.Line[$b] | Should -Be $expected
        }
    }

    It "ブロック表から、文字の位置の行番号を出せる（ブロックの境目の前後・場所の先頭・末尾）" {
        $line = "abcdefgh`n"
        $first = $line * 20
        $text = "XX`n" + $first + "YY`n" + ($line * 15)
        $firstEnd = 3 + $first.Length
        $secondStart = $firstEnd + 3
        $data = convertToGramPlaceData (newPlaces @(
                @{ Book = "A"; Location = "S1"; FirstLine = 1; Start = 3; End = $firstEnd }
                @{ Book = "A"; Location = "S2"; FirstLine = 7; Start = $secondStart; End = $text.Length }))
        $blocks = getGramBlockAnchors $text $data 32
        $places = @{ Count = 2; Start = $data.Start; End = $data.End; FirstLine = $data.FirstLine }
        $positions = @(3, 31, 32, 33, 63, 64, 65, 95, 96, ($firstEnd - 1), $secondStart, ($secondStart + 1), ($secondStart + 29), ($secondStart + 30), ($text.Length - 1))
        foreach ($p in $positions) {
            $k = if ($p -lt $firstEnd) { 0 } else { 1 }
            $anchor = findGramLineAnchor $places $blocks $p 32
            $anchor.Place | Should -Be $k
            $anchor.Char | Should -BeLessOrEqual $p
            $counted = $anchor.Line + (countGramLineFeeds $text $anchor.Char $p)
            $expected = $data.FirstLine[$k] + (countGramLineFeeds $text $data.Start[$k] $p)
            $counted | Should -Be $expected
        }
        # 場所の外（メタ情報の行）は $null
        findGramLineAnchor $places $blocks 1 32 | Should -BeNullOrEmpty
    }

    It "プレビューの読み始め: 目当ての行の手前で最後のアンカーから読む" {
        $line = "abcdefgh`n"
        $text = "XX`n" + ($line * 40)
        $data = convertToGramPlaceData (newPlaces @(@{ Book = "A"; Location = "S1"; FirstLine = 1; Start = 3; End = $text.Length }))
        $blocks = getGramBlockAnchors $text $data 64
        $places = @{ Count = 1; Start = $data.Start; End = $data.End; FirstLine = $data.FirstLine }
        $start = getGramPreviewAnchor $places $blocks 0 1
        $start.Char | Should -Be 3
        $start.Line | Should -Be 1
        $late = getGramPreviewAnchor $places $blocks 0 30
        $late.Line | Should -BeGreaterThan 1
        $late.Line | Should -BeLessOrEqual 30
        # アンカーの行番号が、その位置までの改行の数と合う
        (1 + (countGramLineFeeds $text 3 $late.Char)) | Should -Be $late.Line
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
        $back.Segments[1].Name | Should -Be "g0000000003.seg"
        $back.Segments[1].Length | Should -Be 200
        $back.Old[0] | Should -Be "g0000000002.seg"
    }

    It "<name>は読めない" -TestCases @(
        @{ name = "空"; lines = @() }
        @{ name = "印が違う"; lines = @("other`t1") }
        @{ name = "版が違う"; lines = @("tebunko-gram`t3") }
        @{ name = "区画の名前が使えない"; lines = @("tebunko-gram`t1", "seg`t..\x.seg`t1") }
        @{ name = "長さが数でない"; lines = @("tebunko-gram`t1", "seg`tg0000000001.seg`tx") }
        @{ name = "長さが負"; lines = @("tebunko-gram`t1", "seg`tg0000000001.seg`t-1") }
        @{ name = "知らない行"; lines = @("tebunko-gram`t1", "foo`t1") }
        @{ name = "番号が 0"; lines = @("tebunko-gram`t1", "next`t0") }
        @{ name = "列が足りない"; lines = @("tebunko-gram`t1", "seg`tg0000000001.seg") }
    ) {
        convertFromGramToc $lines | Should -BeNullOrEmpty
    }

    It "区画の名前は g と 10 桁の数字と .seg だけ" -TestCases @(
        @{ name = "g0000000001.seg"; expected = $true }
        @{ name = "g000000001.seg"; expected = $false }
        @{ name = "G0000000001.seg"; expected = $false }
        @{ name = "g0000000001.seg.tmp"; expected = $false }
        @{ name = "..\g0000000001.seg"; expected = $false }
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
