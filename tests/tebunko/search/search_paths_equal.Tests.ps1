# 検索の経路どうしの結果が同じことを、場面の表で確かめるテスト。
# 全文の経路（すべての本文インデックスのファイルを照合）と gram の経路（gram 索引で絞ったファイルだけを照合。
# 索引で絞れないときは全部を照合）で、ヒットの行・行番号・順番・総数が同じになる。
# 後から検索の経路を足すとき（位置の経路など）は、runSearchPaths に経路を足して、同じ表で確かめる。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:putPathsBook {
        # インデックス「営業」の中に、本文インデックスのファイルを 1 つ置く（folder はインデックス内のフォルダ）
        param ([string]$root, [string]$folder, [string]$bookName, [object[]]$places)
        $extension = [System.IO.Path]::GetExtension($bookName).TrimStart(".")
        $path = "$root\営業\$folder\content_index.$extension.001.tsv"
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $bookName; Places = $places }))
        return $path
    }

    function script:getPathsHitKeys {
        param ($result)
        return (@($result.Hits | ForEach-Object { "$($_.RelPath):$($_.Book):$($_.Location):$($_.LineNumber):$($_.Line)" }) -join "|")
    }

    function script:runSearchPaths {
        # 経路ごとに同じ検索をして返す。Full = 全文の経路、Gram = gram の経路（1 回目）、GramCached = gram の経路（同じキャッシュで 2 回目）
        param ([string]$index, [string]$gram, [string]$word, [hashtable]$option)
        $simple = if ($option.ContainsKey("Simple")) { [bool]$option.Simple } else { $true }
        $case = [bool]$option.Case
        $limit = [int]$option.Limit
        $shapes = ($option.Shapes -ne $false)
        $comments = ($option.Comments -ne $false)
        $filter = [string]$option.Filter
        $all = (getContentIndexFiles @($index)).ContentIndexFiles
        $full = searchContentIndex $word $all $simple $limit $null $case $filter -includeShapes $shapes -includeComments $comments
        $narrow = getGramContentIndexFiles $word $simple @($index) $index $gram
        $files = @(if ($null -eq $narrow) { $all } else { $narrow.ContentIndexFiles })
        $cache = newTsvTextCache
        $first = searchContentIndex $word $files $simple $limit $null $case $filter -cache $cache -includeShapes $shapes -includeComments $comments
        $second = searchContentIndex $word $files $simple $limit $null $case $filter -cache $cache -includeShapes $shapes -includeComments $comments
        return @{ Full = $full; Gram = $first; GramCached = $second; Narrow = $narrow; Scanned = $files.Count; All = $all.Count }
    }

    function script:getBodyPosition {
        # 本文インデックスのファイルの文字列の中の、語の最初の位置（偶数・奇数の確かめ用）
        param ([string]$path, [string]$word)
        return (readContentIndexText $path).IndexOf($word, [System.StringComparison]::OrdinalIgnoreCase)
    }

    function script:newTextLines {
        # 1 行 99 文字 + 改行の行を count 行つなぐ（ブロックの境目まで文字数を稼ぐ）
        param ([int]$count)
        return ((1..$count | ForEach-Object { "x" * 99 }) -join "`n")
    }

    $script:other = @{ Folder = "z"; Book = "Z.xlsx"; Places = @(@{ Place = "S"; Text = "関係のない本文です" }) }
}

Describe "検索の経路どうしで結果が同じ" -Tag Io {
    It "<name> で gram の経路と全文の経路の結果が同じ" -TestCases @(
        @{ name = "偶数位置の一致"; word = "見積書"; parity = 0; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = ("a" * $pad) + "見積書の確認です" }) }, $script:other) } }
        @{ name = "奇数位置の一致"; word = "見積書"; parity = 1; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = ("a" * $pad) + "見積書の確認です" }) }, $script:other) } }
        @{ name = "3 文字の語"; word = "請求書"; min = 2; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "請求書を送る`n請求書の控え" }) }, $script:other) } }
        @{ name = "4 文字の語"; word = "請求書類"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "請求書類を送る`n請求書の控え" }) }, $script:other) } }
        @{ name = "2 文字の語（組でファイルを絞る）"; word = "請求"; min = 2; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "請求書を送る`n請求書の控え" }) }, $script:other) } }
        @{ name = "空白を含む語"; word = "見積 確認"; min = 0; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "見積 確認 の行`n見積確認" }) }, $script:other) } }
        @{ name = "ファイルの先頭の一致"; word = "先頭の語"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "先頭の語から始まる`n二行目" }) }, $script:other) } }
        @{ name = "ファイルの末尾の一致（改行なし）"; word = "末尾の語"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "一行目`n末尾の語" }) }, $script:other) } }
        @{ name = "ブロック（32,768 文字）の境目をまたぐ一致"; word = "境目の語"; at = 32766; min = 1; opt = @{}
            make = {
                param ($pad)
                # 一致の最初の位置が 32,766 文字目になるよう、一致の前の文字数（pad）で調整する（4 文字の語が 32,768 文字目をまたぐ）
                $head = "一行目`n" + (newTextLines 300) + "`n" + ("y" * $pad)
                , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = $head + "境目の語が続く行`n最後の行" }) }, $script:other)
            } }
        @{ name = "場所の境目（前の場所の最後と次の場所の最初）"; word = "場所の語"; min = 2; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S1"; Text = "最後に場所の語" }, @{ Place = "S2"; Text = "場所の語から始まる" }) }, $script:other) } }
        @{ name = "メタ情報の行（ファイル名・場所の名前）だけに一致する語"; word = "メタ専用名"; min = 0; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "メタ専用名.xlsx"; Places = @(@{ Place = "メタ専用名シート"; Text = "本文には無い" }) }, $script:other) } }
        @{ name = "Excel の図形とコメント（セル番地つきの行）"; word = "注記の語"; min = 3; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "注記の語 本体" }, @{ Place = "S[図形]"; Text = "A1`t注記の語 図形`nB2`t図形の別行" }, @{ Place = "S[コメント]"; Text = "C3`t注記の語 コメント" }) }, $script:other) } }
        @{ name = "図形を除く"; word = "注記の語"; min = 2; opt = @{ Shapes = $false }
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "注記の語 本体" }, @{ Place = "S[図形]"; Text = "A1`t注記の語 図形" }, @{ Place = "S[コメント]"; Text = "C3`t注記の語 コメント" }) }, $script:other) } }
        @{ name = "図形もコメントも除く"; word = "注記の語"; min = 1; opt = @{ Shapes = $false; Comments = $false }
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "注記の語 本体" }, @{ Place = "S[図形]"; Text = "A1`t注記の語 図形" }, @{ Place = "S[コメント]"; Text = "C3`t注記の語 コメント" }) }, $script:other) } }
        @{ name = "セル番地だけに一致する語（図形の行）"; word = "A1"; min = 0; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S[図形]"; Text = "A1`t本文の別の語" }) }, $script:other) } }
        @{ name = "大文字と小文字を区別しない"; word = "hello"; min = 3; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "Hello World`nhello world`nHELLO WORLD" }) }, $script:other) } }
        @{ name = "大文字と小文字を区別する"; word = "Hello"; min = 1; opt = @{ Case = $true }
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "Hello World`nhello world`nHELLO WORLD" }) }, $script:other) } }
        @{ name = "1 行に 2 回一致する"; word = "見積書"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "見積書と見積書の比較`n別の行" }) }, $script:other) } }
        @{ name = "複数のファイル（順番）"; word = "共通語"; min = 4; opt = @{}
            make = { param ($pad) , @(@{ Folder = "b"; Book = "B.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 B" }) }, @{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 A1`n共通語 A2" }) }, @{ Folder = "c"; Book = "C.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 C" }) }, $script:other) } }
        @{ name = "件数の上限ちょうど"; word = "共通語"; min = 4; opt = @{ Limit = 4 }
            make = { param ($pad) , @(@{ Folder = "b"; Book = "B.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 B" }) }, @{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 A1`n共通語 A2" }) }, @{ Folder = "c"; Book = "C.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 C" }) }, $script:other) } }
        @{ name = "件数の上限を超える"; word = "共通語"; min = 4; opt = @{ Limit = 2 }
            make = { param ($pad) , @(@{ Folder = "b"; Book = "B.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 B" }) }, @{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 A1`n共通語 A2" }) }, @{ Folder = "c"; Book = "C.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 C" }) }, $script:other) } }
        @{ name = "ファイルの種類で絞る"; word = "共通語"; min = 1; opt = @{ Filter = "*.docx" }
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "共通語 A" }) }, @{ Folder = "d"; Book = "D.docx"; Places = @(@{ Place = "S"; Text = "共通語 D" }) }, $script:other) } }
        @{ name = "正規表現（必ず含まれる文字で絞る）"; word = "見積.書"; min = 1; opt = @{ Simple = $false }
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "見積の書 見積書 見積 書" }) }, $script:other) } }
        @{ name = "頻出の組だけの語（全文の経路に落ちる）"; word = "あああ"; min = 1; opt = @{}; full = $true
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = ((1..30 | ForEach-Object { "ああああああああああ" }) -join "`n") }) }, @{ Folder = "b"; Book = "B.xlsx"; Places = @(@{ Place = "S"; Text = "あああ と いろは" }) }, $script:other) } }
        @{ name = "軸の位置が閾値を超える（全文の経路に落ちる）"; word = "請求書"; min = 2; opt = @{}; full = $true; axisLimit = 1
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "請求書を送る`n請求書の控え" }) }, @{ Folder = "b"; Book = "B.xlsx"; Places = @(@{ Place = "S"; Text = "請求書 B" }) }, $script:other) } }
        @{ name = "空白で区切った長い部分を含む語"; word = "見積 確認書"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "見積 確認書 の行`n見積確認書`n見積 確認書" }) }, $script:other) } }
        @{ name = "場所が複数あり、同じ行番号が別の場所に出る"; word = "共通語"; min = 3; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S1"; Text = "1`n共通語 S1" }, @{ Place = "S2"; Text = "共通語 S2`n2" }, @{ Place = "S3"; Text = "1`n2`n共通語 S3" }) }, $script:other) } }
        @{ name = "区画より新しいファイル（索引のあとで語が入った）"; word = "後から入る語"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "最初は別の本文" }) }, $script:other) }
            after = { param ($index) putPathsBook $index "a" "A.xlsx" @(@{ Place = "S"; Text = "後から入る語に書き換えた" }) | Out-Null } }
        @{ name = "区画に載っていないファイル"; word = "新しい語"; min = 1; opt = @{}
            make = { param ($pad) , @(@{ Folder = "a"; Book = "A.xlsx"; Places = @(@{ Place = "S"; Text = "最初は別の本文" }) }, $script:other) }
            after = { param ($index) putPathsBook $index "n" "N.xlsx" @(@{ Place = "S"; Text = "新しい語を含む" }) | Out-Null } }
    ) {
        $base = "$TestDrive\p$([guid]::NewGuid().ToString('N'))"
        $index = "$base\index"
        $gram = "$base\gram"
        $build = {
            param ($pad)
            foreach ($book in (& $make $pad)) { putPathsBook $index $book.Folder $book.Book $book.Places | Out-Null }
        }
        & $build 0
        # ブロックの境目の行は、語の最初の位置が表の at になるよう、語の前の文字数を足して作り直す
        if ($null -ne $at) {
            $path = "$index\営業\a\content_index.xlsx.001.tsv"
            & $build ($at - (getBodyPosition $path $word))
            (getBodyPosition $path $word) | Should -Be $at
        }
        # 偶数・奇数の行は、語の最初の位置の偶奇が表のとおりになるまで、先頭に 1 文字足して作り直す
        if ($null -ne $parity) {
            $position = getBodyPosition "$index\営業\a\content_index.xlsx.001.tsv" $word
            if (($position % 2) -ne $parity) { & $build 1 }
            ((getBodyPosition "$index\営業\a\content_index.xlsx.001.tsv" $word) % 2) | Should -Be $parity
        }
        [void](updateGramIndexOf $index $gram "営業")
        if ($null -ne $after) { & $after $index }

        if ($null -ne $axisLimit) { ${gramPositionAxisLimit} = $axisLimit }
        $r = runSearchPaths $index $gram $word $opt
        $r.Full.HitTotal | Should -BeGreaterOrEqual $min
        $fullKeys = getPathsHitKeys $r.Full
        (getPathsHitKeys $r.Gram) | Should -Be $fullKeys
        (getPathsHitKeys $r.GramCached) | Should -Be $fullKeys
        $r.Gram.HitTotal | Should -Be $r.Full.HitTotal
        $r.GramCached.HitTotal | Should -Be $r.Full.HitTotal
        $r.Gram.Truncated | Should -Be $r.Full.Truncated
        $r.Gram.Cancelled | Should -BeFalse
        # 位置の経路を使える語は、使っている。頻出だけ（少ないデータでは、最も多い組が頻出になる）・軸が多い・3 文字以上の部分が無い語・正規表現・区画に無いファイルは、全文の経路で照合する
        $positionFiles = if ($null -ne $r.Narrow) { $r.Narrow.Gram.PositionFiles } else { 0 }
        if ($full -or $name -like "2 文字*" -or $name -like "正規表現*" -or $name -like "区画*" -or $name -like "メタ*" -or $name -like "セル番地*" -or $name -like "空白を含む語*" -or $name -like "1 行に 2 回*") {
            $positionFiles | Should -Be 0
        } else {
            $positionFiles | Should -BeGreaterThan 0
        }
        # 索引で絞った経路は、全部を照合する経路より少ないファイルを読む（絞れない語を除く）
        if ($name -like "2 文字*" -or $name -like "3 文字*" -or $name -like "ファイルの先頭*") {
            $r.Scanned | Should -BeLessThan $r.All
        }
    }
}

Describe "位置の経路: 大きいファイルで、全文の経路と結果が同じ" -Tag Io {
    BeforeAll {
        $script:bigBase = "$TestDrive\big"
        $script:bigIndex = "$script:bigBase\index"
        $script:bigGram = "$script:bigBase\gram"
        # 決まった乱数で、3 文字の語を 400 種類つくり、1 行 6 語の行を並べる（ブロック 32,768 文字を何回もまたぐ）
        $random = New-Object System.Random 20261130
        $kana = "あいうえおかきくけこさしすせそたちつてとなにぬねのはひふへほ".ToCharArray()
        $vocabulary = @(1..400 | ForEach-Object { -join (1..3 | ForEach-Object { $kana[$random.Next($kana.Length)] }) })
        foreach ($file in 1..3) {
            $lines = foreach ($i in 1..2500) { (1..6 | ForEach-Object { $vocabulary[$random.Next($vocabulary.Count)] }) -join " " }
            putPathsBook $script:bigIndex "f$file" "F$file.xlsx" @(@{ Place = "S"; Text = ($lines -join "`n") }, @{ Place = "S[図形]"; Text = "A1`t$($vocabulary[$file])`nB2`t$($vocabulary[$file + 10])" }) | Out-Null
        }
        [void](updateGramIndexOf $script:bigIndex $script:bigGram "営業")
        $sample = ((readContentIndexText (findContentIndexFiles $script:bigIndex "営業" $true)[0].Path) -split "`n" | Where-Object { $_.Length -gt 12 -and $_[0] -ne [char]0x1E })[100]
        $script:bigWords = @($vocabulary[0], $vocabulary[7], $vocabulary[100], $vocabulary[250], $vocabulary[399], $sample.Substring(0, 7), $sample.Substring(2, 9))
    }

    It "<word> は、位置の経路と全文の経路で、行・行番号・順番・総数が同じ" -TestCases @(
        @{ index = 0 }, @{ index = 1 }, @{ index = 2 }, @{ index = 3 }, @{ index = 4 }, @{ index = 5 }, @{ index = 6 }
    ) {
        $word = $script:bigWords[$index]
        foreach ($case in @($false, $true)) {
            $r = runSearchPaths $script:bigIndex $script:bigGram $word @{ Case = $case }
            (getPathsHitKeys $r.Gram) | Should -Be (getPathsHitKeys $r.Full)
            $r.Gram.HitTotal | Should -Be $r.Full.HitTotal
            $r.Full.HitTotal | Should -BeGreaterThan 0
        }
    }

    It "位置の経路は、全文の経路より少ない文字を読む（照合するファイルの本文は、行だけを集めたものになる）" {
        $narrow = getGramContentIndexFiles $script:bigWords[2] $true @($script:bigIndex) $script:bigIndex $script:bigGram
        $narrow.Gram.PositionFiles | Should -BeGreaterThan 0
        $narrow.Gram.AxisTotal | Should -BeGreaterThan 0
        $item = @($narrow.ContentIndexFiles | Where-Object { $null -ne $_.GramPositions })[0]
        $candidate = getGramCandidateText $item
        $candidate | Should -Not -BeNullOrEmpty
        $candidate.Text.Length | Should -BeLessThan ((readContentIndexText $item.Path).Length / 4)
    }

    It "位置の経路で Stop を立てると、途中のヒットを入れない" {
        $narrow = getGramContentIndexFiles $script:bigWords[2] $true @($script:bigIndex) $script:bigIndex $script:bigGram
        $stop = @{ Stop = $true }
        $result = searchContentIndex $script:bigWords[2] @($narrow.ContentIndexFiles) $true 0 $stop
        $result.Cancelled | Should -BeTrue
        $result.Hits.Count | Should -Be 0
        $item = @($narrow.ContentIndexFiles | Where-Object { $null -ne $_.GramPositions })[0]
        (getGramCandidateText $item $stop).Text | Should -Be ""
    }
}

Describe "語を伸ばした検索（Narrowed）が、位置の経路でも全体の検索と同じ" -Tag Io {
    It "見積 → 見積書 は、前の結果の範囲から絞った結果が、位置の経路で探し直した結果と同じ" {
        $dir = "$TestDrive\narrow"
        $work = [Workspace]::new($dir)
        foreach ($folder in "a", "b", "c") {
            putPathsBook $work.IndexDir $folder "$folder.xlsx" @(@{ Place = "S"; Text = "見積書を送る`n見積について`n$folder の見積書類と見積書" }) | Out-Null
        }
        putPathsBook $work.IndexDir "z" "z.xlsx" @(@{ Place = "S"; Text = "関係のない本文" }) | Out-Null
        [void](updateGramIndexOf $work.IndexDir $work.GramDir "営業")
        $state = @{ Record = $null }
        $first = newSearchRequest "見積" $true @($work.IndexDir) 10000 @{} $dir
        invokeSearchRequest $first $null $null $state
        $narrow = newSearchRequest "見積書" $true @($work.IndexDir) 10000 @{} $dir
        invokeSearchRequest $narrow $null $null $state
        $full = newSearchRequest "見積書" $true @($work.IndexDir) 10000 @{} $dir
        invokeSearchRequest $full
        $narrow.Narrowed | Should -BeTrue
        $keys = {
            param ($request)
            $list = New-Object System.Collections.Generic.List[string]
            $hit = $null
            while ($request.Queue.TryDequeue([ref]$hit)) { $list.Add("$($hit.RelPath)|$($hit.Location)|$($hit.LineNumber)|$($hit.Line)") }
            return ($list -join "`n")
        }
        $fullKeys = & $keys $full
        $fullKeys | Should -Not -BeNullOrEmpty
        & $keys $narrow | Should -Be $fullKeys
        $full.HitTotal | Should -Be $narrow.HitTotal
    }
}
