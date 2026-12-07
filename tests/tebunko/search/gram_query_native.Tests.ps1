# gram 索引の 記録まで の区画を C# の部品（scripts\native\GramQuery.cs）で引き、同じ記録（行）が全部の節を満たす文書だけを照合する道のテスト
# （docs/design/index-data/gram-index.md「記録の一覧（RECL）」「絞りの条件」）。
#   ・行まで絞った検索の結果（ファイル名・場所・行番号）が、全部を照合した結果と、文書まで絞った結果（DLL なしの道）と同じ
#   ・候補の記録が、本文を 1 行ずつ見た答え（語を含む行）を必ず含む
#   ・記録の一覧が読めない区画・C# が使えないときは、文書の一覧だけで絞る（今と同じ）
# C# を使うテストは、scripts\native\ に DLL を置いた run（CI の「DLL あり」）だけ流す。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:putPlaces {
        # インデックス「営業」の folder に、本文インデックスのファイルを 1 つ置く（places は @{ Place; Text } の並び。Text の LF が行の境目）
        param ([string]$index, [string]$folder, [string]$bookName, [object[]]$places)
        $path = "$index\営業\$folder\content_index.xlsx.001.tsv"
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $bookName; Places = $places }))
    }

    function script:newQueryTree {
        # 語の種類ごとの当たりと外れを持つインデックスを作り、gram 索引を作る。@{ Index; Gram } を返す。
        # deflate を付けると、続いた行に同じ 2-gram が出る文書を足す（記録の一覧の塊が Deflate で縮まる）
        param ([string]$base, [switch]$deflate)
        $index = "$base\index"
        putPlaces $index "a" "A.xlsx" @(@{ Place = "S1"; Text = "契約書の送付`n関係ない行`n東京の契約書" }, @{ Place = "S2"; Text = "要約書のみ`n見積No.12345" })
        # 契約・約書の 2-gram を別々の行に持つ（文書まで では候補、行まで では外れる。散らばる組）
        putPlaces $index "b" "B.xlsx" @(@{ Place = "S"; Text = "契約期間`n要約書`n東京" })
        # 行をまたぐ語（PQR。2-gram の pq は 1 行目、qr は 2 行目にあり、文書まで では候補になるが、同じ行に全部は無い）
        putPlaces $index "c" "C.xlsx" @(@{ Place = "S"; Text = "PQ`nQR" })
        # よく出る 2-gram（ねね。区画の中でいちばん多くの記録に出る）
        $many = (@(1..60 | ForEach-Object { "ねねね$_" }) -join "`n")
        putPlaces $index "d" "D.xlsx" @(@{ Place = "S"; Text = "$many`nねねこ" })
        putPlaces $index "e" "E.xlsx" @(@{ Place = "S"; Text = "Hello World`nhello`nWORLD peace" })
        putPlaces $index "f" "F.docx" @(@{ Place = "S"; Text = "見積書`n契約`t書`nＡＢＣ abc" })
        putPlaces $index "g" "G.xlsx" @(@{ Place = "S"; Text = "まったく別の本文" })
        if ($deflate) {
            putPlaces $index "h" "H.xlsx" @(@{ Place = "S"; Text = (@(1..80 | ForEach-Object { "かきくけこさしすせそ" }) -join "`n") })
        }
        [void](updateGramIndexOf $index "$base\gram" "営業")
        return @{ Index = $index; Gram = "$base\gram" }
    }

    function script:hitKeys {
        param ($result)
        return (@($result.Hits | ForEach-Object { "$($_.RelPath):$($_.Book):$($_.Location):$($_.LineNumber)" }) -join "|")
    }

    function script:openFirstSegment {
        # gram 索引の「営業」の区画（1 つ）を開く
        param ($tree)
        $dir = "$($tree.Gram)\営業"
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        return openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
    }

    function script:queryRecords {
        # 区画を C# の部品で引き、相対パス → 候補の記録の番号（$null は全部の記録）の表を返す
        param ($segment, [object[]]$clauses)
        $answer = queryNativeGramSegment (getNativeCore) $segment.Stream (getGramRecordQueryLayout $segment.Header) $clauses $true
        $answer.Done | Should -BeTrue
        $map = @{}
        for ($k = 0; $k -lt $answer.Documents.Length; $k++) {
            $map[$segment.Names[$answer.Documents[$k]]] = $answer.Records[$k]
        }
        return @{ Map = $map; Count = $answer.RecordCount }
    }

    function script:getLinesWith {
        # 本文インデックスのファイルの、語を含む行（大文字と小文字を区別しない）の記録の番号（BOM の後を LF で分けた行の位置）。メタ情報の行は見ない
        param ([string]$path, [string]$word)
        $lines = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::Unicode).Split([char]"`n")
        $found = New-Object System.Collections.Generic.List[int]
        for ($r = 0; $r -lt $lines.Length; $r++) {
            if ($lines[$r].StartsWith([string][char]0x1E)) { continue }
            if ($lines[$r].ToLowerInvariant().Contains($word.ToLowerInvariant())) { $found.Add($r) }
        }
        return , $found.ToArray()
    }
}

Describe "記録まで の区画を C# の部品で引いて絞る" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:tree = newQueryTree "$TestDrive\query"
        $script:allFiles = (getContentIndexFiles @($script:tree.Index)).ContentIndexFiles
    }

    It "区画は 記録まで で、行まで引ける" {
        $segment = openFirstSegment $script:tree
        try {
            $segment.Header.Granularity | Should -BeExactly "record"
            getGramRecordQueryLayout $segment.Header | Should -Not -BeNullOrEmpty
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "<name>（<word>）: 行まで絞った結果が、全部を照合した結果と文書まで絞った結果と同じ" -TestCases @(
        @{ name = "1 節・散らばる組"; word = "契約書"; regex = $false }
        @{ name = "1 節・まれ"; word = "要約書"; regex = $false }
        @{ name = "1 節・2 文字"; word = "東京"; regex = $false }
        @{ name = "空白で区切った語"; word = "hello world"; regex = $false }
        @{ name = "英字の大小"; word = "WORLD"; regex = $false }
        @{ name = "全角と半角（そろえない）"; word = "ＡＢ"; regex = $false }
        @{ name = "数字"; word = "12345"; regex = $false }
        @{ name = "N5 の区切りをまたぐ語（タブ）"; word = "契約`t書"; regex = $false }
        @{ name = "よく出る 2-gram とそうでない 2-gram"; word = "ねねこ"; regex = $false }
        @{ name = "よく出る 2-gram だけ"; word = "ねね"; regex = $false }
        @{ name = "行をまたぐ語（当たらない）"; word = "PQR"; regex = $false; zero = $true }
        @{ name = "0 件"; word = "存在しない語"; regex = $false; zero = $true }
        @{ name = "取り出せる正規表現"; word = "見積.*書"; regex = $true }
        @{ name = "取り出せる正規表現（数字）"; word = "No\.\d+"; regex = $true }
        @{ name = "取り出せない正規表現"; word = "\d{5}"; regex = $true; unusable = $true }
        @{ name = "1 文字（2-gram を作れない）"; word = "ね"; regex = $false; unusable = $true }
    ) {
        param ($name, $word, $regex, $zero, $unusable)
        $simple = !$regex
        $full = searchContentIndex $word $script:allFiles $simple 0
        $record = getGramContentIndexFiles $word $simple @($script:tree.Index) $script:tree.Index $script:tree.Gram
        if ($unusable) {
            # 絞れない語は、今と同じく全部を照合する
            $record | Should -BeNullOrEmpty
            return
        }
        $record | Should -Not -BeNullOrEmpty
        # 行まで引いた（候補の記録の数がある）
        $record.Gram.Records | Should -Not -BeNullOrEmpty
        $narrow = searchContentIndex $word $record.ContentIndexFiles $simple 0
        hitKeys $narrow | Should -Be (hitKeys $full)
        if ($zero) { @($full.Hits).Count | Should -Be 0 }
        # 文書まで（DLL なしの道）で絞った結果とも同じで、照合するファイルは行まで の方が多くならない
        setNativeCoreEnabled $false
        try {
            $document = getGramContentIndexFiles $word $simple @($script:tree.Index) $script:tree.Index $script:tree.Gram
        } finally {
            setNativeCoreEnabled $true
        }
        $document | Should -Not -BeNullOrEmpty
        $document.Gram.Records | Should -BeNullOrEmpty
        hitKeys (searchContentIndex $word $document.ContentIndexFiles $simple 0) | Should -Be (hitKeys $full)
        $record.Gram.Candidates | Should -BeLessOrEqual $document.Gram.Candidates
    }

    It "散らばる組と行をまたぐ語は、文書まで では残るファイルを、行まで で外す" -TestCases @(
        @{ word = "契約書"; dropped = "営業\b\content_index.xlsx.001.tsv" }
        @{ word = "PQR"; dropped = "営業\c\content_index.xlsx.001.tsv" }
    ) {
        param ($word, $dropped)
        $record = getGramContentIndexFiles $word $true @($script:tree.Index) $script:tree.Index $script:tree.Gram
        @($record.ContentIndexFiles | ForEach-Object { $_.RelPath }) | Should -Not -Contain $dropped
        setNativeCoreEnabled $false
        try {
            $document = getGramContentIndexFiles $word $true @($script:tree.Index) $script:tree.Index $script:tree.Gram
        } finally {
            setNativeCoreEnabled $true
        }
        @($document.ContentIndexFiles | ForEach-Object { $_.RelPath }) | Should -Contain $dropped
    }

    It "候補の記録は、語を含む行を必ず含む（<word>）" -TestCases @(
        @{ word = "契約書" }
        @{ word = "要約書" }
        @{ word = "東京" }
        @{ word = "hello" }
        @{ word = "World" }
        @{ word = "ねねこ" }
        @{ word = "ねね" }
        @{ word = "見積" }
    ) {
        param ($word)
        $segment = openFirstSegment $script:tree
        try {
            $answer = queryRecords $segment @(, (newSearchFilter $word $true).Clauses[0].Grams)
        } finally {
            closeGramSegments @($segment)
        }
        foreach ($item in $script:allFiles) {
            $lines = getLinesWith $item.Path $word
            if ($lines.Length -eq 0) { continue }
            $answer.Map.ContainsKey($item.RelPath) | Should -BeTrue -Because "$($item.RelPath) に「$word」がある"
            $records = $answer.Map[$item.RelPath]
            if ($null -eq $records) { continue }
            foreach ($r in $lines) { $records | Should -Contain $r }
        }
    }

    It "候補の記録は、同じ行に 2-gram が全部ある行だけ（よく出る 2-gram だけの語は文書の全部の記録）" {
        $segment = openFirstSegment $script:tree
        try {
            $contract = queryRecords $segment @(, (newSearchFilter "契約書" $true).Clauses[0].Grams)
            $frequent = queryRecords $segment @(, (newSearchFilter "ねね" $true).Clauses[0].Grams)
        } finally {
            closeGramSegments @($segment)
        }
        # 営業\a の記録: 0 版・1 ファイル名・2 種類・3〜4 シートのメタ情報・5 契約書の送付・6 関係ない行・7 東京の契約書
        $aRel = "営業\a\content_index.xlsx.001.tsv"
        $aLines = getLinesWith "$($script:tree.Index)\$aRel" "契約書"
        (@($contract.Map[$aRel]) -join ",") | Should -Be ($aLines -join ",")
        @($contract.Map.Keys | Sort-Object) | Should -Be @($aRel)
        $dRel = "営業\d\content_index.xlsx.001.tsv"
        @($frequent.Map.Keys) | Should -Be @($dRel)
        $frequent.Map[$dRel] | Should -BeNullOrEmpty
        $frequent.Count | Should -BeGreaterThan 60
    }

    It "複数の節は、同じ行が全部の節を満たす記録だけ" {
        $segment = openFirstSegment $script:tree
        try {
            $both = queryRecords $segment @((newSearchFilter "契約書" $true).Clauses[0].Grams, (newSearchFilter "東京" $true).Clauses[0].Grams)
        } finally {
            closeGramSegments @($segment)
        }
        # 営業\b は 契約・約書・東京 を全部持つが、別々の行。営業\a は「東京の契約書」の 1 行だけ
        $aRel = "営業\a\content_index.xlsx.001.tsv"
        @($both.Map.Keys) | Should -Be @($aRel)
        (@($both.Map[$aRel]) -join ",") | Should -Be ((getLinesWith "$($script:tree.Index)\$aRel" "東京の契約書") -join ",")
        $both.Count | Should -Be 1
    }

    It "開いた区画の入れ物を使っても、2 回目の検索で同じ候補になる（記録の一覧の確かめは 1 回だけ）" {
        $cache = newGramSegmentCache
        $first = getGramContentIndexFiles "契約書" $true @($script:tree.Index) $script:tree.Index $script:tree.Gram -segmentCache $cache
        $items = @(getGramSegmentCacheItems $cache)
        $items.Count | Should -Be 1
        $items[0].Segment.RecordChecked | Should -BeTrue
        $second = getGramContentIndexFiles "契約書" $true @($script:tree.Index) $script:tree.Index $script:tree.Gram -segmentCache $cache
        (@($second.ContentIndexFiles | ForEach-Object { $_.RelPath }) -join ";") | Should -Be (@($first.ContentIndexFiles | ForEach-Object { $_.RelPath }) -join ";")
        $second.Gram.Records | Should -Be $first.Gram.Records
    }

    It "記録の一覧が決まりに合わない区画は、覚えて文書の一覧だけで絞る（<name>）" -TestCases @(
        @{ name = "よく出る 2-gram の数が 2-gram の数を超える"; at = "frequent"; word = "契約書" }
        @{ name = "長さ 0 の塊の数がよく出る 2-gram の数と違う"; at = "count"; word = "契約書" }
        @{ name = "長さ 0 の塊の数が違う区画を、0 件の語の後に引く"; at = "count"; word = "契約書"; first = "存在しない語" }
        @{ name = "塊の縮め方を知らない"; at = "block"; word = "契約書" }
        @{ name = "項目が塊の外に出る"; at = "entry"; word = "契約書" }
        @{ name = "記録の番号が記録の数以上"; at = "record"; word = "契約書" }
        @{ name = "可変長の符号が 5 バイトを超える"; at = "varint"; word = "契約書" }
        @{ name = "Deflate の中身が壊れている"; at = "deflate"; word = "かきくけこさしすせそ" }
        @{ name = "Deflate で戻した長さが違う"; at = "length"; word = "かきくけこさしすせそ" }
    ) {
        param ($name, $at, $word, $first)
        $tree = newQueryTree "$TestDrive\broken$([guid]::NewGuid().ToString('N'))" -deflate:($at -in @("deflate", "length"))
        $dir = "$($tree.Gram)\営業"
        $path = "$dir\$((readGramToc $dir).Segments[0].Name)"
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $header = convertFromGramSegmentHeader $bytes
        $recl = $header.Parts["RECL"].Offset
        $g = $header.GramCount
        $blocksPos = $recl + 16 + 8 * $g
        # 「契約」の塊の位置（そのまま の塊。中身は 営業\a・営業\b・営業\f の項目の順で、営業\a の項目は 長さ・記録 5・記録 7 の差分）
        $segment = openFirstSegment $tree
        try { $number = findGramInSegment $segment ((newSearchFilter "契約書" $true).Clauses[0].Grams[0]) } finally { closeGramSegments @($segment) }
        $contract = $blocksPos + [System.BitConverter]::ToInt64($bytes, $recl + 8 + 8 * $number)
        $bytes[$contract] | Should -Be 0
        switch ($at) {
            "frequent" { [System.Array]::Copy([System.BitConverter]::GetBytes([int]($g + 1)), 0, $bytes, $recl + 4, 4) }
            "count" { [System.Array]::Copy([System.BitConverter]::GetBytes([int]([System.BitConverter]::ToInt32($bytes, $recl + 4) + 1)), 0, $bytes, $recl + 4, 4) }
            "block" { $bytes[$contract] = 9 }
            "entry" { $bytes[$contract + 1] = 0x7F }
            "record" { $bytes[$contract + 2] = 0x7F }
            "varint" { for ($k = 1; $k -le 6; $k++) { $bytes[$contract + $k] = 0x80 } }
            default {
                # Deflate の塊を全部壊す（中身の頭を知らない縮め方の値にする・名乗る長さを 1 ずらす）
                $broken = 0
                for ($t = 0; $t -lt $g; $t++) {
                    $start = [System.BitConverter]::ToInt64($bytes, $recl + 8 + 8 * $t)
                    if ([System.BitConverter]::ToInt64($bytes, $recl + 16 + 8 * $t) -eq $start -or $bytes[$blocksPos + $start] -ne 1) { continue }
                    $p = $blocksPos + $start + 1
                    if ($at -eq "length") {
                        $bytes[$p] = $(if (($bytes[$p] -band 0x7F) -gt 0) { $bytes[$p] - 1 } else { $bytes[$p] + 1 })
                    } else {
                        while ($bytes[$p] -band 0x80) { $p++ }
                        $bytes[$p + 1] = 0xFF
                    }
                    $broken++
                }
                $broken | Should -BeGreaterThan 0
            }
        }
        [System.IO.File]::WriteAllBytes($path, $bytes)
        $files = (getContentIndexFiles @($tree.Index)).ContentIndexFiles
        $cache = newGramSegmentCache
        if ($first) { [void](getGramContentIndexFiles $first $true @($tree.Index) $tree.Index $tree.Gram -segmentCache $cache) }
        $got = getGramContentIndexFiles $word $true @($tree.Index) $tree.Index $tree.Gram -segmentCache $cache
        $got | Should -Not -BeNullOrEmpty
        $got.Gram.Records | Should -BeNullOrEmpty
        # 読めなかった区画として覚える（次の検索でも C# に渡さない）
        @(getGramSegmentCacheItems $cache)[0].Segment.RecordUnreadable | Should -BeTrue
        if ($word -eq "契約書") {
            # 文書まで で絞るので、散らばる組のファイル（営業\b）も残る
            @($got.ContentIndexFiles | ForEach-Object { $_.RelPath }) | Should -Contain "営業\b\content_index.xlsx.001.tsv"
        }
        $full = searchContentIndex $word $files $true 0
        @($full.Hits).Count | Should -BeGreaterThan 0
        hitKeys (searchContentIndex $word $got.ContentIndexFiles $true 0) | Should -Be (hitKeys $full)
    }
}

Describe "C# の部品が使えないときの 記録まで の区画（tests\testdata\compat\gram\v2-record）" -Tag Io {
    It "C# の部品が無ければ、記録まで の区画も文書の一覧だけで絞る" {
        $dir = "${testDataDir}\compat\gram\v2-record"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            $candidates = getGramQueryCandidates $segment (newSearchFilter "モニター" $true) $null
            (@($candidates | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
            $segment.Records | Should -BeNullOrEmpty
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "C# の部品が例外を出したら、文書の一覧だけで絞る" {
        $dir = "${testDataDir}\compat\gram\v2-record"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            Mock queryNativeGramSegment { throw "読めません" }
            $candidates = getGramQueryCandidates $segment (newSearchFilter "モニター" $true) ([pscustomobject]@{ Contract = 3 })
            (@($candidates | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
            $segment.Records | Should -BeNullOrEmpty
            $segment.RecordUnreadable | Should -BeNullOrEmpty
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "C# の部品が記録の一覧を読めなかった区画は覚えて、次から C# に渡さない" {
        $dir = "${testDataDir}\compat\gram\v2-record"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            Mock queryNativeGramSegment { [pscustomobject]@{ Done = $false; Reason = "壊れている" } }
            $core = [pscustomobject]@{ Contract = 3 }
            [void](getGramQueryCandidates $segment (newSearchFilter "モニター" $true) $core)
            $segment.RecordUnreadable | Should -BeTrue
            $candidates = getGramQueryCandidates $segment (newSearchFilter "モニター" $true) $core
            (@($candidates | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
            Should -Invoke queryNativeGramSegment -Times 1 -Exactly
        } finally {
            closeGramSegments @($segment)
        }
    }
}
