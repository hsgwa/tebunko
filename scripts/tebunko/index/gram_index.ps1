# 2-gram の索引（gram 索引）の決まり（判断層。ファイルにも画面にも触らない）。
# 検索のたびに本文インデックスのファイルを全部読まないよう、本文インデックスのファイルごとの 2-gram を自前の索引に持ち、
# 検索語のすべての 2-gram を含むファイルだけを照合する（search/search_gram.ps1 の getSearchGramValues）。
# 検索語を含むファイルには、検索語のすべての 2-gram が必ず入っているため、絞っても結果は変わらない。
# 索引が使えないとき・ファイルが変わったとき・索引に無いファイルは、必ず照合する側に倒す（漏れさせない）。
# ファイルの読み書きは gram_index_store.ps1（状態層）、検索への組み込みは gram_search.ps1 が行う。
#
# 索引はインデックス名ごとのフォルダ（store\gram\<インデックス名>\）に、区画（segment）のファイルと目録（toc.tsv）を置く。
# 区画は 1 回のインデックス作成で増えた分を 1 つずつ足したもので、区画が多くなったら作り直して 1 つにまとめる。
# 同じファイルが新しい区画にも載っていれば、新しい区画の方が正しい（古い区画の行は使わない）。

# 区画のファイルの先頭と末尾の印（リトルエンディアンの 4 バイト。"TBGR"・"TBGE"）と、形式の版
${gramSegmentMagic}  = 0x52474254
${gramSegmentFooter} = 0x45474254
${gramSegmentVersion} = 2
# 前の版（版 1）の区画の先頭は 24 バイトの固定長。版 1 の区画は、ファイルの絞り込みにだけ使い、次のインデックス作成で版 2 に作り直す
${gramSegmentLegacyVersion} = 1
${gramLegacyHeaderBytes} = 24
# 版 2 の先頭: 印・版・正規化の版・節の数（int32 × 4）に、節の目次（節ごとに 種類 int32・位置 int64・長さ int64）が続く
${gramSegmentFixedBytes} = 16
${gramSectionEntryBytes} = 20
${gramSectionMax} = 64
# 正規化の版（1 = ToLowerInvariant だけ。表記ゆれを入れたら上げる）
${gramNormalizationVersion} = 1
# 節の種類。知らない種類の節は読み飛ばす（節を足しても版は上げない）
${gramSectionFiles} = 1
${gramSectionPairs} = 2
${gramSectionPlaces} = 3
${gramSectionBlocks} = 4
# ブロック表の 1 ブロックの文字数（本文は UTF-16LE のため 64KB）
${gramBlockChars} = 32768
# 節 5（組の表）・節 6（位置の並び）。位置の並びは、偶数位置の組だけを (組 << 32) | 位置 の uint64 で昇順に並べ、4,096 件ごとのブロックに分けて Deflate で圧縮する
${gramSectionGramTable} = 5
${gramSectionPositions} = 6
${gramPositionBlockEntries} = 4096
# 頻出の組（区画の中の出現数で上位この割合）は位置を持たない。軸の並びの位置の合計がこの数を超えたら、全文の経路に落とす。軸と一緒に確かめる組の最大数
${gramFrequentRatio} = 0.005
${gramPositionAxisLimit} = 500000
${gramPositionMaxOthers} = 4

# 目録の名前と、1 行目の印
${gramTocFileName} = "toc.tsv"
${gramTocMark} = "tebunko-gram"
${gramSegmentFilePattern} = "g*.seg"

# 区画の数の上限（超えたらまとめ直す）と、1 つの区画に入れる 2-gram の組の数の上限（作るときのメモリを抑える）
${gramSegmentLimit} = 8
${gramBatchPostings} = 12000000

function testGramIndexUsable {
    # gram 索引で絞れるか。検索語（正規表現なら必ず含まれる文字）から 2-gram を作れるとき（grams は getSearchGramValues の結果）だけ $true
    param (
        [uint32[]]$grams
    )

    return ($grams.Count -gt 0)
}

function getGramLegacyLayout {
    # 版 1 の区画のファイルの中身の置き場所（先頭からのバイト数）と全体の長さを返す。
    # 並び: 先頭（24 バイト）・更新日時（int64 × ファイル数）・大きさ（int64 × ファイル数）・ファイルの相対パス（UTF-8。改行区切り）・
    #       2-gram の値（uint32 × 2-gram の数。昇順）・組の始まり（int32 × (2-gram の数 + 1)）・ファイルの番号（int32 × 組の数）・末尾の印（4 バイト）
    param (
        [long]$fileCount,
        [long]$nameBytes,
        [long]$gramCount,
        [long]$postingCount
    )

    $ticksPos = ${gramLegacyHeaderBytes}
    $sizesPos = $ticksPos + 8 * $fileCount
    $namesPos = $sizesPos + 8 * $fileCount
    $gramsPos = $namesPos + $nameBytes
    $offsetsPos = $gramsPos + 4 * $gramCount
    $postingsPos = $offsetsPos + 4 * ($gramCount + 1)
    $footerPos = $postingsPos + 4 * $postingCount
    return @{
        TicksPos = $ticksPos; SizesPos = $sizesPos; NamesPos = $namesPos; GramsPos = $gramsPos
        OffsetsPos = $offsetsPos; PostingsPos = $postingsPos; FooterPos = $footerPos; Length = $footerPos + 4
    }
}

function getGramFilesSectionLayout {
    # 節 1（ファイル表）の中身の置き場所。並び: ファイル数・名前の長さ（int32 × 2）・更新日時（int64 × n）・大きさ（int64 × n）・相対パス（UTF-8。改行区切り）
    param (
        [long]$pos,
        [long]$fileCount,
        [long]$nameBytes
    )

    $ticksPos = $pos + 8
    $sizesPos = $ticksPos + 8 * $fileCount
    $namesPos = $sizesPos + 8 * $fileCount
    return @{ TicksPos = $ticksPos; SizesPos = $sizesPos; NamesPos = $namesPos; Length = $namesPos + $nameBytes - $pos }
}

function getGramPairsSectionLayout {
    # 節 2（組 → ファイル）の中身の置き場所。並び: 2-gram の数・組の数（int32 × 2）・2-gram の値（uint32。昇順）・組の始まり（int32 × (2-gram の数 + 1)）・ファイルの番号（int32 × 組の数）
    param (
        [long]$pos,
        [long]$gramCount,
        [long]$postingCount
    )

    $gramsPos = $pos + 8
    $offsetsPos = $gramsPos + 4 * $gramCount
    $postingsPos = $offsetsPos + 4 * ($gramCount + 1)
    return @{ GramsPos = $gramsPos; OffsetsPos = $offsetsPos; PostingsPos = $postingsPos; Length = $postingsPos + 4 * $postingCount - $pos }
}

function getGramPlacesSectionLayout {
    # 節 3（場所の一覧）の中身の置き場所。並び: ファイル数・場所の数・名前の数・名前の長さ（int32 × 4）・
    # ファイルごとの場所の始まり（int32 × (ファイル数 + 1)）・名前の始まり（int32 × (名前の数 + 1)）・名前（UTF-8）・
    # 場所ごとの 元ファイル名の番号・場所の名前の番号・Start・End・FirstLine（int32 ずつ）・CellPrefixed（byte）
    param (
        [long]$pos,
        [long]$fileCount,
        [long]$placeCount,
        [long]$nameCount,
        [long]$nameBytes
    )

    $startsPos = $pos + 16
    $nameOffsetsPos = $startsPos + 4 * ($fileCount + 1)
    $namesPos = $nameOffsetsPos + 4 * ($nameCount + 1)
    $bookPos = $namesPos + $nameBytes
    $locationPos = $bookPos + 4 * $placeCount
    $startPos = $locationPos + 4 * $placeCount
    $endPos = $startPos + 4 * $placeCount
    $firstLinePos = $endPos + 4 * $placeCount
    $cellPos = $firstLinePos + 4 * $placeCount
    return @{
        StartsPos = $startsPos; NameOffsetsPos = $nameOffsetsPos; NamesPos = $namesPos; BookPos = $bookPos; LocationPos = $locationPos
        StartPos = $startPos; EndPos = $endPos; FirstLinePos = $firstLinePos; CellPos = $cellPos; Length = $cellPos + $placeCount - $pos
    }
}

function getGramBlocksSectionLayout {
    # 節 4（ブロック表）の中身の置き場所。並び: ファイル数・ブロックの数（int32 × 2）・ファイルごとのブロックの始まり（int32 × (ファイル数 + 1)）・
    # ファイルごとの本文の文字数（int32 × ファイル数）・ブロックごとの 場所の番号（ファイルの中の何番目か。無ければ -1）・行の先頭の文字の位置・行番号（int32 ずつ）
    param (
        [long]$pos,
        [long]$fileCount,
        [long]$blockCount
    )

    $startsPos = $pos + 8
    $lengthsPos = $startsPos + 4 * ($fileCount + 1)
    $placePos = $lengthsPos + 4 * $fileCount
    $charPos = $placePos + 4 * $blockCount
    $linePos = $charPos + 4 * $blockCount
    return @{ StartsPos = $startsPos; LengthsPos = $lengthsPos; PlacePos = $placePos; CharPos = $charPos; LinePos = $linePos; Length = $linePos + 4 * $blockCount - $pos }
}

function getGramTableSectionLayout {
    # 節 5（組の表）の中身の置き場所。並び: 組の数・予約（int32 × 2）・2-gram の値（uint32 昇順）・区画の中の出現数（int32。偶数位置の出現）・位置を持つか（byte。1 = 節 6 に入っている）
    param (
        [long]$pos,
        [long]$gramCount
    )

    $gramsPos = $pos + 8
    $countsPos = $gramsPos + 4 * $gramCount
    $flagsPos = $countsPos + 4 * $gramCount
    return @{ GramsPos = $gramsPos; CountsPos = $countsPos; FlagsPos = $flagsPos; Length = $flagsPos + $gramCount - $pos }
}

function getGramPositionsSectionLayout {
    # 節 6（位置の並び）の中身の置き場所。並び: ファイル数・ブロックの件数（int32 × 2。後ろは gramPositionBlockEntries）・
    # ファイルごとの塊の始まり（int64 × (ファイル数 + 1)。DataPos からのバイト数）・ファイルごとの塊（DataPos 以降に続けて置く）。
    # ファイルの塊: 件数（int32。-1 は位置を持たない）・ブロック数（int32）・ブロックの先頭の値（uint64 × ブロック数）・ブロックの圧縮データの始まり（int32 × (ブロック数 + 1)。圧縮データの先頭から）・圧縮データ（ブロックごとの Deflate）
    param (
        [long]$pos,
        [long]$fileCount
    )

    $dirPos = $pos + 8
    return @{ DirPos = $dirPos; DataPos = $dirPos + 8 * ($fileCount + 1) }
}

function convertToGramSegmentHeader {
    # 版 2 の区画のファイルの先頭（印・版・正規化の版・節の数・節の目次）を作る。
    #   sections: 節の @{ Kind; Length（中身のバイト数） } を、ファイルに並べる順に。位置は先頭の直後から続けて決める
    param (
        [object[]]$sections,
        [int]$normalization = ${gramNormalizationVersion}
    )

    $count = @($sections).Count
    $bytes = New-Object byte[] (${gramSegmentFixedBytes} + ${gramSectionEntryBytes} * $count)
    [System.Buffer]::BlockCopy([int[]]@([int]${gramSegmentMagic}, ${gramSegmentVersion}, $normalization, $count), 0, $bytes, 0, ${gramSegmentFixedBytes})
    $pos = [long]$bytes.Length
    for ($i = 0; $i -lt $count; $i++) {
        $at = ${gramSegmentFixedBytes} + ${gramSectionEntryBytes} * $i
        [System.Buffer]::BlockCopy([System.BitConverter]::GetBytes([int]$sections[$i].Kind), 0, $bytes, $at, 4)
        [System.Buffer]::BlockCopy([System.BitConverter]::GetBytes([long]$pos), 0, $bytes, $at + 4, 8)
        [System.Buffer]::BlockCopy([System.BitConverter]::GetBytes([long]$sections[$i].Length), 0, $bytes, $at + 12, 8)
        $pos += [long]$sections[$i].Length
    }
    return , $bytes
}

function getGramSegmentHeaderSize {
    # 区画のファイルの先頭の 16 バイトから、先頭全体（節の目次まで）のバイト数を返す。印・版・節の数が読めないときは 0
    param (
        [byte[]]$bytes
    )

    if ($null -eq $bytes -or $bytes.Length -lt ${gramSegmentFixedBytes} -or [System.BitConverter]::ToInt32($bytes, 0) -ne [int]${gramSegmentMagic}) {
        return 0
    }
    $version = [System.BitConverter]::ToInt32($bytes, 4)
    if ($version -eq ${gramSegmentLegacyVersion}) {
        return ${gramLegacyHeaderBytes}
    }
    if ($version -ne ${gramSegmentVersion}) {
        return 0
    }
    $count = [System.BitConverter]::ToInt32($bytes, 12)
    if ($count -lt 0 -or $count -gt ${gramSectionMax}) {
        return 0
    }
    return (${gramSegmentFixedBytes} + ${gramSectionEntryBytes} * $count)
}

function convertFromGramSegmentHeader {
    # 区画のファイルの先頭（getGramSegmentHeaderSize のバイト数）を読む。
    # 版 2: @{ Version = 2; Normalization; Sections（種類 → @{ Pos; Length }）; HeaderBytes; Length（ファイル全体の長さ）}。
    #   知らない種類の節もそのまま Sections に入る（読む側が要る種類だけを使う）
    # 版 1: @{ Version = 1; FileCount; NameBytes; GramCount; PostingCount; Layout; Length }
    # 印・版が違う・数が負・節が重なる・短いときは $null（読めない区画。呼び出し側は安全側に倒す）
    param (
        [byte[]]$bytes
    )

    $size = getGramSegmentHeaderSize $bytes
    if ($size -eq 0 -or $bytes.Length -lt $size) {
        return $null
    }
    if ([System.BitConverter]::ToInt32($bytes, 4) -eq ${gramSegmentLegacyVersion}) {
        $values = New-Object 'int[]' 6
        [System.Buffer]::BlockCopy($bytes, 0, $values, 0, ${gramLegacyHeaderBytes})
        for ($i = 2; $i -lt 6; $i++) {
            if ($values[$i] -lt 0) {
                return $null
            }
        }
        $layout = getGramLegacyLayout $values[2] $values[3] $values[4] $values[5]
        return @{
            Version = 1; FileCount = $values[2]; NameBytes = $values[3]; GramCount = $values[4]; PostingCount = $values[5]
            Layout = $layout; Length = $layout.Length
        }
    }
    $count = [System.BitConverter]::ToInt32($bytes, 12)
    $sections = @{}
    $expected = [long]$size
    for ($i = 0; $i -lt $count; $i++) {
        $at = ${gramSegmentFixedBytes} + ${gramSectionEntryBytes} * $i
        $kind = [System.BitConverter]::ToInt32($bytes, $at)
        $pos = [System.BitConverter]::ToInt64($bytes, $at + 4)
        $length = [System.BitConverter]::ToInt64($bytes, $at + 12)
        if ($length -lt 0 -or $pos -ne $expected -or $sections.ContainsKey($kind)) {
            return $null
        }
        $sections[$kind] = @{ Pos = $pos; Length = $length }
        $expected += $length
    }
    return @{
        Version = ${gramSegmentVersion}; Normalization = [System.BitConverter]::ToInt32($bytes, 8); Sections = $sections
        HeaderBytes = $size; Length = $expected + 4
    }
}

function testGramSegmentIntact {
    # 区画のファイルが壊れていないか: 先頭が読めて、ファイルの長さが先頭から求めた長さと目録に書いた長さに合い、末尾の印が正しい
    #   header      : convertFromGramSegmentHeader の結果
    #   actualLength: ファイルの長さ
    #   tocLength   : 目録に書いてある長さ
    #   footer      : 末尾の 4 バイトの値
    param (
        $header,
        [long]$actualLength,
        [long]$tocLength,
        [int]$footer
    )

    if ($null -eq $header) {
        return $false
    }
    return ($actualLength -eq $header.Length -and $actualLength -eq $tocLength -and $footer -eq [int]${gramSegmentFooter})
}

function testGramSegmentCurrent {
    # 区画が今の版（版 2）で、場所の一覧とブロック表の節を持つか（持たない区画は、ファイルの絞り込みにだけ使う）
    param (
        $header
    )

    return ($null -ne $header -and $header.Version -eq ${gramSegmentVersion} -and
        $header.Sections.ContainsKey(${gramSectionPlaces}) -and $header.Sections.ContainsKey(${gramSectionBlocks}))
}

function convertFromGramToc {
    # 目録の行を読む。@{ Version; Segments（@{ Name; Length } の配列。古い順）; Old（前の世代の区画の名前）; Next（次の区画の番号） } を返す。
    # Version は 1 行目の版（1 = 前の版。作り直しの対象 / 2 = 今の版）。
    # 1 行目の印が違う・知らない版・形の違う行がある・区画の名前が使えないときは $null（読めない目録。呼び出し側は安全側に倒す）。
    # 行: "seg<TAB>名前<TAB>長さ" / "old<TAB>名前" / "next<TAB>番号"
    param (
        [string[]]$lines
    )

    $rows = @($lines | Where-Object { $_ -ne "" -and $null -ne $_ })
    $version = 0
    if ($rows.Count -eq 0) {
        return $null
    }
    foreach ($candidate in @(${gramSegmentLegacyVersion}, ${gramSegmentVersion})) {
        if ($rows[0] -eq "${gramTocMark}`t${candidate}") { $version = $candidate }
    }
    if ($version -eq 0) {
        return $null
    }
    $toc = @{ Version = $version; Segments = New-Object System.Collections.Generic.List[hashtable]; Old = New-Object System.Collections.Generic.List[string]; Next = 1 }
    for ($i = 1; $i -lt $rows.Count; $i++) {
        $cells = $rows[$i].Split("`t")
        switch ($cells[0]) {
            "seg" {
                $length = 0L
                if ($cells.Count -ne 3 -or !(testGramSegmentName $cells[1]) -or ![long]::TryParse($cells[2], [ref]$length) -or $length -lt 0) {
                    return $null
                }
                $toc.Segments.Add(@{ Name = $cells[1]; Length = $length })
            }
            "old" {
                if ($cells.Count -ne 2 -or !(testGramSegmentName $cells[1])) {
                    return $null
                }
                $toc.Old.Add($cells[1])
            }
            "next" {
                $next = 0
                if ($cells.Count -ne 2 -or ![int]::TryParse($cells[1], [ref]$next) -or $next -lt 1) {
                    return $null
                }
                $toc.Next = $next
            }
            default {
                return $null
            }
        }
    }
    return $toc
}

function convertToGramToc {
    # 目録を行にする（convertFromGramToc の逆）。1 行目の版は、toc に Version があればそれ、無ければ今の版
    param (
        $toc
    )

    $version = if ($toc.ContainsKey("Version")) { $toc.Version } else { ${gramSegmentVersion} }
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("${gramTocMark}`t${version}")
    $lines.Add("next`t$($toc.Next)")
    foreach ($segment in $toc.Segments) {
        $lines.Add("seg`t$($segment.Name)`t$($segment.Length)")
    }
    foreach ($name in $toc.Old) {
        $lines.Add("old`t$name")
    }
    return , $lines.ToArray()
}

function getGramSegmentName {
    # 番号から区画のファイルの名前を作る（g0000000001.seg）
    param (
        [int]$number
    )

    return "g{0:D10}.seg" -f $number
}

function testGramSegmentName {
    # 目録から読んだ区画の名前として使えるか（目録は共有の場所で書き換えられうるため、パスにつなぐ前に形を確かめる）
    param (
        [string]$name
    )

    return ($name -cmatch '^g[0-9]{10}\.seg$')
}

function getGramIndexNames {
    # 索引を作る対象のインデックス名（インデックスのフォルダ直下のフォルダの名前）のうち、パスにつなげる名前だけを返す
    param (
        [string[]]$names
    )

    return , @($names | Where-Object { $_ -and !(testStoredIndexName $_) })
}

function intersectGramRows {
    # 検索語の 2-gram ごとの「それを含むファイルの番号」の並び（rows。載っていない 2-gram は $null か空）の共通部分を HashSet で返す
    # （検索語のすべての 2-gram を含むファイル）。1 つでも載っていない 2-gram があれば空
    param (
        [object[]]$rows
    )

    $set = $null
    foreach ($row in $rows) {
        if ($null -eq $row -or $row.Length -eq 0) {
            return New-Object 'System.Collections.Generic.HashSet[int]'
        }
        if ($null -eq $set) {
            $set = [System.Collections.Generic.HashSet[int]]::new([int[]]$row)
        } else {
            $set.IntersectWith([int[]]$row)
        }
        if ($set.Count -eq 0) {
            break
        }
    }
    if ($null -eq $set) {
        $set = New-Object 'System.Collections.Generic.HashSet[int]'
    }
    return , $set
}

function selectGramFiles {
    # 本文インデックスのファイル（items。@{ RelPath; Ticks; Size } を含む）から、照合するものを選んで返す（順番は変えない）。
    # 外してよいのは、新しい区画から順に探して最初に載っていた区画で、更新日時と大きさが同じで、検索語の 2-gram を含まないファイルだけ。
    # どの区画にも載っていない・更新日時か大きさが違うファイルは、必ず照合する。
    #   segments: 新しい順の区画（@{ Names（相対パス。大文字と小文字を区別せず昇順）; Ticks; Sizes; Candidates（HashSet[int]。Names の番号） }）
    # @{ Files; Excluded（外した数）; Listed（残したファイルのうち、区画に今の状態で載っているものの @{ Item; Segment（segments の番号）; Position（Names の番号）}）} を返す
    param (
        [object[]]$items,
        [object[]]$segments
    )

    $comparer = [System.StringComparer]::OrdinalIgnoreCase
    $kept = New-Object System.Collections.Generic.List[object]
    $listed = New-Object System.Collections.Generic.List[hashtable]
    $excluded = 0
    foreach ($item in $items) {
        $keep = $true
        $match = $null
        for ($s = 0; $s -lt $segments.Count; $s++) {
            $segment = $segments[$s]
            $position = [Array]::BinarySearch($segment.Names, [string]$item.RelPath, $comparer)
            if ($position -lt 0) {
                continue
            }
            if ($segment.Ticks[$position] -eq [long]$item.Ticks -and $segment.Sizes[$position] -eq [long]$item.Size) {
                $keep = $segment.Candidates.Contains($position)
                $match = @{ Item = $item; Segment = $s; Position = $position }
            }
            break
        }
        if ($keep) {
            $kept.Add($item)
            if ($null -ne $match) { $listed.Add($match) }
        } else {
            $excluded++
        }
    }
    return @{ Files = $kept.ToArray(); Excluded = $excluded; Listed = $listed.ToArray() }
}

function sortGramItemsByName {
    # 本文インデックスのファイル（items。@{ RelPath } を含む）を、相対パスの大文字と小文字を区別しない昇順に並べた配列にして返す（区画の名前の並びと同じ。検索が二分探索で引く）。
    # ハッシュテーブルの配列を Array.Sort の items に渡すと並び替わらないため、番号の配列を並べ替えてから取り出す
    param (
        [object[]]$items
    )

    $keys = New-Object 'string[]' $items.Count
    $order = New-Object 'int[]' $items.Count
    for ($i = 0; $i -lt $items.Count; $i++) {
        $keys[$i] = [string]$items[$i].RelPath
        $order[$i] = $i
    }
    [System.Array]::Sort($keys, $order, [System.StringComparer]::OrdinalIgnoreCase)
    $sorted = New-Object 'object[]' $items.Count
    for ($i = 0; $i -lt $items.Count; $i++) {
        $sorted[$i] = $items[$order[$i]]
    }
    return , $sorted
}

function testGramNamesSorted {
    # 区画のファイルの名前（names）が、大文字と小文字を区別しない昇順に並んでいるか。並んでいない区画（前の版が作ったもの）は、二分探索で見つからないファイルが出るので、作り直す
    param (
        [string[]]$names
    )

    for ($i = 1; $i -lt $names.Length; $i++) {
        if ([string]::Compare($names[$i - 1], $names[$i], [System.StringComparison]::OrdinalIgnoreCase) -gt 0) {
            return $false
        }
    }
    return $true
}

function getGramFilesToAdd {
    # 本文インデックスのファイル（items）のうち、区画にまだ載っていない（どの区画にも無い、または新しい区画の更新日時か大きさが違う）ものを返す。
    # segments は selectGramFiles と同じ形（Candidates は要らない）
    param (
        [object[]]$items,
        [object[]]$segments
    )

    $comparer = [System.StringComparer]::OrdinalIgnoreCase
    $todo = New-Object System.Collections.Generic.List[object]
    foreach ($item in $items) {
        $listed = $false
        foreach ($segment in $segments) {
            $position = [Array]::BinarySearch($segment.Names, [string]$item.RelPath, $comparer)
            if ($position -lt 0) {
                continue
            }
            $listed = ($segment.Ticks[$position] -eq [long]$item.Ticks -and $segment.Sizes[$position] -eq [long]$item.Size)
            break
        }
        if (!$listed) {
            $todo.Add($item)
        }
    }
    return , $todo.ToArray()
}

function splitGramBatches {
    # ファイルごとの 2-gram の数（counts）を、組の数の合計が limit を超えないように前から区切る（1 つのファイルは分けない）。
    # @{ Start; Count } の配列を返す
    param (
        [int[]]$counts,
        [long]$limit = ${gramBatchPostings}
    )

    $batches = New-Object System.Collections.Generic.List[hashtable]
    $start = 0
    $sum = 0L
    for ($i = 0; $i -lt $counts.Length; $i++) {
        if ($i -gt $start -and $sum + $counts[$i] -gt $limit) {
            $batches.Add(@{ Start = $start; Count = $i - $start })
            $start = $i
            $sum = 0L
        }
        $sum += $counts[$i]
    }
    if ($counts.Length -gt $start) {
        $batches.Add(@{ Start = $start; Count = $counts.Length - $start })
    }
    return , $batches.ToArray()
}

function testGramMergeNeeded {
    # 区画をまとめ直すか: まとめたあとの区画の数（組の数 / limit の切り上げ）より、区画が上限の分以上に多いとき。
    # 組が多くて、まとめたあとの数が上限以上になる場合も、まとめた直後に毎回まとめ直さないよう、まとめたあとの数を基準にする
    param (
        [int]$segmentCount,
        [long]$totalPostings,
        [long]$limit = ${gramBatchPostings}
    )

    if ($segmentCount -le ${gramSegmentLimit}) {
        return $false
    }
    $after = [Math]::Max(1, [int][Math]::Ceiling($totalPostings / $limit))
    return ($segmentCount -ge $after + ${gramSegmentLimit})
}

function convertToGramPlaceData {
    # 本文インデックスのファイル 1 つの場所の一覧（readContentIndexPlaces の結果）を、区画の節 3 に書く形（配列）にする。
    # 名前（元のファイル名・場所の名前）は重ならないように Names に 1 回ずつ置き、場所からは番号で指す。
    # @{ Count; Names; Book; Location; Start; End; FirstLine（int[]）; Cell（byte[]）} を返す
    param (
        $places
    )

    $count = $places.Count
    $names = New-Object System.Collections.Generic.List[string]
    $index = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
    $data = @{
        Count = $count; Book = (New-Object 'int[]' $count); Location = (New-Object 'int[]' $count); Start = (New-Object 'int[]' $count)
        End = (New-Object 'int[]' $count); FirstLine = (New-Object 'int[]' $count); Cell = (New-Object 'byte[]' $count)
    }
    for ($i = 0; $i -lt $count; $i++) {
        $place = $places[$i]
        foreach ($pair in @(@('Book', [string]$place.Book), @('Location', [string]$place.Location))) {
            $number = 0
            if (!$index.TryGetValue($pair[1], [ref]$number)) {
                $number = $names.Count
                $index[$pair[1]] = $number
                $names.Add($pair[1])
            }
            $data[$pair[0]][$i] = $number
        }
        $data.Start[$i] = [int]$place.Start
        $data.End[$i] = [int]$place.End
        $data.FirstLine[$i] = [int]$place.FirstLine
        $data.Cell[$i] = [byte]$(if ($place.CellPrefixed) { 1 } else { 0 })
    }
    $data.Names = $names.ToArray()
    return $data
}

function countGramLineFeeds {
    # 文字列 text の from（含む）から to（含まない）までの改行（LF）の数を返す（Replace で .NET の中で数える）
    param (
        [string]$text,
        [int]$from,
        [int]$to
    )

    if ($to -le $from) {
        return 0
    }
    $part = $text.Substring($from, $to - $from)
    return ($part.Length - $part.Replace("`n", "").Length)
}

function findGramBlockLineStart {
    # ブロックの先頭の位置 s 以降で最初の「行の先頭」を探し、@{ Place（場所の番号）; Char（行の先頭の位置）} を返す。place は探し始める場所の番号。
    # 行の先頭は、場所の中身の先頭と、場所の中の改行の次（場所の終わりより前）。見つからなければ $null
    param (
        [string]$text,
        $data,
        [int]$s,
        [int]$place
    )

    $k = $place
    while ($k -lt $data.Count) {
        $start = $data.Start[$k]
        $end = $data.End[$k]
        if ($end -le $start) {
            $k++
            continue
        }
        if ($s -le $start) {
            return @{ Place = $k; Char = $start }
        }
        if ($s -lt $end) {
            $feed = $text.IndexOf([char]10, $s - 1, $end - ($s - 1))
            if ($feed -ge 0 -and $feed + 1 -lt $end) {
                return @{ Place = $k; Char = $feed + 1 }
            }
        }
        $k++
    }
    return $null
}

function getGramBlockAnchors {
    # 本文インデックスのファイル 1 つのブロック表を作る。ブロックは本文の blockChars 文字ごとで、ブロックの先頭以降で最初の行の先頭（アンカー）の
    # 場所の番号（data の中の何番目か）・位置・行番号（その場所の行番号。FirstLine から数える）を持つ。アンカーが無いブロック（場所の外・最後の行より後）は -1。
    # @{ Count; Place; Char; Line（int[]）} を返す
    param (
        [string]$text,
        $data,
        [int]$blockChars = ${gramBlockChars}
    )

    $length = $text.Length
    $count = if ($length -eq 0) { 0 } else { [int][Math]::Ceiling([double]$length / $blockChars) }
    $anchors = @{ Count = $count; Place = (New-Object 'int[]' $count); Char = (New-Object 'int[]' $count); Line = (New-Object 'int[]' $count) }
    $place = 0
    $countedPlace = -1
    $countedChar = 0
    $countedLine = 0
    for ($b = 0; $b -lt $count; $b++) {
        $found = findGramBlockLineStart $text $data ($b * $blockChars) $place
        if ($null -eq $found) {
            for ($rest = $b; $rest -lt $count; $rest++) {
                $anchors.Place[$rest] = -1
                $anchors.Char[$rest] = -1
                $anchors.Line[$rest] = -1
            }
            break
        }
        $place = $found.Place
        if ($countedPlace -ne $place) {
            $countedPlace = $place
            $countedChar = $data.Start[$place]
            $countedLine = $data.FirstLine[$place]
        }
        $countedLine += countGramLineFeeds $text $countedChar $found.Char
        $countedChar = $found.Char
        $anchors.Place[$b] = $place
        $anchors.Char[$b] = $found.Char
        $anchors.Line[$b] = $countedLine
    }
    return $anchors
}

function findGramLineAnchor {
    # 文字の位置 position から数え始められる「行の先頭」の位置と行番号を返す（行番号は、返した位置から position までの改行の数を足して求める）。
    #   places: そのファイルの場所の @{ Start; End; FirstLine（int[]）; Count }
    #   blocks: そのファイルのブロック表の @{ Place; Char; Line（int[]）; Count }
    # position を含む場所のブロックのアンカーのうち、position を越えない最後のものを使い、無ければ場所の先頭。position が場所の外なら $null。@{ Place; Char; Line }
    param (
        $places,
        $blocks,
        [int]$position,
        [int]$blockChars = ${gramBlockChars}
    )

    $k = -1
    for ($i = 0; $i -lt $places.Count; $i++) {
        if ($places.Start[$i] -le $position -and $position -lt $places.End[$i]) {
            $k = $i
            break
        }
    }
    if ($k -lt 0) {
        return $null
    }
    $b = [Math]::Min([int]([Math]::Floor($position / $blockChars)), $blocks.Count - 1)
    for (; $b -ge 0; $b--) {
        if ($blocks.Place[$b] -ge 0 -and $blocks.Place[$b] -lt $k) {
            break
        }
        if ($blocks.Place[$b] -eq $k -and $blocks.Char[$b] -le $position) {
            return @{ Place = $k; Char = $blocks.Char[$b]; Line = $blocks.Line[$b] }
        }
    }
    return @{ Place = $k; Char = $places.Start[$k]; Line = $places.FirstLine[$k] }
}

function getGramPreviewAnchor {
    # 場所の番号 place の firstLine 行目を読み始める位置（その手前で最後のアンカー）を返す。@{ Char; Line }。
    # ブロックにその場所のアンカーが無いか、手前に無ければ場所の先頭
    param (
        $places,
        $blocks,
        [int]$place,
        [int]$firstLine
    )

    $best = @{ Char = $places.Start[$place]; Line = $places.FirstLine[$place] }
    for ($b = 0; $b -lt $blocks.Count; $b++) {
        if ($blocks.Place[$b] -lt 0 -or $blocks.Place[$b] -lt $place) {
            continue
        }
        if ($blocks.Place[$b] -gt $place -or $blocks.Line[$b] -gt $firstLine) {
            break
        }
        $best = @{ Char = $blocks.Char[$b]; Line = $blocks.Line[$b] }
    }
    return $best
}

function getGramFilePlaces {
    # 区画から読んだ場所の一覧の表（table。readGramPlaceTable の結果）の、ファイル fileIndex の場所を、readContentIndexPlaces と同じ形
    # （@{ Book; Location; CellPrefixed; FirstLine; Start; End } の List）で返す
    param (
        $table,
        [int]$fileIndex
    )

    $places = New-Object System.Collections.Generic.List[hashtable]
    $names = $table.Names
    for ($i = $table.FileStarts[$fileIndex]; $i -lt $table.FileStarts[$fileIndex + 1]; $i++) {
        $places.Add(@{
            Book = $names[$table.Book[$i]]; Location = $names[$table.Location[$i]]; CellPrefixed = ($table.Cell[$i] -ne 0)
            FirstLine = $table.FirstLine[$i]; Start = $table.Start[$i]; End = $table.End[$i]
        })
    }
    return , $places
}

function getGramIntSlice {
    # int[] の array の start から count 個を新しい配列にして返す（ファイルごとの場所・ブロックの範囲を取り出す）
    param (
        [int[]]$array,
        [int]$start,
        [int]$count
    )

    $slice = New-Object 'int[]' $count
    if ($count -gt 0) {
        [System.Array]::Copy($array, $start, $slice, 0, $count)
    }
    return , $slice
}

function getGramPreviewStart {
    # プレビューの読み始め: 区画のファイル fileIndex（場所の一覧の表 placeTable・ブロック表 blockTable）の、元のファイル book・場所 location の
    # firstLine 行目（その場所の中の行番号。1 から）の手前で最後のアンカーを、場所の中の行番号（Line）と文字の位置（Char）で返す。
    # @{ Places（getGramFilePlaces）; Line; Char } を返す。その場所が無ければ $null
    param (
        $placeTable,
        $blockTable,
        [int]$fileIndex,
        [string]$book,
        [string]$location,
        [int]$firstLine
    )

    $places = getGramFilePlaces $placeTable $fileIndex
    $k = -1
    for ($i = 0; $i -lt $places.Count; $i++) {
        if ($places[$i].Book -eq $book -and $places[$i].Location -eq $location) {
            $k = $i
            break
        }
    }
    if ($k -lt 0) {
        return $null
    }
    $from = $placeTable.FileStarts[$fileIndex]
    $slice = @{
        Count = $places.Count
        Start = (getGramIntSlice $placeTable.Start $from $places.Count); FirstLine = (getGramIntSlice $placeTable.FirstLine $from $places.Count)
    }
    $blockFrom = $blockTable.FileStarts[$fileIndex]
    $blockCount = $blockTable.FileStarts[$fileIndex + 1] - $blockFrom
    $blocks = @{
        Count = $blockCount; Place = (getGramIntSlice $blockTable.Place $blockFrom $blockCount)
        Char = (getGramIntSlice $blockTable.Char $blockFrom $blockCount); Line = (getGramIntSlice $blockTable.Line $blockFrom $blockCount)
    }
    # 場所の中の行番号（1 から）を、FirstLine から数えた番号に直して探し、結果をまた場所の中の番号に戻す
    $anchor = getGramPreviewAnchor $slice $blocks $k ($firstLine + $places[$k].FirstLine - 1)
    return @{ Places = $places; Line = ($anchor.Line - $places[$k].FirstLine + 1); Char = $anchor.Char }
}

function getGramEvenValues {
    # 本文（readContentIndexText の文字列）の偶数位置の 2 文字（位置 2j・2j+1）を、addTextGrams と同じ値（uint32。j 番目 = 位置 2j）にして返す。
    # 場所の外（placeData の Start・End の外）の文字は 0 にしてから値にするので、メタ情報の行などの組は 0 になる。長さは floor(text.Length / 2)。
    # 1 文字ずつ回さず、.NET の配列の操作（Array.Copy・BlockCopy）だけで作る
    param (
        [string]$text,
        $placeData
    )

    $chars = $text.ToLowerInvariant().ToCharArray()
    $length = $chars.Length
    $kept = New-Object 'char[]' $length
    for ($i = 0; $i -lt $placeData.Count; $i++) {
        $start = [Math]::Max(0, [int]$placeData.Start[$i])
        $end = [Math]::Min($length, [int]$placeData.End[$i])
        if ($end -gt $start) {
            [Array]::Copy($chars, $start, $kept, $start, $end - $start)
        }
    }
    $count = $length -shr 1
    $even = New-Object 'uint32[]' $count
    if ($count -gt 0) {
        [System.Buffer]::BlockCopy($kept, 0, $even, 0, $count * 4)
    }
    return , $even
}

function getGramSortedRuns {
    # 昇順に並べた uint32[] の、同じ値の並び（ラン）を調べる。@{ Grams（重複なしの値。昇順）; Starts（int[]。ランの始まり。最後に配列の長さを足す）} を返す。
    # 値の一覧は LINQ の Distinct（.NET の中）で作り、ランの始まりは Array.IndexOf で前のランの終わりから探す（1 要素ずつの繰り返しをしない）
    param (
        [uint32[]]$sorted
    )

    $distinct = [uint32[]][System.Linq.Enumerable]::ToArray([System.Linq.Enumerable]::Distinct($sorted))
    $starts = New-Object 'int[]' ($distinct.Length + 1)
    $position = 0
    for ($i = 0; $i -lt $distinct.Length; $i++) {
        $position = [Array]::IndexOf($sorted, $distinct[$i], $position)
        $starts[$i] = $position
    }
    $starts[$distinct.Length] = $sorted.Length
    return @{ Grams = $distinct; Starts = $starts }
}

function getGramRunCounts {
    # 偶数位置の組の並び（getGramEvenValues の結果）から、組ごとの出現数を数える。@{ Grams（uint32[]。重複なし・昇順・0 を除く）; Counts（int[]）} を返す
    param (
        [uint32[]]$even
    )

    $sorted = [uint32[]]$even.Clone()
    [Array]::Sort($sorted)
    $runs = getGramSortedRuns $sorted
    $first = 0
    if ($runs.Grams.Length -gt 0 -and $runs.Grams[0] -eq 0) {
        $first = 1
    }
    $count = $runs.Grams.Length - $first
    $grams = New-Object 'uint32[]' $count
    $counts = New-Object 'int[]' $count
    [Array]::Copy($runs.Grams, $first, $grams, 0, $count)
    for ($i = 0; $i -lt $count; $i++) {
        $counts[$i] = $runs.Starts[$first + $i + 1] - $runs.Starts[$first + $i]
    }
    return @{ Grams = $grams; Counts = $counts }
}

function mergeGramRunCounts {
    # ファイルごとの getGramRunCounts の結果（Grams の配列の配列と Counts の配列の配列）を、区画ぶん足し合わせる。同じ組の出現数は合計する。
    # @{ Grams（uint32[]。重複なし・昇順）; Counts（int[]）} を返す
    param (
        [object[]]$gramLists,
        [object[]]$countLists
    )

    $total = 0
    foreach ($list in $gramLists) {
        $total += $list.Length
    }
    $keys = New-Object 'uint32[]' $total
    $items = New-Object 'int[]' $total
    $offset = 0
    for ($f = 0; $f -lt $gramLists.Count; $f++) {
        $length = $gramLists[$f].Length
        if ($length -gt 0) {
            [Array]::Copy($gramLists[$f], 0, $keys, $offset, $length)
            [Array]::Copy($countLists[$f], 0, $items, $offset, $length)
            $offset += $length
        }
    }
    [Array]::Sort($keys, $items)
    $runs = getGramSortedRuns $keys
    $counts = New-Object 'int[]' $runs.Grams.Length
    for ($i = 0; $i -lt $counts.Length; $i++) {
        $from = $runs.Starts[$i]
        $to = $runs.Starts[$i + 1]
        $sum = [long]$items[$from]
        for ($j = $from + 1; $j -lt $to; $j++) {
            $sum += $items[$j]
        }
        $counts[$i] = [int][Math]::Min($sum, [long][int]::MaxValue)
    }
    return @{ Grams = $runs.Grams; Counts = $counts }
}

function selectGramFrequent {
    # 区画の組（grams）のうち、出現数（counts）の多い上位 ceil(ratio × 組の数) 個を HashSet[uint32] にして返す（頻出の組。位置を持たない）。組が無ければ空
    param (
        [uint32[]]$grams,
        [int[]]$counts,
        [double]$ratio = ${gramFrequentRatio}
    )

    $total = $grams.Length
    if ($total -eq 0) {
        return , (New-Object 'System.Collections.Generic.HashSet[uint32]')
    }
    $take = [Math]::Min($total, [int][Math]::Ceiling($ratio * $total))
    $keys = [int[]]$counts.Clone()
    $items = [uint32[]]$grams.Clone()
    [Array]::Sort($keys, $items)
    $top = New-Object 'uint32[]' $take
    [Array]::Copy($items, $total - $take, $top, 0, $take)
    return , [System.Collections.Generic.HashSet[uint32]]::new($top)
}

function getGramKeyLowerBound {
    # 昇順の uint64[] の中で、value 以上の最初の位置を返す（キーに重複は無い前提。無ければ keys の長さ）
    param (
        [uint64[]]$keys,
        [uint64]$value
    )

    $found = [Array]::BinarySearch($keys, $value)
    if ($found -lt 0) {
        return (-bnot $found)
    }
    return $found
}

function newGramPositionKeys {
    # 偶数位置の組の並び（getGramEvenValues の結果）から、位置の並びのキー（(組 << 32) | 位置。位置は 2 * 添字）を昇順の uint64[] にして返す。
    # 組が 0（場所の外）のものと、frequent（HashSet[uint32]。$null なら除かない）に入る組は入れない。
    # キーを作るところだけ繰り返し、並べ替え・0 の除外・頻出の組の除外は .NET の操作で行う
    param (
        [uint32[]]$even,
        $frequent = $null
    )

    $count = $even.Length
    $keys = New-Object 'uint64[]' $count
    for ($j = 0; $j -lt $count; $j++) {
        $keys[$j] = ([uint64]$even[$j] -shl 32) -bor [uint64](2 * $j)
    }
    [Array]::Sort($keys)
    $lower = getGramKeyLowerBound $keys ([uint64]1 -shl 32)
    if ($lower -gt 0) {
        $rest = New-Object 'uint64[]' ($count - $lower)
        [Array]::Copy($keys, $lower, $rest, 0, $rest.Length)
        $keys = $rest
    }
    if ($null -eq $frequent -or $frequent.Count -eq 0 -or $keys.Length -eq 0) {
        return , $keys
    }
    $present = [System.Collections.Generic.HashSet[uint32]]::new($even)
    $present.IntersectWith($frequent)
    if ($present.Count -eq 0) {
        return , $keys
    }
    $grams = New-Object 'uint32[]' $present.Count
    $present.CopyTo($grams)
    [Array]::Sort($grams)
    $froms = New-Object 'int[]' $grams.Length
    $tos = New-Object 'int[]' $grams.Length
    $removed = 0
    for ($g = 0; $g -lt $grams.Length; $g++) {
        $froms[$g] = getGramKeyLowerBound $keys ([uint64]$grams[$g] -shl 32)
        $tos[$g] = getGramKeyLowerBound $keys (([uint64]$grams[$g] + 1) -shl 32)
        $removed += $tos[$g] - $froms[$g]
    }
    $kept = New-Object 'uint64[]' ($keys.Length - $removed)
    $source = 0
    $target = 0
    for ($g = 0; $g -lt $grams.Length; $g++) {
        $run = $froms[$g] - $source
        [Array]::Copy($keys, $source, $kept, $target, $run)
        $target += $run
        $source = $tos[$g]
    }
    [Array]::Copy($keys, $source, $kept, $target, $keys.Length - $source)
    return , $kept
}
