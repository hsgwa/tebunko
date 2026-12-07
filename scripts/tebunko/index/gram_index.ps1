# 2-gram の索引（gram 索引）の決まり（判断層。ファイルにも画面にも触らない）。
# 検索のたびに本文インデックスのファイルを全部読まないよう、本文インデックスのファイルごとの 2-gram を自前の索引に持ち、
# 検索語のすべての 2-gram を含むファイルだけを照合する（検索語から作る絞りの条件は search/search_gram.ps1 の newSearchFilter。今の索引で引けるかは testGramFilterUsable）。
# 検索語を含むファイルには、検索語のすべての 2-gram が必ず入っているため、絞っても結果は変わらない。
# 索引が使えないとき・ファイルが変わったとき・索引に無いファイルは、必ず照合する側に倒す（漏れさせない）。
# ファイルの読み書きは gram_index_store.ps1（状態層）、検索への組み込みは gram_search.ps1 が行う。
#
# 索引はインデックス名ごとのフォルダ（store\gram\<インデックス名>\）に、区画（segment）のファイルと目録（toc.tsv）を置く。
# 区画は 1 回のインデックス作成で増えた分を 1 つずつ足したもので、足すときに後ろの小さい区画をまとめ直す（段階的に。getGramMergeStart）。
# 同じファイルが新しい区画にも載っていれば、新しい区画の方が正しい（古い区画の行は使わない）。

# 区画のファイルの先頭と末尾の印（リトルエンディアンの 4 バイト。"TBGR"・"TBGE"）と、形式の版
${gramSegmentMagic}  = 0x52474254
${gramSegmentFooter} = 0x45474254
${gramSegmentVersion} = 2
# 区画の先頭の決まった部分の長さ（印・版・見出しの長さ・部分の数・文書の数・2-gram の数・組の数・文字の長さ。int32 × 8）と、
# 部分の一覧の 1 行の長さ（種類 uint32・予備 uint32・場所 int64・長さ int64）。見出しの長さの上限（壊れた区画で大きな配列を作らない）
${gramSegmentFixedBytes} = 32
${gramSegmentPartBytes} = 24
${gramSegmentHeaderMax} = 65536

# 区画の部分の種類（ASCII の 4 文字）。読む側は知っている種類だけを読み、知らない種類は飛ばす（後から部分を足しても、古い読み手が壊れない）。
# 文書まで の区画は、文書の表・辞書・文書の一覧だけを持つ。記録まで の区画は、これに記録の一覧・記録の表・場所の表を足す（C# の部品が書く）
${gramPartDocuments} = "DOCS"     # 文書の表: 更新日時（int64 × 文書の数）・大きさ（int64 × 文書の数）・記録の数（int32 × 文書の数。数えていなければ -1）・相対パス（UTF-8。改行区切り）
${gramPartDictionary} = "DICT"    # 辞書: 2-gram の値（uint32 × 2-gram の数。昇順）・文書の一覧の始まり（int32 × (2-gram の数 + 1)）
${gramPartDocumentList} = "DOCL"  # 文書の一覧: 2-gram ごとの、それを含む文書の番号（int32 × 組の数。固定幅のまま。PowerShell が BlockCopy で読む）
${gramPartRecordList} = "RECL"    # 記録の一覧: 2-gram ごと・文書ごとの、その 2-gram を含む記録（行）の番号（記録まで の区画だけ。C# の部品が書く。PowerShell は読まない）
${gramPartRecordTable} = "REC2"   # 記録の表: 文書ごとの、点の間隔ごとの記録の行の頭の文字の位置（本文の途中から読むため。記録まで の区画だけ。C# の部品が書く）
${gramPartPlaceTable} = "PLA2"    # 場所の表: 文書ごとの、場所ごとの記録の範囲と、場所を決めたメタ情報の行（記録まで の区画だけ。C# の部品が書く）

# よく出る 2-gram（記録の一覧を持たず、文書までにする 2-gram）の線。区画の 2-gram の数の千分率（切り上げ。今は上位 0.5%）。
# C# の部品には作る頼みで渡す（C# は写しを持たない）
${gramFrequentPermille} = 5
# 記録の表の点の間隔（記録の数。この数ごとに、記録の行の頭の文字の位置を持つ）。C# の部品には作る頼みで渡す（C# は写しを持たない）
${gramRecordPointInterval} = 64

# 区画の欄（検索の対象の種類）と細かさ。文書まで は PowerShell が作る（ファイルまで絞る）。記録まで は C# の部品が作る（行まで絞る）。
# PowerShell は 記録まで の区画も、文書までの部分だけを読む
${gramGranularityDocument} = "document"
${gramGranularityRecord} = "record"
# 文書の表の記録の数を数えていないときの値（文書まで の区画）
${gramRecordsUnknown} = -1

# 目録の名前と、1 行目の印・版。版が違う目録（前の版の形）は読まず、目録が無いときと同じく作り直す
${gramTocFileName} = "toc.tsv"
${gramTocMark} = "tebunko-gram"
${gramTocVersion} = 2
# 区画のファイルの名前の頭の文字（欄ごと）。前の版の区画（g<番号>.seg）も、目録に載っていなければ消すよう、消すときは *.seg を見る
${gramSegmentPrefixes} = @{ content = "c" }
${gramSegmentFilePattern} = "*.seg"
# C# の部品で 記録まで の区画を作るのに失敗した印のファイル（中身は失敗したときの DLL の版の印。testGramNativeRetry）
${gramNativeFailedFileName} = "native_failed.txt"

# 区画の数の上限（まとめた後の数よりこれだけ多くなったら、前の区画まで広げてまとめ直す）と、1 つの区画に入れる 2-gram の組の数の上限（作るときのメモリを抑える）
${gramSegmentLimit} = 8
${gramBatchPostings} = 12000000
# 段のまとめ直し（getGramMergeStart）の決まり: すぐ前の区画の生きている大きさが、まとめる量の何倍以下ならまとめに入れるか（ratio）と、
# 小さい区画として毎回まとめる大きさ（本文インデックスのファイルの大きさの合計。数え直しが軽い大きさ）
${gramMergeRatio} = 2
${gramMergeFloorBytes} = 4MB

# 文字のそろえ方の名前（docs/design/index-data/gram-index.md）。書く側（search/search_gram.ps1 の addTextGrams）と
# 読む側（同じく getSearchGramValues）がこの決まりでそろえる。決まりを変えるときは名前を変える
# （絞りの条件に載せ、索引の側が自分の作り方と同じかを確かめる。testGramFilterUsable）
${gramFoldName} = "lower-invariant-v1"

# 絞りの条件の欄（検索の対象の種類）。今は本文だけ
${searchFilterFieldContent} = "content"

function testGramFilterUsable {
    # 絞りの条件（search/search_gram.ps1 の newSearchFilter）で、今の gram 索引が絞れるか。
    # 今の索引は本文の欄だけを持ち、lower-invariant-v1 でそろえ、「集まりを全部含む」文書だけを引ける（いくつ以上を数える読み方は無い）。
    # これに合わない条件・節の無い条件は $false（絞らず、全部を照合する）。
    # 文書まで で引けるかは条件だけで決まる（どの区画も文書の一覧を持つ）。行まで（記録まで の区画を C# の部品で）引けるかは、
    # 区画ごとに getGramRecordQueryLayout が決める（引けない区画は文書まで で引く）
    param (
        $filter
    )

    if ($null -eq $filter -or $filter.Field -cne ${searchFilterFieldContent} -or $filter.Fold -cne ${gramFoldName} -or
        $null -eq $filter.Clauses -or @($filter.Clauses).Count -eq 0) {
        return $false
    }
    foreach ($clause in $filter.Clauses) {
        if ($clause.Grams.Count -eq 0 -or $clause.Need -ne $clause.Grams.Count) {
            return $false
        }
    }
    return $true
}

function getGramRecordQueryLayout {
    # 区画（見出し header。convertFromGramSegmentHeader の結果）を、行まで（同じ記録が全部の節を満たす文書だけ）引けるときに、
    # C# の部品（queryNativeGramSegment）に渡す部分の場所を返す。引けないとき（細かさが 記録まで でない・記録の一覧が無いか、
    # 文書の一覧より前にある・長さが塊の始まりの表より短い）は $null（その区画は文書の一覧だけで、ファイルまで絞る）。
    # 記録の一覧の中身が決まりに合うか（塊の始まり・項目・記録の番号）は、引くときに C# が確かめ、合わなければ文書まで に倒す。
    # 記録の表（REC2）と場所の表（PLA2）が両方あり、文書の一覧より後ろにあって、tables が真なら、その場所と長さも返す
    # （候補の行だけを本文の途中から読む道しるべ。無い・前に読めなかった区画は RecordTablePos・PlaceTablePos が -1 で、その区画の文書は頭から全部読む）
    param (
        $header,
        [bool]$tables = $true
    )

    if ($null -eq $header -or $header.Granularity -cne ${gramGranularityRecord}) {
        return $null
    }
    $list = $header.Parts[${gramPartRecordList}]
    $layout = $header.Layout
    $postingsEnd = $layout.PostingsPos + 4L * $header.PostingCount
    if ($null -eq $list -or $list.Offset -lt $postingsEnd -or $list.Length -lt 16L + 8L * $header.GramCount) {
        return $null
    }
    $recordTable = $header.Parts[${gramPartRecordTable}]
    $placeTable = $header.Parts[${gramPartPlaceTable}]
    $hasTables = $tables -and $null -ne $recordTable -and $null -ne $placeTable -and $recordTable.Offset -ge $postingsEnd -and $placeTable.Offset -ge $postingsEnd
    return @{
        FileCount = [int]$header.FileCount; GramCount = [int]$header.GramCount; RecordsPos = [long]$layout.RecordsPos
        GramsPos = [long]$layout.GramsPos; OffsetsPos = [long]$layout.OffsetsPos; PostingsPos = [long]$layout.PostingsPos
        RecordListPos = [long]$list.Offset; RecordListLength = [long]$list.Length
        RecordTablePos = $(if ($hasTables) { [long]$recordTable.Offset } else { -1L }); RecordTableLength = $(if ($hasTables) { [long]$recordTable.Length } else { 0L })
        PlaceTablePos = $(if ($hasTables) { [long]$placeTable.Offset } else { -1L }); PlaceTableLength = $(if ($hasTables) { [long]$placeTable.Length } else { 0L })
    }
}

function convertToGramPartTag {
    # 部分の種類（ASCII の 4 文字）を、区画に書く uint32 の値にする（1 文字目が下位のバイト）
    param (
        [string]$tag
    )

    return [System.BitConverter]::ToUInt32([System.Text.Encoding]::ASCII.GetBytes($tag), 0)
}

function convertFromGramPartTag {
    # 区画から読んだ部分の種類の値を、ASCII の 4 文字にする（convertToGramPartTag の逆）
    param (
        [uint32]$value
    )

    return [System.Text.Encoding]::ASCII.GetString([System.BitConverter]::GetBytes($value))
}

function newGramSegmentLayout {
    # 区画のファイルを書くときの並びを決める。
    # 並び: 見出し（決まった部分 32 バイト・欄と細かさと文字のそろえ方の名前（UTF-8。改行区切り）・部分の一覧）・
    #       文書の表・辞書・文書の一覧・ほかの部分（extraParts の順）・末尾の印（4 バイト）。
    #   extraParts: ほかの部分の @{ Tag; Length } の配列（記録まで の区画の部分など。文書まで の区画は持たない）
    # @{ FileCount; GramCount; PostingCount; Granularity; Strings（byte[]）; HeaderBytes; Parts（@{ Tag; Offset; Length } の並び）; Length（ファイル全体の長さ） } を返す
    param (
        [long]$fileCount,
        [long]$nameBytes,
        [long]$gramCount,
        [long]$postingCount,
        [string]$granularity = ${gramGranularityDocument},
        [object[]]$extraParts = @()
    )

    $strings = [System.Text.Encoding]::UTF8.GetBytes("${searchFilterFieldContent}`n$granularity`n${gramFoldName}")
    $sizes = New-Object System.Collections.Generic.List[object]
    $sizes.Add(@(${gramPartDocuments}, (20 * $fileCount + $nameBytes)))
    $sizes.Add(@(${gramPartDictionary}, (4 * $gramCount + 4 * ($gramCount + 1))))
    $sizes.Add(@(${gramPartDocumentList}, (4 * $postingCount)))
    foreach ($extra in $extraParts) {
        $sizes.Add(@([string]$extra.Tag, [long]$extra.Length))
    }
    $headerBytes = ${gramSegmentFixedBytes} + $strings.Length + ${gramSegmentPartBytes} * $sizes.Count
    $parts = New-Object System.Collections.Generic.List[hashtable]
    $position = [long]$headerBytes
    foreach ($size in $sizes) {
        $parts.Add(@{ Tag = $size[0]; Offset = $position; Length = [long]$size[1] })
        $position += [long]$size[1]
    }
    return @{
        FileCount = $fileCount; GramCount = $gramCount; PostingCount = $postingCount; Granularity = $granularity
        Strings = $strings; HeaderBytes = $headerBytes; Parts = $parts.ToArray(); Length = $position + 4
    }
}

function convertToGramSegmentHeader {
    # 区画のファイルの見出し（決まった部分・名前・部分の一覧）を作る。layout は newGramSegmentLayout の結果
    param (
        $layout
    )

    $bytes = New-Object 'byte[]' $layout.HeaderBytes
    $values = [int[]]@([int]${gramSegmentMagic}, ${gramSegmentVersion}, [int]$layout.HeaderBytes, $layout.Parts.Count,
        [int]$layout.FileCount, [int]$layout.GramCount, [int]$layout.PostingCount, $layout.Strings.Length)
    [System.Buffer]::BlockCopy($values, 0, $bytes, 0, ${gramSegmentFixedBytes})
    [System.Array]::Copy($layout.Strings, 0, $bytes, ${gramSegmentFixedBytes}, $layout.Strings.Length)
    $position = ${gramSegmentFixedBytes} + $layout.Strings.Length
    foreach ($part in $layout.Parts) {
        [System.Array]::Copy([System.BitConverter]::GetBytes([uint32](convertToGramPartTag $part.Tag)), 0, $bytes, $position, 4)
        [System.Array]::Copy([System.BitConverter]::GetBytes([long]$part.Offset), 0, $bytes, $position + 8, 8)
        [System.Array]::Copy([System.BitConverter]::GetBytes([long]$part.Length), 0, $bytes, $position + 16, 8)
        $position += ${gramSegmentPartBytes}
    }
    return , $bytes
}

function getGramSegmentHeaderLength {
    # 区画のファイルの先頭の決まった部分（32 バイト）から、見出し全体の長さを返す。印・版が違う・長さがおかしいときは -1
    # （前の版の区画も -1。読む側は読めない区画として作り直す）
    param (
        [byte[]]$bytes
    )

    if ($null -eq $bytes -or $bytes.Length -lt ${gramSegmentFixedBytes}) {
        return -1
    }
    $magic = [System.BitConverter]::ToInt32($bytes, 0)
    $version = [System.BitConverter]::ToInt32($bytes, 4)
    $length = [System.BitConverter]::ToInt32($bytes, 8)
    if ($magic -ne [int]${gramSegmentMagic} -or $version -ne ${gramSegmentVersion} -or $length -lt ${gramSegmentFixedBytes} -or $length -gt ${gramSegmentHeaderMax}) {
        return -1
    }
    return $length
}

function convertFromGramSegmentHeader {
    # 区画のファイルの見出し（getGramSegmentHeaderLength の長さ全体）を読む。
    # @{ FileCount; NameBytes; GramCount; PostingCount; Field; Granularity; Fold; HeaderBytes; Parts（種類 → @{ Offset; Length }）; Layout } を返す。
    # Layout は読む部分の場所（TicksPos・SizesPos・RecordsPos・NamesPos・GramsPos・OffsetsPos・PostingsPos）と、部分の終わりのいちばん後ろ（End）。
    # 印・版が違う・数が負・短い・欄か文字のそろえ方が今と違う・細かさを知らない・文書の表・辞書・文書の一覧が無いか長さが数に合わないときは $null
    # （読めない区画。呼び出し側は安全側に倒し、作る側は作り直す）。知らない種類の部分は飛ばす
    param (
        [byte[]]$bytes
    )

    $headerBytes = getGramSegmentHeaderLength $bytes
    if ($headerBytes -lt 0 -or $bytes.Length -lt $headerBytes) {
        return $null
    }
    $values = New-Object 'int[]' 8
    [System.Buffer]::BlockCopy($bytes, 0, $values, 0, ${gramSegmentFixedBytes})
    $partCount = $values[3]; $fileCount = $values[4]; $gramCount = $values[5]; $postingCount = $values[6]; $stringBytes = $values[7]
    if ($partCount -lt 0 -or $fileCount -lt 0 -or $gramCount -lt 0 -or $postingCount -lt 0 -or $stringBytes -lt 0 -or
        ${gramSegmentFixedBytes} + [long]$stringBytes + [long]${gramSegmentPartBytes} * $partCount -ne $headerBytes) {
        return $null
    }
    $names = [System.Text.Encoding]::UTF8.GetString($bytes, ${gramSegmentFixedBytes}, $stringBytes).Split([char]"`n")
    if ($names.Length -ne 3 -or $names[0] -cne ${searchFilterFieldContent} -or $names[2] -cne ${gramFoldName} -or
        -not ((testSameNameExactly $names[1] ${gramGranularityDocument}) -or (testSameNameExactly $names[1] ${gramGranularityRecord}))) {
        return $null
    }
    $parts = @{}
    $end = [long]$headerBytes
    for ($i = 0; $i -lt $partCount; $i++) {
        $position = ${gramSegmentFixedBytes} + $stringBytes + ${gramSegmentPartBytes} * $i
        $tag = convertFromGramPartTag ([System.BitConverter]::ToUInt32($bytes, $position))
        $offset = [System.BitConverter]::ToInt64($bytes, $position + 8)
        $length = [System.BitConverter]::ToInt64($bytes, $position + 16)
        if ($offset -lt $headerBytes -or $length -lt 0 -or $parts.ContainsKey($tag)) {
            return $null
        }
        $parts[$tag] = @{ Offset = $offset; Length = $length }
        $end = [Math]::Max($end, $offset + $length)
    }
    $documents = $parts[${gramPartDocuments}]
    $dictionary = $parts[${gramPartDictionary}]
    $list = $parts[${gramPartDocumentList}]
    # 知っている 3 つの部分は、作る側が書く順（文書の表 → 辞書 → 文書の一覧）に重ならずに並ぶ（場所だけが化けて別の部分を指す見出しを読まない）
    if ($null -eq $documents -or $null -eq $dictionary -or $null -eq $list -or
        $documents.Length -lt 20L * $fileCount -or ($fileCount -eq 0 -and $documents.Length -ne 0) -or
        $dictionary.Length -ne 8L * $gramCount + 4 -or $list.Length -ne 4L * $postingCount -or
        $documents.Offset + $documents.Length -gt $dictionary.Offset -or $dictionary.Offset + $dictionary.Length -gt $list.Offset) {
        return $null
    }
    $ticksPos = $documents.Offset
    return @{
        FileCount = $fileCount; NameBytes = [int]($documents.Length - 20L * $fileCount); GramCount = $gramCount; PostingCount = $postingCount
        Field = $names[0]; Granularity = $names[1]; Fold = $names[2]; HeaderBytes = $headerBytes; Parts = $parts
        Layout = @{
            TicksPos = $ticksPos; SizesPos = $ticksPos + 8L * $fileCount; RecordsPos = $ticksPos + 16L * $fileCount; NamesPos = $ticksPos + 20L * $fileCount
            GramsPos = $dictionary.Offset; OffsetsPos = $dictionary.Offset + 4L * $gramCount; PostingsPos = $list.Offset; End = $end
        }
    }
}

function testGramSegmentIntact {
    # 区画のファイルが壊れていないか: 見出しが読めて、ファイルの長さが目録に書いた長さと、いちばん後ろの部分の終わり + 末尾の印（4 バイト）に合い、末尾の印が正しい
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
    return ($actualLength -eq $tocLength -and $header.Layout.End + 4 -eq $actualLength -and $footer -eq [int]${gramSegmentFooter})
}

function convertFromGramToc {
    # 目録の行を読む。@{ Segments（@{ Name; Length } の配列。古い順）; Old（前の世代の区画の名前）; Next（次の区画の番号） } を返す。
    # 1 行目の印が違う・形の違う行がある・区画の名前が使えないときは $null（読めない目録。呼び出し側は安全側に倒す）。
    # 行: "seg<TAB>名前<TAB>長さ" / "old<TAB>名前" / "next<TAB>番号"
    param (
        [string[]]$lines
    )

    $rows = @($lines | Where-Object { $_ -ne "" -and $null -ne $_ })
    if ($rows.Count -eq 0 -or $rows[0] -ne "${gramTocMark}`t${gramTocVersion}") {
        return $null
    }
    $toc = @{ Segments = New-Object System.Collections.Generic.List[hashtable]; Old = New-Object System.Collections.Generic.List[string]; Next = 1 }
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
    # 目録を行にする（convertFromGramToc の逆）
    param (
        $toc
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("${gramTocMark}`t${gramTocVersion}")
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
    # 番号から区画のファイルの名前を作る（<欄の頭の文字><10 桁の番号>.seg。本文の欄は c0000000001.seg）
    param (
        [int]$number,
        [string]$field = ${searchFilterFieldContent}
    )

    return "{0}{1:D10}.seg" -f ${gramSegmentPrefixes}[$field], $number
}

function testGramSegmentName {
    # 目録から読んだ区画の名前として使えるか（目録は共有の場所で書き換えられうるため、パスにつなぐ前に形を確かめる）
    param (
        [string]$name
    )

    return ($name -cmatch '^c[0-9]{10}\.seg$')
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
    # @{ Files; Excluded（外した数）; Segments・Positions（Files と同じ並び。そのファイルを候補と決めた区画の segments の番号と、その区画の Names の番号。
    #   区画で決めなかった（どの区画にも無い・更新日時か大きさが違う）ファイルは -1） } を返す
    param (
        [object[]]$items,
        [object[]]$segments
    )

    $comparer = [System.StringComparer]::OrdinalIgnoreCase
    $kept = New-Object System.Collections.Generic.List[object]
    $keptSegments = New-Object System.Collections.Generic.List[int]
    $keptPositions = New-Object System.Collections.Generic.List[int]
    $excluded = 0
    foreach ($item in $items) {
        $keep = $true
        $decided = -1
        $at = -1
        for ($s = 0; $s -lt $segments.Count; $s++) {
            $segment = $segments[$s]
            $position = [Array]::BinarySearch($segment.Names, [string]$item.RelPath, $comparer)
            if ($position -lt 0) {
                continue
            }
            if ($segment.Ticks[$position] -eq [long]$item.Ticks -and $segment.Sizes[$position] -eq [long]$item.Size) {
                $keep = $segment.Candidates.Contains($position)
                $decided = $s
                $at = $position
            }
            break
        }
        if ($keep) {
            $kept.Add($item)
            $keptSegments.Add($decided)
            $keptPositions.Add($at)
        } else {
            $excluded++
        }
    }
    return @{ Files = $kept.ToArray(); Excluded = $excluded; Segments = $keptSegments.ToArray(); Positions = $keptPositions.ToArray() }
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

function getGramLiveFiles {
    # 本文インデックスのファイル（items）を、区画に載っているか（生きている記録があるか）で分ける。
    # ファイルの記録は、新しい区画から順に探して最初に載っていた区画のもので、更新日時と大きさが今と同じなら生きている（selectGramFiles と同じ見方）。
    # 生きている記録の無いファイル（どの区画にも無い・新しい区画の版が違う）は、区画に足す（Todo）。
    #   segments: 新しい順の区画（selectGramFiles と同じ形。Candidates は要らない）
    # @{ Todo（足すファイル。items の順）; Owners（int[]。items ごとの、生きている記録のある区画の位置（segments の番号）。無ければ -1）;
    #    LiveBytes（long[]。区画ごとの、生きている記録のファイルの大きさの合計）; LiveFiles（int[]。区画ごとの、生きている記録の数） } を返す
    param (
        [object[]]$items,
        [object[]]$segments
    )

    $comparer = [System.StringComparer]::OrdinalIgnoreCase
    $todo = New-Object System.Collections.Generic.List[object]
    $owners = New-Object 'int[]' $items.Count
    $liveBytes = New-Object 'long[]' $segments.Count
    $liveFiles = New-Object 'int[]' $segments.Count
    for ($i = 0; $i -lt $items.Count; $i++) {
        $item = $items[$i]
        $owners[$i] = -1
        for ($k = 0; $k -lt $segments.Count; $k++) {
            $position = [Array]::BinarySearch($segments[$k].Names, [string]$item.RelPath, $comparer)
            if ($position -lt 0) {
                continue
            }
            if ($segments[$k].Ticks[$position] -eq [long]$item.Ticks -and $segments[$k].Sizes[$position] -eq [long]$item.Size) {
                $owners[$i] = $k
                $liveBytes[$k] += [long]$item.Size
                $liveFiles[$k]++
            }
            break
        }
        if ($owners[$i] -lt 0) {
            $todo.Add($item)
        }
    }
    return @{ Todo = $todo.ToArray(); Owners = $owners; LiveBytes = $liveBytes; LiveFiles = $liveFiles }
}

function testGramSegmentFull {
    # 区画が「いっぱい」か: 生きている組の数（組の数 × 生きている大きさ / 載っている大きさ）が、1 つの区画の組の数の上限の半分以上。
    # いっぱいの区画は、段のまとめ直し（getGramMergeStart）でまとめない（組の数の上限で分かれるだけで、まとめても区画は減らない）
    #   segment: @{ LiveBytes; ListedBytes; Postings }
    param (
        $segment,
        [long]$limit = ${gramBatchPostings}
    )

    if ([long]$segment.ListedBytes -le 0) {
        return $false
    }
    $live = [double]$segment.Postings * [long]$segment.LiveBytes / [long]$segment.ListedBytes
    return ($live * 2 -ge $limit)
}

function getGramMergeStart {
    # 区画を足すときに、どの区画をまとめ直すかを決める（まとめ直しを段階的にする）。
    # まとめるのは、いちばん新しい区画から続く後ろの区画だけ（足すファイルと、その区画に生きている記録のあるファイルを数え直して、
    # 新しい区画にする。前の区画は書き換えないので、全部を数え直さずに済む）。古い順の番号で、まとめる最初の区画の位置を返す
    # （segments.Count ならまとめない）。決まりは次の 3 つ（docs/design/index-data/gram-index.md の「作り方」）。
    #   1. 段: 足す量（addedBytes）とまとめると決めた後ろの区画の生きている大きさの合計を acc とし、すぐ前の区画の生きている大きさが
    #      ratio × max(acc, floorBytes) 以下ならまとめに入れる（いっぱいの区画・作る細かさより細かい区画の手前で止める）。区画の大きさが古いほど ratio 倍より大きく育つので、
    #      区画の数は大きさの対数でしか増えず、1 つのファイルを数え直す回数も対数で済む。小さい区画（floorBytes 以下）は毎回まとまる。
    #   2. 空き: 載っている大きさの半分より多くが生きていない（消えた・新しい区画に移った）区画があれば、そこから後ろをまとめる（作る細かさより細かい区画は見ない）。
    #   3. 上限: まとめた後の区画の数が、区画の数の上限（testGramMergeNeeded）にかかるなら、かからなくなるまで前へ広げる。
    #   segments  : 古い順の @{ LiveBytes（生きている記録のファイルの大きさの合計）; ListedBytes（載っているファイルの大きさの合計）; Postings（組の数）;
    #               Finer（作る細かさより細かい区画か。C# の部品が使えなくなったとき、記録まで の区画を 文書まで に作り直さないため） }
    #   addedBytes: 足すファイルの大きさの合計（数えられない大きさのファイルは除く）
    param (
        [object[]]$segments,
        [long]$addedBytes,
        [int]$ratio = ${gramMergeRatio},
        [long]$floorBytes = ${gramMergeFloorBytes}
    )

    $count = $segments.Count
    $start = $count
    if ($addedBytes -gt 0) {
        $acc = $addedBytes
        while ($start -gt 0) {
            $previous = $segments[$start - 1]
            if ($previous.Finer -or (testGramSegmentFull $previous) -or [long]$previous.LiveBytes -gt $ratio * [Math]::Max($acc, $floorBytes)) {
                break
            }
            $acc += [long]$previous.LiveBytes
            $start--
        }
    }
    for ($i = 0; $i -lt $start; $i++) {
        if (!$segments[$i].Finer -and [long]$segments[$i].LiveBytes * 2 -lt [long]$segments[$i].ListedBytes) {
            $start = $i
            break
        }
    }
    if ($addedBytes -le 0 -and $start -eq $count) {
        return $count
    }
    $livePostings = 0L
    foreach ($segment in $segments) {
        if ([long]$segment.ListedBytes -gt 0) {
            $livePostings += [long][Math]::Floor([double]$segment.Postings * [long]$segment.LiveBytes / [long]$segment.ListedBytes)
        }
    }
    while ($start -gt 0 -and (testGramMergeNeeded ($start + 1) $livePostings)) {
        $start--
    }
    return $start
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

function getGramBuildGranularity {
    # 区画を作るときの細かさ。C# の部品が使えるときは 記録まで（行まで絞る）、使えないときは 文書まで（PowerShell が作る。今と同じ）
    param (
        [bool]$native
    )

    if ($native) {
        return ${gramGranularityRecord}
    }
    return ${gramGranularityDocument}
}

function getGramRecordParts {
    # 記録まで の区画で、文書の一覧の後ろに足す部分（newGramSegmentLayout の extraParts）。書く順は 記録の一覧・記録の表・場所の表
    param (
        [long]$recordListLength,
        [long]$recordTableLength,
        [long]$placeTableLength
    )

    return , @(
        @{ Tag = ${gramPartRecordList}; Length = $recordListLength }
        @{ Tag = ${gramPartRecordTable}; Length = $recordTableLength }
        @{ Tag = ${gramPartPlaceTable}; Length = $placeTableLength }
    )
}

function testGramNativeRetry {
    # C# の部品で 記録まで の区画を作るのに失敗した印（failedMark。失敗したときの DLL の版の印。無ければ空）があるインデックスで、
    # 今の DLL（版の印 mark）で、細かさをそろえるための作り直しを試すか。印が無い・DLL の版が変わったときだけ試す
    # （同じ DLL で同じ所で落ち続けて、毎回全部を作り直すのを繰り返さないため）
    param (
        [string]$failedMark,
        [string]$mark
    )

    return (!$failedMark -or $failedMark -cne $mark)
}

function getGramNativeFailedText {
    # C# の部品で gram 索引を作れず、PowerShell の道で作ったことを知らせる 1 行（インデックス作成のログ・画面エラーの記録）
    param (
        [string]$name,
        [string]$reason
    )

    return "高速化モジュールで gram 索引を作れなかったため、高速化モジュールを使わずに作りました（${name}。高速化モジュールを入れ直すまで、このインデックスは作り直しません）: $reason"
}

function testGramPartsWritten {
    # C# の部品が書いた区画の部分の長さ（lengths。文書の表・辞書・文書の一覧・記録の一覧・記録の表・場所の表の順）と、書き終えた位置（end。末尾の印の前）が、
    # 見出しの並び（layout。newGramSegmentLayout の結果）と合うか。合わない区画は使わない（呼ぶ側は PowerShell の道で作り直す）
    param (
        $layout,
        [long[]]$lengths,
        [long]$end
    )

    if ($layout.Parts.Count -ne $lengths.Count -or $layout.Length - 4 -ne $end) {
        return $false
    }
    for ($i = 0; $i -lt $lengths.Count; $i++) {
        if ($layout.Parts[$i].Length -ne $lengths[$i]) {
            return $false
        }
    }
    return $true
}

function getGramUpdatePlan {
    # 今の区画（segments。新しい順）と本文インデックスのファイル（items）から、何を数えるかを決める。
    # ふだんは、区画に載っていないファイルを足し、後ろの区画を段階的にまとめ直す（getGramMergeStart。まとめる区画に生きている記録のあるファイルだけを数え直す）。
    # 全部を作り直すのは、名前が昇順でない区画がある（並び替えの不具合のころに作られたもの）・作る細かさにそろっていない
    # （C# の部品を後から入れた。testGramGranularityRebuild）ときだけ。
    # @{ Rebuild（全部を作り直すか）; Merge（今の区画をまとめ直すか）; Keep（残す区画の数。目録の古い順の前から）; Todo（数えるファイル。名前の昇順）;
    #    Recounted（Todo のうち、今の区画に生きている記録があったファイルの数。数え直す文書の数） } を返す
    param (
        [object[]]$items,
        [object[]]$segments,
        $toc,
        [string]$granularity
    )

    $unsorted = $false
    $kinds = New-Object System.Collections.Generic.List[string]
    foreach ($segment in $segments) {
        $kinds.Add([string]$segment.Header.Granularity)
        if (!(testGramNamesSorted $segment.Names)) { $unsorted = $true }
    }
    $count = if ($toc) { $toc.Segments.Count } else { 0 }
    $rebuild = [bool]($toc -and ($unsorted -or (testGramGranularityRebuild $granularity $kinds.ToArray())))
    $live = getGramLiveFiles $items $segments
    # まとめる区画の数（新しい方から）。作り直すときは全部（まとめた区画が新しい版になるよう、今の区画は使わない）
    $merged = if ($rebuild) { $count } else { $count - (getGramMergeStart (getGramMergeSegments $segments $live $granularity) (getGramAddedBytes $live.Todo)) }
    $todo = New-Object System.Collections.Generic.List[object]
    $todo.AddRange([object[]]$live.Todo)
    $recounted = 0
    for ($i = 0; $i -lt $items.Count; $i++) {
        if ($live.Owners[$i] -ge 0 -and $live.Owners[$i] -lt $merged) {
            $todo.Add($items[$i])
            $recounted++
        }
    }
    $sorted = @()
    if ($todo.Count -gt 0) {
        $sorted = sortGramItemsByName $todo.ToArray()
    }
    return @{ Rebuild = $rebuild; Merge = ($merged -gt 0); Keep = $count - $merged; Todo = $sorted; Recounted = $recounted }
}

function getGramMergeSegments {
    # 区画（segments。新しい順。Header.Granularity を持つ）と、getGramLiveFiles の結果（live）と、作る細かさ（granularity）から、
    # getGramMergeStart に渡す古い順の区画の大きさ（@{ LiveBytes; ListedBytes; Postings; Finer }）を作る
    param (
        [object[]]$segments,
        $live,
        [string]$granularity
    )

    $list = New-Object System.Collections.Generic.List[hashtable]
    for ($k = $segments.Count - 1; $k -ge 0; $k--) {
        $listed = 0L
        foreach ($size in $segments[$k].Sizes) { $listed += $size }
        $finer = ($granularity -cne ${gramGranularityRecord} -and [string]$segments[$k].Header.Granularity -ceq ${gramGranularityRecord})
        $list.Add(@{ LiveBytes = $live.LiveBytes[$k]; ListedBytes = $listed; Postings = [long]$segments[$k].Header.PostingCount; Finer = $finer })
    }
    return , $list.ToArray()
}

function getGramAddedBytes {
    # 足すファイル（todo）の大きさの合計。数えられない大きさ（contentIndexSearchMaxBytes を超える）のファイルは、区画に載らず毎回足す側に残るので除く。
    # 読めない・壊れているファイルは数えてみるまで分からないので入る（当たりは失わず、数え直しが少し増えるだけ）
    param (
        [object[]]$todo
    )

    $bytes = 0L
    foreach ($item in $todo) {
        if ([long]$item.Size -le ${contentIndexSearchMaxBytes}) { $bytes += [long]$item.Size }
    }
    return $bytes
}

function newGramTocAfter {
    # 区画を足した後の目録を作る。今の区画（toc.Segments。古い順）の前から keep 個を残し、その後ろに新しい区画（newSegments。@{ Name; Length }）を足す。
    # 残さなかった区画（まとめ直した区画）は 1 世代だけ old に残す（前の世代の old は外す。次の回の始めに消える）。目録が無かったときは新しい区画だけ
    param (
        $toc,
        [int]$keep,
        [object[]]$newSegments,
        [int]$next
    )

    $newToc = @{ Segments = New-Object System.Collections.Generic.List[hashtable]; Old = New-Object System.Collections.Generic.List[string]; Next = $next }
    if ($toc) {
        for ($i = 0; $i -lt $toc.Segments.Count; $i++) {
            if ($i -lt $keep) { $newToc.Segments.Add($toc.Segments[$i]) } else { $newToc.Old.Add($toc.Segments[$i].Name) }
        }
    }
    foreach ($segment in $newSegments) { $newToc.Segments.Add($segment) }
    return $newToc
}

function testGramGranularityRebuild {
    # 今の区画の細かさ（granularities）を、作る細かさ（target）にそろえるため、全部を作り直すか。
    # C# の部品を後から入れたとき（作るのが 記録まで で、文書まで の区画が残っている）だけ $true。
    # C# の部品が使えなくなったとき（作るのが 文書まで）は、記録まで の区画を作り直さない（PowerShell は文書までの部分だけを読める）
    param (
        [string]$target,
        [string[]]$granularities
    )

    if ($target -cne ${gramGranularityRecord}) {
        return $false
    }
    return (@($granularities | Where-Object { $_ -cne ${gramGranularityRecord} }).Count -gt 0)
}

function testGramMergeNeeded {
    # 区画の数が上限にかかるか: まとめたあとの区画の数（組の数 / limit の切り上げ）より、区画が上限の分以上に多いとき（getGramMergeStart が、かからなくなるまでまとめる区画を広げる）。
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
