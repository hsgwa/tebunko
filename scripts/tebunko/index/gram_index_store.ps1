# gram 索引（2-gram の索引。決まりは search/gram_index.ps1）の読み書き（状態層）。
# 索引はインデックス名ごとのフォルダ（$workspace.GramDir\<インデックス名>）に、区画のファイル（g<番号>.seg）と目録（toc.tsv）を置く。
# 区画は書き終えてから目録に足すため、途中で止まっても前の目録のままで使える。
# 読む側は共有モード（ReadWrite|Delete）で開くため、書く側が古い区画を消すのを妨げない。消せなくても（開かれている）エラーにしない。
# 消すのは次のインデックス作成の始め（目録に載っていない区画）で、まとめ直して外した区画は 1 世代だけ残す（目録の old）。

# 本文インデックスのファイルの 2-gram を並列に数えるときのスレッドの数の上限と、1 つの作業にまとめる量
${gramWorkerMax} = 4
${gramTaskBytes} = 8MB
${gramTaskFiles} = 200

function openGramShared {
    # 区画・目録を共有モード（ReadWrite|Delete）で開く。bufferSize 1 は読み込みの先読みをしない（位置を指して少しずつ読むため）
    param (
        [string]$path,
        [int]$bufferSize = 1
    )

    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    return [System.IO.FileStream]::new((toLongPath $path), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share, $bufferSize)
}

function readGramBytes {
    # stream の position から count バイト読む（足りなければ例外）
    param (
        $stream,
        [long]$position,
        [int]$count
    )

    $buffer = New-Object 'byte[]' $count
    if ($count -eq 0) {
        return , $buffer
    }
    [void]$stream.Seek($position, [System.IO.SeekOrigin]::Begin)
    $done = 0
    while ($done -lt $count) {
        $read = $stream.Read($buffer, $done, $count - $done)
        if ($read -le 0) {
            throw "区画のファイルが途中で終わっています"
        }
        $done += $read
    }
    return , $buffer
}

function readGramArray {
    # stream の position から、要素 count 個（1 つ elementBytes バイト）の配列を読む。type は 'int' 'long' 'uint32'
    param (
        $stream,
        [long]$position,
        [int]$count,
        [string]$type,
        [int]$elementBytes
    )

    $values = switch ($type) {
        'int' { , (New-Object 'int[]' $count) }
        'long' { , (New-Object 'long[]' $count) }
        default { , (New-Object 'uint32[]' $count) }
    }
    if ($count -gt 0) {
        $bytes = readGramBytes $stream $position ($count * $elementBytes)
        [System.Buffer]::BlockCopy($bytes, 0, $values, 0, $count * $elementBytes)
    }
    return , $values
}

function writeGramArray {
    # 配列 array の startIndex から count 個を stream に書く（4MB ずつ）
    param (
        $stream,
        $array,
        [int]$elementBytes,
        [long]$startIndex,
        [long]$count
    )

    $chunkElements = [int](4MB / $elementBytes)
    $buffer = New-Object 'byte[]' ($chunkElements * $elementBytes)
    $position = $startIndex
    $end = $startIndex + $count
    while ($position -lt $end) {
        $take = [int][Math]::Min($chunkElements, $end - $position)
        [System.Buffer]::BlockCopy($array, [int]($position * $elementBytes), $buffer, 0, $take * $elementBytes)
        $stream.Write($buffer, 0, $take * $elementBytes)
        $position += $take
    }
}

function fillGramInts {
    # int 配列 array の start から count 個を value にする（最初の 1 つに入れて、Buffer.BlockCopy を倍々に使って広げる）
    param (
        [int[]]$array,
        [int]$start,
        [int]$count,
        [int]$value
    )

    if ($count -le 0) {
        return
    }
    $array[$start] = $value
    $filled = 1
    while ($filled -lt $count) {
        $copyCount = [Math]::Min($filled, $count - $filled)
        [System.Buffer]::BlockCopy($array, $start * 4, $array, ($start + $filled) * 4, $copyCount * 4)
        $filled += $copyCount
    }
}

function newGramFilesSection {
    # 節 1（ファイル表）に書く値を作る。files は名前（RelPath。大文字と小文字を区別せず昇順）の順の @{ RelPath; Ticks; Size }
    param (
        [object[]]$files
    )

    $count = $files.Count
    $ticks = New-Object 'long[]' $count
    $sizes = New-Object 'long[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $ticks[$i] = [long]$files[$i].Ticks
        $sizes[$i] = [long]$files[$i].Size
    }
    $nameBytes = [System.Text.Encoding]::UTF8.GetBytes(([string[]]@($files | ForEach-Object { [string]$_.RelPath }) -join "`n"))
    $layout = getGramFilesSectionLayout 0 $count $nameBytes.Length
    return @{ Count = $count; Ticks = $ticks; Sizes = $sizes; NameBytes = $nameBytes; Length = $layout.Length }
}

function newGramPairsSection {
    # 節 2（組 → ファイル）に書く値を作る。(2-gram, ファイルの番号) の組を、2-gram の順に並べる。
    # gramArrays は files と同じ順の、ファイルごとの 2-gram の値（uint32[]。重複なし）
    param (
        [object[]]$gramArrays
    )

    $count = $gramArrays.Count
    $total = 0
    foreach ($array in $gramArrays) { $total += $array.Length }
    $grams = New-Object 'uint32[]' $total
    $owners = New-Object 'int[]' $total
    $position = 0
    $distinct = New-Object 'System.Collections.Generic.HashSet[uint32]'
    for ($i = 0; $i -lt $count; $i++) {
        $length = $gramArrays[$i].Length
        if ($length -gt 0) {
            [System.Array]::Copy($gramArrays[$i], 0, $grams, $position, $length)
            fillGramInts $owners $position $length $i
            $distinct.UnionWith([uint32[]]$gramArrays[$i])
            $position += $length
        }
    }
    [System.Array]::Sort($grams, $owners)
    $gramCount = $distinct.Count
    $distinct = $null

    $dictionary = New-Object 'uint32[]' $gramCount
    $offsets = New-Object 'int[]' ($gramCount + 1)
    $group = -1
    $last = [uint32]0
    for ($i = 0; $i -lt $total; $i++) {
        $value = $grams[$i]
        if ($group -lt 0 -or $value -ne $last) {
            $group++
            $dictionary[$group] = $value
            $offsets[$group] = $i
            $last = $value
        }
    }
    $offsets[$gramCount] = $total
    $layout = getGramPairsSectionLayout 0 $gramCount $total
    return @{ GramCount = $gramCount; Total = $total; Dictionary = $dictionary; Offsets = $offsets; Owners = $owners; Length = $layout.Length }
}

function newGramPlacesSection {
    # 節 3（場所の一覧）に書く値を作る。dataArrays は files と同じ順の、ファイルごとの @{ Places（convertToGramPlaceData）; Blocks; Length }。
    # 名前（元のファイル名・場所の名前）は、区画の中で 1 回ずつ置く
    param (
        [object[]]$dataArrays
    )

    $fileCount = $dataArrays.Count
    $starts = New-Object 'int[]' ($fileCount + 1)
    $total = 0
    for ($f = 0; $f -lt $fileCount; $f++) {
        $total += $dataArrays[$f].Places.Count
        $starts[$f + 1] = $total
    }
    $section = @{ FileCount = $fileCount; Total = $total; Starts = $starts }
    foreach ($key in @('Book', 'Location', 'Start', 'End', 'FirstLine')) { $section[$key] = New-Object 'int[]' $total }
    $section.Cell = New-Object 'byte[]' $total
    $nameIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
    $nameList = New-Object System.Collections.Generic.List[string]
    for ($f = 0; $f -lt $fileCount; $f++) {
        $data = $dataArrays[$f].Places
        $map = New-Object 'int[]' $data.Names.Length
        for ($n = 0; $n -lt $map.Length; $n++) {
            $number = 0
            if (!$nameIndex.TryGetValue($data.Names[$n], [ref]$number)) {
                $number = $nameList.Count
                $nameIndex[$data.Names[$n]] = $number
                $nameList.Add($data.Names[$n])
            }
            $map[$n] = $number
        }
        for ($i = 0; $i -lt $data.Count; $i++) {
            $section.Book[$starts[$f] + $i] = $map[$data.Book[$i]]
            $section.Location[$starts[$f] + $i] = $map[$data.Location[$i]]
        }
        foreach ($key in @('Start', 'End', 'FirstLine', 'Cell')) { [System.Array]::Copy($data[$key], 0, $section[$key], $starts[$f], $data.Count) }
    }
    $nameBytes = New-Object System.IO.MemoryStream
    $nameOffsets = New-Object 'int[]' ($nameList.Count + 1)
    for ($n = 0; $n -lt $nameList.Count; $n++) {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($nameList[$n])
        $nameBytes.Write($bytes, 0, $bytes.Length)
        $nameOffsets[$n + 1] = [int]$nameBytes.Length
    }
    $section.NameOffsets = $nameOffsets
    $section.NameBytes = $nameBytes.ToArray()
    $section.NameCount = $nameList.Count
    $section.Length = (getGramPlacesSectionLayout 0 $fileCount $total $nameList.Count $section.NameBytes.Length).Length
    return $section
}

function newGramBlocksSection {
    # 節 4（ブロック表）に書く値を作る。dataArrays は newGramPlacesSection と同じ
    param (
        [object[]]$dataArrays
    )

    $fileCount = $dataArrays.Count
    $starts = New-Object 'int[]' ($fileCount + 1)
    $lengths = New-Object 'int[]' $fileCount
    $total = 0
    for ($f = 0; $f -lt $fileCount; $f++) {
        $total += $dataArrays[$f].Blocks.Count
        $starts[$f + 1] = $total
        $lengths[$f] = [int]$dataArrays[$f].Length
    }
    $section = @{ FileCount = $fileCount; Total = $total; Starts = $starts; Lengths = $lengths }
    foreach ($key in @('Place', 'Char', 'Line')) {
        $section[$key] = New-Object 'int[]' $total
        for ($f = 0; $f -lt $fileCount; $f++) {
            [System.Array]::Copy($dataArrays[$f].Blocks[$key], 0, $section[$key], $starts[$f], $dataArrays[$f].Blocks.Count)
        }
    }
    $section.Length = (getGramBlocksSectionLayout 0 $fileCount $total).Length
    return $section
}

function writeGramSections {
    # 区画の節 1 から 4 を stream に順に書く（writeGramSegment の中身。節の中身は newGram*Section の値）
    param (
        $stream,
        $filesSection,
        $pairs,
        $places,
        $blocks
    )

    writeGramArray $stream ([int[]]@($filesSection.Count, $filesSection.NameBytes.Length)) 4 0 2
    writeGramArray $stream $filesSection.Ticks 8 0 $filesSection.Count
    writeGramArray $stream $filesSection.Sizes 8 0 $filesSection.Count
    $stream.Write($filesSection.NameBytes, 0, $filesSection.NameBytes.Length)

    writeGramArray $stream ([int[]]@($pairs.GramCount, $pairs.Total)) 4 0 2
    writeGramArray $stream $pairs.Dictionary 4 0 $pairs.GramCount
    writeGramArray $stream $pairs.Offsets 4 0 ($pairs.GramCount + 1)
    writeGramArray $stream $pairs.Owners 4 0 $pairs.Total

    writeGramArray $stream ([int[]]@($places.FileCount, $places.Total, $places.NameCount, $places.NameBytes.Length)) 4 0 4
    writeGramArray $stream $places.Starts 4 0 ($places.FileCount + 1)
    writeGramArray $stream $places.NameOffsets 4 0 ($places.NameCount + 1)
    $stream.Write($places.NameBytes, 0, $places.NameBytes.Length)
    foreach ($key in @('Book', 'Location', 'Start', 'End', 'FirstLine')) { writeGramArray $stream $places[$key] 4 0 $places.Total }
    $stream.Write($places.Cell, 0, $places.Total)

    writeGramArray $stream ([int[]]@($blocks.FileCount, $blocks.Total)) 4 0 2
    writeGramArray $stream $blocks.Starts 4 0 ($blocks.FileCount + 1)
    writeGramArray $stream $blocks.Lengths 4 0 $blocks.FileCount
    foreach ($key in @('Place', 'Char', 'Line')) { writeGramArray $stream $blocks[$key] 4 0 $blocks.Total }
}

function fillGramBytes {
    # byte 配列 array のすべてを value にする（最初の 1 つに入れて、Buffer.BlockCopy を倍々に使って広げる）
    param (
        [byte[]]$array,
        [byte]$value
    )

    if ($array.Length -eq 0) {
        return
    }
    $array[0] = $value
    $filled = 1
    while ($filled -lt $array.Length) {
        $copyCount = [Math]::Min($filled, $array.Length - $filled)
        [System.Buffer]::BlockCopy($array, 0, $array, $filled, $copyCount)
        $filled += $copyCount
    }
}

function newGramTableSection {
    # 節 5（組の表）に書く値を作る。merged は区画の偶数位置の組の出現数（mergeGramRunCounts の結果）、frequent は頻出の組（selectGramFrequent。位置を持たない）
    param (
        $merged,
        $frequent
    )

    $flags = New-Object 'byte[]' $merged.Grams.Length
    fillGramBytes $flags 1
    foreach ($gram in $frequent) {
        $index = [Array]::BinarySearch($merged.Grams, [uint32]$gram)
        if ($index -ge 0) {
            $flags[$index] = 0
        }
    }
    return @{ Grams = $merged.Grams; Counts = $merged.Counts; Flags = $flags; Length = (getGramTableSectionLayout 0 $merged.Grams.Length).Length }
}

function writeGramSegment {
    # 区画のファイル（版 2）を書く。一時ファイルに書き終えてから名前を付けるため、途中で止まっても区画としては見えない。
    #   files     : 名前（RelPath。大文字と小文字を区別せず昇順）の順の @{ RelPath; Ticks; Size }
    #   gramArrays: files と同じ順の、ファイルごとの 2-gram の値（uint32[]。重複なし）
    #   dataArrays: files と同じ順の、ファイルごとの @{ Places（convertToGramPlaceData）; Blocks（getGramBlockAnchors）; Length（本文の文字数） }
    #   table     : newGramTableSection（節 5 の中身）
    #   positions : { param ($state) } 節 6（位置の並び）のファイルごとの塊を、files の順に addGramPositionBlob $state <塊> で足す
    # @{ Length; Postings } を返す
    param (
        [string]$path,
        [object[]]$files,
        [object[]]$gramArrays,
        [object[]]$dataArrays,
        $table,
        [scriptblock]$positions
    )

    $filesSection = newGramFilesSection $files
    $pairs = newGramPairsSection $gramArrays
    $places = newGramPlacesSection $dataArrays
    $blocks = newGramBlocksSection $dataArrays
    $headerBytes = ${gramSegmentFixedBytes} + ${gramSectionEntryBytes} * 6
    $longPath = toLongPath $path
    $tmp = "$longPath.tmp"
    $stream = [System.IO.FileStream]::new($tmp, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
        # 先頭は、節 6 の長さが決まってから書く（ここでは場所だけ空けておく）
        $stream.Write((New-Object 'byte[]' $headerBytes), 0, $headerBytes)
        writeGramSections $stream $filesSection $pairs $places $blocks
        writeGramTableSection $stream $table.Grams $table.Counts $table.Flags
        $state = beginGramPositionsSection $stream $files.Count
        & $positions $state
        $positionsLength = endGramPositionsSection $state
        $footer = [System.BitConverter]::GetBytes([int]${gramSegmentFooter})
        $stream.Write($footer, 0, 4)
        $header = convertToGramSegmentHeader @(
            @{ Kind = ${gramSectionFiles}; Length = $filesSection.Length }, @{ Kind = ${gramSectionPairs}; Length = $pairs.Length }
            @{ Kind = ${gramSectionPlaces}; Length = $places.Length }, @{ Kind = ${gramSectionBlocks}; Length = $blocks.Length }
            @{ Kind = ${gramSectionGramTable}; Length = $table.Length }, @{ Kind = ${gramSectionPositions}; Length = $positionsLength }
        )
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        $stream.Write($header, 0, $header.Length)
        $length = $stream.Length
    } finally {
        $stream.Dispose()
    }
    [System.IO.File]::Move($tmp, $longPath)
    return @{ Length = $length; Postings = $pairs.Total }
}

function completeGramHeader {
    # 版 2 の先頭（convertFromGramSegmentHeader の結果）に、節 1・節 2 の件数（各節の先頭）を読み足して、版 1 と同じ形
    # （FileCount・NameBytes・GramCount・PostingCount・Layout）にする。節 1・2 が無い・長さが合わないときは $null
    param (
        $stream,
        $header
    )

    $files = $header.Sections[${gramSectionFiles}]
    $pairs = $header.Sections[${gramSectionPairs}]
    if ($null -eq $files -or $null -eq $pairs -or $files.Length -lt 8 -or $pairs.Length -lt 8) {
        return $null
    }
    $first = readGramArray $stream $files.Pos 2 'int' 4
    $second = readGramArray $stream $pairs.Pos 2 'int' 4
    if ($first[0] -lt 0 -or $first[1] -lt 0 -or $second[0] -lt 0 -or $second[1] -lt 0) {
        return $null
    }
    $filesLayout = getGramFilesSectionLayout $files.Pos $first[0] $first[1]
    $pairsLayout = getGramPairsSectionLayout $pairs.Pos $second[0] $second[1]
    if ($filesLayout.Length -ne $files.Length -or $pairsLayout.Length -ne $pairs.Length) {
        return $null
    }
    $header.FileCount = $first[0]
    $header.NameBytes = $first[1]
    $header.GramCount = $second[0]
    $header.PostingCount = $second[1]
    $header.Layout = @{
        TicksPos = $filesLayout.TicksPos; SizesPos = $filesLayout.SizesPos; NamesPos = $filesLayout.NamesPos
        GramsPos = $pairsLayout.GramsPos; OffsetsPos = $pairsLayout.OffsetsPos; PostingsPos = $pairsLayout.PostingsPos
    }
    return $header
}

function openGramSegment {
    # 区画のファイル（版 1・版 2）を開き、壊れていなければ @{ Stream; Header; Names; Ticks; Sizes; Path } を返す（Candidates は検索のとき足す）。
    # Header は FileCount・GramCount・Layout などを持ち、版 2 は Sections（節の目次）も持つ。
    # 無い・読めない・壊れている（長さが先頭と目録に合わない・末尾の印が違う）ときは $null
    param (
        [string]$path,
        [long]$tocLength
    )

    $stream = $null
    try {
        $stream = openGramShared $path
        $length = $stream.Length
        $size = 0
        if ($length -ge (${gramSegmentFixedBytes} + 4)) {
            $size = getGramSegmentHeaderSize (readGramBytes $stream 0 ${gramSegmentFixedBytes})
        }
        if ($size -eq 0 -or $length -lt ($size + 4)) {
            $stream.Dispose()
            return $null
        }
        $header = convertFromGramSegmentHeader (readGramBytes $stream 0 $size)
        $footer = [System.BitConverter]::ToInt32((readGramBytes $stream ($length - 4) 4), 0)
        if (!(testGramSegmentIntact $header $length $tocLength $footer)) {
            $stream.Dispose()
            return $null
        }
        if ($header.Version -eq ${gramSegmentVersion}) {
            $header = completeGramHeader $stream $header
            if ($null -eq $header) {
                $stream.Dispose()
                return $null
            }
        }
        $files = $header.FileCount
        $layout = $header.Layout
        $names = [string[]]@()
        if ($files -gt 0) {
            $text = [System.Text.Encoding]::UTF8.GetString((readGramBytes $stream $layout.NamesPos $header.NameBytes))
            $names = [string[]]$text.Split([char]"`n")
            if ($names.Length -ne $files) {
                $stream.Dispose()
                return $null
            }
        }
        return @{
            Stream = $stream; Header = $header; Path = $path; Names = $names
            Ticks = (readGramArray $stream $layout.TicksPos $files 'long' 8)
            Sizes = (readGramArray $stream $layout.SizesPos $files 'long' 8)
        }
    } catch {
        if ($stream) {
            $stream.Dispose()
        }
        return $null
    }
}

function readGramPlaceTable {
    # 区画の節 3（場所の一覧）を丸ごと読み、@{ FileStarts; Names（string[]）; Book; Location; Start; End; FirstLine（int[]）; Cell（byte[]）} を返す
    # （getGramFilePlaces がファイルの番号で場所を取り出す）。節が無い・壊れているときは $null
    param (
        $segment
    )

    $section = $segment.Header.Sections[${gramSectionPlaces}]
    if ($null -eq $section -or $section.Length -lt 16) {
        return $null
    }
    $stream = $segment.Stream
    $preamble = readGramArray $stream $section.Pos 4 'int' 4
    $layout = getGramPlacesSectionLayout $section.Pos $preamble[0] $preamble[1] $preamble[2] $preamble[3]
    if ($preamble[0] -ne $segment.Header.FileCount -or $layout.Length -ne $section.Length -or ($preamble | Where-Object { $_ -lt 0 })) {
        return $null
    }
    $count = $preamble[1]
    $nameOffsets = readGramArray $stream $layout.NameOffsetsPos ($preamble[2] + 1) 'int' 4
    $nameBytes = readGramBytes $stream $layout.NamesPos $preamble[3]
    $names = New-Object 'string[]' $preamble[2]
    for ($n = 0; $n -lt $names.Length; $n++) {
        $names[$n] = [System.Text.Encoding]::UTF8.GetString($nameBytes, $nameOffsets[$n], $nameOffsets[$n + 1] - $nameOffsets[$n])
    }
    return @{
        FileStarts = (readGramArray $stream $layout.StartsPos ($preamble[0] + 1) 'int' 4); Names = $names
        Book = (readGramArray $stream $layout.BookPos $count 'int' 4); Location = (readGramArray $stream $layout.LocationPos $count 'int' 4)
        Start = (readGramArray $stream $layout.StartPos $count 'int' 4); End = (readGramArray $stream $layout.EndPos $count 'int' 4)
        FirstLine = (readGramArray $stream $layout.FirstLinePos $count 'int' 4); Cell = (readGramBytes $stream $layout.CellPos $count)
    }
}

function readGramBlockTable {
    # 区画の節 4（ブロック表）を丸ごと読み、@{ FileStarts; Lengths; Place; Char; Line（int[]）} を返す。節が無い・壊れているときは $null
    param (
        $segment
    )

    $section = $segment.Header.Sections[${gramSectionBlocks}]
    if ($null -eq $section -or $section.Length -lt 8) {
        return $null
    }
    $stream = $segment.Stream
    $preamble = readGramArray $stream $section.Pos 2 'int' 4
    $layout = getGramBlocksSectionLayout $section.Pos $preamble[0] $preamble[1]
    if ($preamble[0] -ne $segment.Header.FileCount -or $preamble[1] -lt 0 -or $layout.Length -ne $section.Length) {
        return $null
    }
    $count = $preamble[1]
    return @{
        FileStarts = (readGramArray $stream $layout.StartsPos ($preamble[0] + 1) 'int' 4); Lengths = (readGramArray $stream $layout.LengthsPos $preamble[0] 'int' 4)
        Place = (readGramArray $stream $layout.PlacePos $count 'int' 4); Char = (readGramArray $stream $layout.CharPos $count 'int' 4)
        Line = (readGramArray $stream $layout.LinePos $count 'int' 4)
    }
}

function closeGramSegments {
    param (
        [object[]]$segments
    )

    foreach ($segment in $segments) {
        if ($segment -and $segment.Stream) {
            $segment.Stream.Dispose()
        }
    }
}

function findGramInSegment {
    # 区画の 2-gram の表（昇順）から値 gram を二分探索し、位置を返す（無ければ -1）。表は読み込まず、位置を指して 4 バイトずつ読む
    param (
        $segment,
        [uint32]$gram
    )

    $low = 0
    $high = $segment.Header.GramCount - 1
    $base = $segment.Header.Layout.GramsPos
    while ($low -le $high) {
        $middle = $low + (($high - $low) -shr 1)
        $found = [System.BitConverter]::ToUInt32((readGramBytes $segment.Stream ($base + 4L * $middle) 4), 0)
        if ($found -eq $gram) {
            return $middle
        }
        if ($found -lt $gram) {
            $low = $middle + 1
        } else {
            $high = $middle - 1
        }
    }
    return -1
}

function getGramCandidates {
    # 区画の中で、検索語のすべての 2-gram（grams）を含むファイルの番号（Names の位置）の集まりを HashSet[int] で返す
    param (
        $segment,
        [uint32[]]$grams
    )

    $starts = New-Object 'int[]' $grams.Length
    $counts = New-Object 'int[]' $grams.Length
    for ($i = 0; $i -lt $grams.Length; $i++) {
        $k = findGramInSegment $segment $grams[$i]
        if ($k -lt 0) {
            return New-Object 'System.Collections.Generic.HashSet[int]'
        }
        $pair = readGramArray $segment.Stream ($segment.Header.Layout.OffsetsPos + 4L * $k) 2 'int' 4
        $starts[$i] = $pair[0]
        $counts[$i] = $pair[1] - $pair[0]
    }
    # 少ないものから読む（共通部分が空になればそれ以上読まない）
    [System.Array]::Sort($counts, $starts)
    $rows = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $grams.Length; $i++) {
        if ($counts[$i] -le 0) {
            return New-Object 'System.Collections.Generic.HashSet[int]'
        }
        $rows.Add((readGramArray $segment.Stream ($segment.Header.Layout.PostingsPos + 4L * $starts[$i]) $counts[$i] 'int' 4))
    }
    return , (intersectGramRows $rows.ToArray())
}

function readGramToc {
    # 目録を読む（convertFromGramToc の形）。無い・読めない・形が違うときは $null
    param (
        [string]$dir
    )

    $path = "$($dir.TrimEnd('\'))\${gramTocFileName}"
    if (![System.IO.File]::Exists((toLongPath $path))) {
        return $null
    }
    try {
        $stream = openGramShared $path 4096
        try {
            $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8, $true)
            return convertFromGramToc ($reader.ReadToEnd() -split "\r?\n")
        } finally {
            $stream.Dispose()
        }
    } catch {
        return $null
    }
}

function writeGramToc {
    # 目録を書く。一時ファイルに書き終えてから置き換える（途中で止まっても前の目録が残る）
    param (
        [string]$dir,
        $toc
    )

    $path = toLongPath "$($dir.TrimEnd('\'))\${gramTocFileName}"
    $tmp = "$path.tmp"
    [System.IO.File]::WriteAllText($tmp, ((convertToGramToc $toc) -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding($false)))
    if ([System.IO.File]::Exists($path)) {
        [System.IO.File]::Replace($tmp, $path, [NullString]::Value)
    } else {
        [System.IO.File]::Move($tmp, $path)
    }
}

function removeGramFilesNotInToc {
    # 目録（seg・old）に載っていない区画と、書きかけの一時ファイルを消す。消せなくても（開かれている）エラーにしない。
    # toc が $null（目録が無い・読めない）なら、区画をすべて消す
    param (
        [string]$dir,
        $toc
    )

    $longDir = toLongPath $dir
    if (![System.IO.Directory]::Exists($longDir)) {
        return
    }
    $keep = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($toc) {
        foreach ($segment in $toc.Segments) { [void]$keep.Add($segment.Name) }
        foreach ($name in $toc.Old) { [void]$keep.Add($name) }
    }
    foreach ($pattern in @(${gramSegmentFilePattern}, "*.tmp")) {
        foreach ($file in [System.IO.Directory]::GetFiles($longDir, $pattern)) {
            if (!$keep.Contains([System.IO.Path]::GetFileName($file))) {
                try { [System.IO.File]::Delete($file) } catch { }
            }
        }
    }
}

function getFileGramData {
    # 本文インデックスのファイル 1 つの 2-gram（重複なし・昇順の uint32[]）・場所の一覧・ブロック表を、1 回の読みで作って
    # @{ Grams; Places（convertToGramPlaceData）; Blocks（getGramBlockAnchors）; Length（本文の文字数）; Runs（偶数位置の組と出現数。getGramRunCounts）} で返す。
    # 読む前と後でファイルの更新日時・大きさが、数えたとき（ticks・size）と同じときだけ返す（読む間に書き換わったら、
    # 古い日時に新しい中身の 2-gram を付けてしまうため）。読めない・大きすぎる・形が読めない（版が違うなど）ときは $null（索引に載せず、必ず照合する）
    param (
        [string]$path,
        [long]$ticks,
        [long]$size
    )

    try {
        if ($size -gt ${contentIndexSearchMaxBytes}) {
            return $null
        }
        $info = [System.IO.FileInfo]::new((toLongPath $path))
        if ($info.Length -ne $size -or $info.LastWriteTimeUtc.Ticks -ne $ticks) {
            return $null
        }
        $text = readContentIndexText $path
        $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
        addTextGrams $set (getContentIndexBodyText $text)
        $places = convertToGramPlaceData (readContentIndexPlaces $text)
        $blocks = getGramBlockAnchors $text $places
        $runs = getGramRunCounts (getGramEvenValues $text $places)
        $length = $text.Length
        $after = [System.IO.FileInfo]::new((toLongPath $path))
        if ($after.Length -ne $size -or $after.LastWriteTimeUtc.Ticks -ne $ticks) {
            return $null
        }
        $values = New-Object 'uint32[]' $set.Count
        $set.CopyTo($values)
        [System.Array]::Sort($values)
        return @{ Grams = $values; Places = $places; Blocks = $blocks; Length = $length; Runs = $runs }
    } catch {
        return $null
    }
}

function splitGramDataTasks {
    # 本文インデックスのファイル（items）を、1 つの作業にまとめる範囲（@{ Start; Count }）に分ける（大きさ gramTaskBytes か gramTaskFiles 件まで）
    param (
        [object[]]$items
    )

    $tasks = New-Object System.Collections.Generic.List[hashtable]
    $start = 0
    $bytes = 0L
    for ($i = 0; $i -lt $items.Count; $i++) {
        $bytes += [long]$items[$i].Size
        if ($bytes -ge ${gramTaskBytes} -or ($i - $start + 1) -ge ${gramTaskFiles} -or $i -eq $items.Count - 1) {
            $tasks.Add(@{ Start = $start; Count = $i - $start + 1 })
            $start = $i + 1
            $bytes = 0L
        }
    }
    return , $tasks
}

function newGramDataPool {
    # getFileGramData を並列に動かすプール（WorkerPool）を作る。各スレッドには必要な関数・値だけを読み込む。
    # インデックス作成の処理のため、スレッドの優先度を下げる
    param (
        [int]$workers
    )

    $functions = @("getFileGramData", "addTextGrams", "getContentIndexBodyText", "readContentIndexText", "toLongPath", "readContentIndexPlaces", "addContentIndexPlace",
        "getIndexRebuildMessage", "testContentIndexCellPrefixed", "testCellPrefixedPlace", "convertContentIndexMetaToPlace", "decodeContentIndexValue",
        "getContentIndexFileKind", "getOfficeFileKind", "testTextExtension", "testPdfExtension", "testSourceBookName",
        "convertToGramPlaceData", "getGramBlockAnchors", "findGramBlockLineStart", "countGramLineFeeds",
        "getGramEvenValues", "getGramRunCounts", "getGramSortedRuns", "getGramKeyLowerBound", "getFileGramPositions", "newGramPositionKeys", "newGramPositionBlob", "newGramPositionBlobNone", "compressGramPositionBlock")
    $variables = @("contentIndexSearchMaxBytes", "contentIndexMark", "contentIndexVersion", "contentIndexSplitVersion", "indexRebuildMessage", "officeFileKinds",
        "contentIndexPlaceKeys", "placeKindShape", "placeKindComment", "placeKindHeaderFooter", "placeKindEmbed", "textExtensions", "pdfExtensions",
        "officeExtensions", "displayControlChars", "gramBlockChars", "gramPositionBlockEntries")
    return [WorkerPool]::new($workers, (newWorkerState $functions $variables), $Host, "BelowNormal")
}

# 本文インデックスのファイルの gram 索引の値を作る各スレッドで動かすスクリプト。@{ Data（getFileGramData の並び）} を返す
${gramDataJobScript} = {
    param ($paths, $ticks, $sizes)
    $ErrorActionPreference = "Stop"
    $found = New-Object 'object[]' $paths.Count
    for ($i = 0; $i -lt $paths.Count; $i++) {
        $found[$i] = getFileGramData $paths[$i] $ticks[$i] $sizes[$i]
    }
    @{ Data = $found }
}

function getFilesGramData {
    # 本文インデックスのファイル（items。@{ Path; Ticks; Size }）の getFileGramData を作る（並列）。items と同じ順の配列を返す
    # （作れなかったものは $null）。shouldStop が $true を返したら、始めていない分を作らずに $null を返す。
    # onProgress は { param($done, $total) }（作り終えたファイルの数。作業 1 つが終わるごとに呼ぶ）
    param (
        [object[]]$items,
        [int]$workers = 0,
        [scriptblock]$shouldStop = $null,
        [scriptblock]$onProgress = $null
    )

    $results = New-Object 'object[]' $items.Count
    if ($items.Count -eq 0) {
        return , $results
    }
    $tasks = splitGramDataTasks $items
    if ($workers -le 0) {
        $workers = [Math]::Min([Environment]::ProcessorCount, ${gramWorkerMax})
    }
    $workers = [Math]::Min($workers, $tasks.Count)
    $done = 0
    if ($workers -le 1) {
        foreach ($task in $tasks) {
            if ($shouldStop -and (& $shouldStop)) {
                break
            }
            for ($i = $task.Start; $i -lt $task.Start + $task.Count; $i++) {
                $results[$i] = getFileGramData $items[$i].Path $items[$i].Ticks $items[$i].Size
            }
            $done += $task.Count
            if ($onProgress) { & $onProgress $done $items.Count }
        }
        return , $results
    }

    $pool = newGramDataPool $workers
    $pending = New-Object System.Collections.Generic.Queue[hashtable]
    $jobScript = ${gramDataJobScript}.ToString()
    try {
        $next = 0
        while ($next -lt $tasks.Count -or $pending.Count -gt 0) {
            while ($pending.Count -lt $workers * 2 -and $next -lt $tasks.Count) {
                if ($shouldStop -and (& $shouldStop)) {
                    $next = $tasks.Count
                    break
                }
                $task = $tasks[$next]
                $range = $items[$task.Start..($task.Start + $task.Count - 1)]
                $paths = [string[]]@($range | ForEach-Object { $_.Path })
                $ticks = [long[]]@($range | ForEach-Object { $_.Ticks })
                $sizes = [long[]]@($range | ForEach-Object { $_.Size })
                $pending.Enqueue(@{ Job = $pool.Submit($jobScript, @($paths, $ticks, $sizes)); Start = $task.Start; Count = $task.Count })
                $next++
            }
            if ($pending.Count -eq 0) {
                break
            }
            $entry = $pending.Dequeue()
            $output = $pool.Receive($entry.Job)
            if ($output.Count -gt 0) {
                $found = $output[0].Data
                for ($i = 0; $i -lt $found.Count; $i++) {
                    $results[$entry.Start + $i] = $found[$i]
                }
            }
            $done += $entry.Count
            if ($onProgress) { & $onProgress $done $items.Count }
        }
    } finally {
        foreach ($entry in $pending) {
            $pool.Cancel($entry.Job)
        }
        $pool.Close()
    }
    return , $results
}

function openGramTocSegments {
    # 目録の区画を新しい順に開く。@{ Segments（List）; Broken（開けない・壊れた区画があった。開いた分は閉じて空にする）;
    # Legacy（前の版の目録・区画がある。作り直す）} を返す。前の版の目録の区画は開かない
    param (
        [string]$dir,
        $toc
    )

    $segments = New-Object System.Collections.Generic.List[object]
    $state = @{ Segments = $segments; Broken = $false; Legacy = $false }
    if ($null -eq $toc) {
        return $state
    }
    if ($toc.Version -ne ${gramSegmentVersion}) {
        $state.Legacy = $true
        return $state
    }
    for ($i = $toc.Segments.Count - 1; $i -ge 0; $i--) {
        $segment = openGramSegment "$dir\$($toc.Segments[$i].Name)" $toc.Segments[$i].Length
        if ($null -eq $segment) {
            closeGramSegments $segments.ToArray()
            $segments.Clear()
            $state.Broken = $true
            break
        }
        $segment.Name = $toc.Segments[$i].Name
        $segments.Add($segment)
        if (!(testGramSegmentCurrent $segment.Header)) {
            $state.Legacy = $true
        }
    }
    return $state
}

function getGramLivePostings {
    # まとめた後の数の基準にする、生きている組の数。古い区画に残った重複（変わる前の版）と消えたファイルの分を、
    # 「今のファイルの数 / 全区画のファイルの数」の割合で除く
    param (
        $segments,
        [int]$itemCount
    )

    $postings = 0L
    $listedFiles = 0L
    foreach ($segment in $segments) {
        $postings += $segment.Header.PostingCount
        $listedFiles += $segment.Header.FileCount
    }
    if ($listedFiles -gt $itemCount) {
        $postings = [long][Math]::Floor([double]$postings * $itemCount / $listedFiles)
    }
    return $postings
}

function getFileGramPositions {
    # 本文インデックスのファイル 1 つの位置の並び（節 6 のファイルの塊。newGramPositionBlob）を、本文を読み直して作る（2 回目の読み）。
    # 1 回目（getFileGramData）の更新日時・大きさ・本文の長さと違う（読む間に書き換わった）・読めないときは、位置を持たない塊（newGramPositionBlobNone）を返す
    # （検索は、位置を持たないファイルを全文の経路で照合する）
    #   places: 1 回目の場所の一覧（convertToGramPlaceData）/ length: 1 回目の本文の文字数 / frequent: 頻出の組（位置に入れない）
    param (
        [string]$path,
        [long]$ticks,
        [long]$size,
        $places,
        [int]$length,
        $frequent
    )

    try {
        $info = [System.IO.FileInfo]::new((toLongPath $path))
        if ($info.Length -ne $size -or $info.LastWriteTimeUtc.Ticks -ne $ticks) {
            return , (newGramPositionBlobNone)
        }
        $text = readContentIndexText $path
        $after = [System.IO.FileInfo]::new((toLongPath $path))
        if ($text.Length -ne $length -or $after.Length -ne $size -or $after.LastWriteTimeUtc.Ticks -ne $ticks) {
            return , (newGramPositionBlobNone)
        }
        $keys = newGramPositionKeys (getGramEvenValues $text $places) $frequent
        return , (newGramPositionBlob $keys)
    } catch {
        return , (newGramPositionBlobNone)
    }
}

# 位置の並びを作る各スレッドで動かすスクリプト。@{ Blobs（getFileGramPositions の並び）} を返す
${gramPositionJobScript} = {
    param ($paths, $ticks, $sizes, $places, $lengths, $frequent)
    $ErrorActionPreference = "Stop"
    $found = New-Object 'object[]' $paths.Count
    for ($i = 0; $i -lt $paths.Count; $i++) {
        $found[$i] = getFileGramPositions $paths[$i] $ticks[$i] $sizes[$i] $places[$i] $lengths[$i] $frequent
    }
    @{ Blobs = $found }
}

function addGramPositionBlobs {
    # 節 6 の、items（区画に載せるファイル）の塊を作り、ファイルの順に state へ足す（並列。足すのはこのスレッドだけ）。
    # shouldStop が $true を返したら、"GramStopped" を投げる（書きかけの区画は捨てる）。onProgress は { param($done, $total) }（作り終えたファイルの数）
    param (
        $state,
        [object[]]$items,
        [object[]]$datas,
        $frequent,
        [int]$workers = 0,
        [scriptblock]$shouldStop = $null,
        [scriptblock]$onProgress = $null
    )

    $tasks = splitGramDataTasks $items
    if ($workers -le 0) {
        $workers = [Math]::Min([Environment]::ProcessorCount, ${gramWorkerMax})
    }
    $workers = [Math]::Min($workers, $tasks.Count)
    $done = 0
    if ($workers -le 1) {
        for ($i = 0; $i -lt $items.Count; $i++) {
            if ($shouldStop -and (& $shouldStop)) { throw "GramStopped" }
            addGramPositionBlob $state (getFileGramPositions $items[$i].Path $items[$i].Ticks $items[$i].Size $datas[$i].Places $datas[$i].Length $frequent)
            $done++
            if ($onProgress) { & $onProgress $done $items.Count }
        }
        return
    }
    $pool = newGramDataPool $workers
    $pending = New-Object System.Collections.Generic.Queue[hashtable]
    try {
        $next = 0
        while ($next -lt $tasks.Count -or $pending.Count -gt 0) {
            while ($pending.Count -lt $workers * 2 -and $next -lt $tasks.Count) {
                if ($shouldStop -and (& $shouldStop)) { throw "GramStopped" }
                $task = $tasks[$next]
                $range = $items[$task.Start..($task.Start + $task.Count - 1)]
                $places = [object[]]@($datas[$task.Start..($task.Start + $task.Count - 1)] | ForEach-Object { $_.Places })
                $lengths = [int[]]@($datas[$task.Start..($task.Start + $task.Count - 1)] | ForEach-Object { $_.Length })
                $arguments = @([string[]]@($range | ForEach-Object { $_.Path }), [long[]]@($range | ForEach-Object { $_.Ticks }), [long[]]@($range | ForEach-Object { $_.Size }), $places, $lengths, $frequent)
                $pending.Enqueue(@{ Job = $pool.Submit(${gramPositionJobScript}.ToString(), $arguments); Count = $task.Count })
                $next++
            }
            $entry = $pending.Dequeue()
            foreach ($blob in $pool.Receive($entry.Job)[0].Blobs) {
                addGramPositionBlob $state $blob
            }
            $done += $entry.Count
            if ($onProgress) { & $onProgress $done $items.Count }
        }
    } finally {
        foreach ($entry in $pending) {
            $pool.Cancel($entry.Job)
        }
        $pool.Close()
    }
}

function writeGramSegments {
    # 数えたファイルの値（values。getFilesGramData の結果。todo と同じ順）を、組の数で区切って区画として書く（数えられなかった $null は載せない）。
    # 区画ごとに、偶数位置の組の出現数を足して頻出の組を決め（節 5）、本文を読み直して位置の並びを書く（節 6）。
    # 区画の番号は next から。@{ Segments（@{ Name; Length }）; Files（載せたファイルの数）; Next（次の番号）} を返す。
    # 止めるよう言われたら "GramStopped" を投げる。onProgress は { param($done, $total) }（total は todo の数の 2 倍。1 回目の数えと 2 回目の位置の並びで半分ずつ）
    param (
        [string]$dir,
        [object[]]$todo,
        [object[]]$values,
        [int]$next,
        [int]$workers = 0,
        [scriptblock]$shouldStop = $null,
        [scriptblock]$onProgress = $null
    )

    $listed = New-Object System.Collections.Generic.List[object]
    $grams = New-Object System.Collections.Generic.List[object]
    $datas = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $todo.Count; $i++) {
        if ($null -ne $values[$i]) {
            $listed.Add($todo[$i])
            $grams.Add($values[$i].Grams)
            $datas.Add($values[$i])
        }
    }
    $segments = New-Object System.Collections.Generic.List[hashtable]
    $base = $todo.Count
    if ($listed.Count -gt 0) {
        $counts = New-Object 'int[]' $grams.Count
        for ($i = 0; $i -lt $grams.Count; $i++) { $counts[$i] = $grams[$i].Length }
        foreach ($batch in (splitGramBatches $counts)) {
            $segmentName = getGramSegmentName $next
            $next++
            $items = $listed.GetRange($batch.Start, $batch.Count).ToArray()
            $batchDatas = $datas.GetRange($batch.Start, $batch.Count).ToArray()
            $merged = mergeGramRunCounts @($batchDatas | ForEach-Object { $_.Runs.Grams }) @($batchDatas | ForEach-Object { $_.Runs.Counts })
            $frequent = selectGramFrequent $merged.Grams $merged.Counts
            $table = newGramTableSection $merged $frequent
            $report = $null
            if ($onProgress) {
                $callback = $onProgress
                $offset = $base + $batch.Start
                $report = { param ($d, $t) & $callback ($offset + $d) (2 * $base) }.GetNewClosure()
            }
            $positions = { param ($state) addGramPositionBlobs $state $items $batchDatas $frequent $workers $shouldStop $report }
            $written = writeGramSegment "$dir\$segmentName" $items $grams.GetRange($batch.Start, $batch.Count).ToArray() $batchDatas $table $positions
            $segments.Add(@{ Name = $segmentName; Length = $written.Length })
        }
    }
    return @{ Segments = $segments; Files = $listed.Count; Next = $next }
}

function newGramProgress {
    # 進み具合の通知（updateGramIndexOf の onProgress）を、(done, total) の形に包む。total は scale 倍にする。onProgress が無ければ $null
    param (
        [scriptblock]$onProgress,
        [string]$name,
        [int]$scale
    )

    if (!$onProgress) {
        return $null
    }
    $callback = $onProgress
    $indexName = $name
    $factor = $scale
    return { param ($done, $total) & $callback $indexName $done ($factor * $total) }.GetNewClosure()
}

function updateGramIndexOf {
    # インデックス 1 つ（name）の gram 索引を、本文インデックスのファイルの今の状態に合わせる。
    # 区画に載っていないファイル（新しい・更新日時か大きさが変わった）の 2-gram・場所の一覧・ブロック表を作り、区画として足す。
    # 区画が多くなったら（testGramMergeNeeded）、前の版（版 1）の目録・区画があるときは、すべてのファイルを作り直して 1 つにまとめる。
    # 目録に載っていない区画は始めに消す。shouldStop が $true を返したら、目録を書かずに止める（書いた区画は次の回に消える）。
    # onProgress は { param($name, $done, $total) }（作り終えたファイルの数）。
    # @{ Added（足した区画の数）; Files（数えたファイルの数）; Merged（作り直したか）; Stopped } を返す
    param (
        [string]$indexRoot,
        [string]$gramRoot,
        [string]$name,
        [scriptblock]$shouldStop = $null,
        [int]$workers = 0,
        [scriptblock]$onProgress = $null
    )

    $result = @{ Added = 0; Files = 0; Merged = $false; Stopped = $false }
    $dir = "$($gramRoot.TrimEnd('\'))\$name"
    $items = [object[]](findContentIndexFiles $indexRoot $name $true)
    if ($items.Count -eq 0) {
        [void](removeDirectoryUnder $dir $gramRoot)
        return $result
    }
    $toc = readGramToc $dir
    removeGramFilesNotInToc $dir $toc

    # 今の区画（新しい順）。ひとつでも開けない・壊れているときは、目録ごと捨てて作り直す（開けない区画の行を、他の区画の行が隠さないため）
    $opened = openGramTocSegments $dir $toc
    $segments = $opened.Segments
    try {
        $next = 1
        if ($opened.Broken) {
            $next = $toc.Next
            $toc = $null
            removeGramFilesNotInToc $dir $null
        } elseif ($toc) {
            $next = $toc.Next
        }
        $existing = if ($toc) { @($toc.Segments | ForEach-Object { $_.Name }) } else { @() }
        $merge = [bool]($toc -and ($opened.Legacy -or (testGramMergeNeeded ($segments.Count + 1) (getGramLivePostings $segments $items.Count))))
        $todo = if ($merge) { $items } else { getGramFilesToAdd $items $segments.ToArray() }
        if ($todo.Count -eq 0) {
            return $result
        }
        # 作り直すときは、まとめた区画が新しい版になるよう、今の区画は使わない
        $todo = [object[]]@($todo)
        $keys = [string[]]@($todo | ForEach-Object { [string]$_.RelPath })
        [System.Array]::Sort($keys, $todo, [System.StringComparer]::OrdinalIgnoreCase)

        if (!(newDirectoryUnder $dir $gramRoot)) {
            throw "gram 索引の置き場の外か、途中にリンクがあるため、作れません: $dir"
        }
        # 進み具合は、1 回目の数え・2 回目の位置の並びで半分ずつ（全体は todo の数の 2 倍）
        $values = getFilesGramData $todo $workers $shouldStop (newGramProgress $onProgress $name 2)
        if ($shouldStop -and (& $shouldStop)) {
            $result.Stopped = $true
            return $result
        }
        try {
            $written = writeGramSegments $dir $todo $values $next $workers $shouldStop (newGramProgress $onProgress $name 1)
        } catch {
            if ($_.Exception.Message -ne "GramStopped") { throw }
            $result.Stopped = $true
            return $result
        }
        $newToc = @{ Version = ${gramSegmentVersion}; Segments = New-Object System.Collections.Generic.List[hashtable]; Old = New-Object System.Collections.Generic.List[string]; Next = $written.Next }
        if ($toc -and !$merge) {
            foreach ($segment in $toc.Segments) { $newToc.Segments.Add($segment) }
        } elseif ($toc) {
            foreach ($segmentName in $existing) { $newToc.Old.Add($segmentName) }
        }
        foreach ($segment in $written.Segments) { $newToc.Segments.Add($segment) }
        writeGramToc $dir $newToc
        $result.Added = $written.Segments.Count; $result.Files = $written.Files
        $result.Merged = $merge
    } finally {
        closeGramSegments $segments.ToArray()
    }
    return $result
}

function readGramTocVersion {
    # 目録（toc.tsv）の 1 行目の版を返す（前の版 = 1・今の版 = 2）。目録が無い・読めない・印が違うときは 0
    param (
        [string]$dir
    )

    $path = "$($dir.TrimEnd('\'))\${gramTocFileName}"
    if (![System.IO.File]::Exists((toLongPath $path))) {
        return 0
    }
    try {
        $stream = openGramShared $path 4096
        try {
            $line = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8, $true).ReadLine()
        } finally {
            $stream.Dispose()
        }
        foreach ($version in @(${gramSegmentLegacyVersion}, ${gramSegmentVersion})) {
            if ($line -eq "${gramTocMark}`t${version}") { return $version }
        }
    } catch {
        return 0
    }
    return 0
}

function findLegacyGramIndexNames {
    # 前の版（版 1）の gram 索引があるインデックスの名前を返す（索引のフォルダの目録の 1 行目が版 1 で、そのインデックスがまだあるもの）。
    # 作り直すかどうかを利用者に尋ねる対象。目録だけを読む（区画は開かない）
    param (
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir
    )

    $found = New-Object System.Collections.Generic.List[string]
    $longGram = toLongPath $gramRoot.TrimEnd("\")
    if (![System.IO.Directory]::Exists($longGram)) {
        return @()
    }
    foreach ($dir in [System.IO.Directory]::GetDirectories($longGram)) {
        $name = [System.IO.Path]::GetFileName($dir)
        if ((testStoredIndexName $name) -or ![System.IO.Directory]::Exists((toLongPath "$($indexRoot.TrimEnd('\'))\$name"))) {
            continue
        }
        if ((readGramTocVersion (fromLongPath $dir)) -eq ${gramSegmentLegacyVersion}) {
            $found.Add($name)
        }
    }
    return $found.ToArray()
}

function updateGramIndexes {
    # インデックスのフォルダ（indexRoot）の直下にあるインデックスすべての gram 索引を合わせ、無くなったインデックスの索引を消す。
    # インデックス 1 つの失敗は、そのインデックスを飛ばして続ける（索引が古いだけで検索は安全側に倒れる）。
    # @{ Added; Files; Failed（落ちたインデックスの @{ Name; Reason }）} を返す。shouldStop が $true を返したら止める
    param (
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir,
        [scriptblock]$shouldStop = $null,
        [int]$workers = 0,
        [scriptblock]$onProgress = $null
    )

    $summary = @{ Added = 0; Files = 0; Failed = (New-Object System.Collections.Generic.List[hashtable]) }
    $longIndex = toLongPath $indexRoot.TrimEnd("\")
    $names = @()
    if ([System.IO.Directory]::Exists($longIndex)) {
        $names = getGramIndexNames ([string[]]@([System.IO.Directory]::GetDirectories($longIndex) | ForEach-Object { [System.IO.Path]::GetFileName($_) }))
    }
    $known = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in $names) {
        [void]$known.Add($name)
        if ($shouldStop -and (& $shouldStop)) {
            return $summary
        }
        try {
            $one = updateGramIndexOf $indexRoot $gramRoot $name $shouldStop $workers $onProgress
            $summary.Added += $one.Added
            $summary.Files += $one.Files
        } catch {
            $summary.Failed.Add(@{ Name = $name; Reason = $_.Exception.Message })
        }
    }
    # 無くなったインデックスの索引
    $longGram = toLongPath $gramRoot.TrimEnd("\")
    if ([System.IO.Directory]::Exists($longGram)) {
        foreach ($dir in [System.IO.Directory]::GetDirectories($longGram)) {
            $name = [System.IO.Path]::GetFileName($dir)
            if (!$known.Contains($name)) {
                try {
                    [void](removeDirectoryUnder (fromLongPath $dir) $gramRoot)
                } catch {
                    $summary.Failed.Add(@{ Name = $name; Reason = $_.Exception.Message })
                }
            }
        }
    }
    return $summary
}

function removeGramIndexOf {
    # インデックス name を消したとき、gram 索引の同じフォルダを消す。置き場の下で途中にリンクが無いときだけ消す。
    # 消せなくても（開かれている）例外のまま返す。呼び出し側が続けるかを決める
    param (
        [string]$name,
        [string]$gramRoot = $workspace.GramDir
    )

    return removeDirectoryUnder "$($gramRoot.TrimEnd('\'))\$name" $gramRoot
}

function getGramPreviewMarks {
    # 本文インデックスのファイル path（更新日時 ticks・大きさ size）の、元のファイル book・場所 location の firstLine 行目をプレビューに読むための控え
    # （readContentIndexLines の marks の形。Places は区画の場所の一覧、Checkpoints は目当ての行の手前のブロックのアンカー）を、gram 索引の区画から作る。
    # 全体を読んで場所の一覧を作り直さず、アンカーの位置から読めるようにする。
    # 区画が使えない（無い・前の版・壊れている・ファイルが区画より新しい・場所が無い）ときは $null（呼び出し側が今までどおり全体を読む）
    param (
        [string]$path,
        [long]$ticks,
        [long]$size,
        [string]$book,
        [string]$location,
        [int]$firstLine,
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir
    )

    try {
        $full = [System.IO.Path]::GetFullPath((fromLongPath $path))
        $root = [System.IO.Path]::GetFullPath($indexRoot).TrimEnd("\") + "\"
        if (!$full.StartsWith($root, [System.StringComparison]::OrdinalIgnoreCase) -or $full.IndexOf("\", $root.Length) -lt 0) {
            return $null
        }
        $rel = $full.Substring($root.Length)
        $dir = "$($gramRoot.TrimEnd('\'))\$($rel.Substring(0, $rel.IndexOf('\')))"
        $toc = readGramToc $dir
        if ($null -eq $toc -or $toc.Version -ne ${gramSegmentVersion}) {
            return $null
        }
        for ($i = $toc.Segments.Count - 1; $i -ge 0; $i--) {
            $segment = openGramSegment "$dir\$($toc.Segments[$i].Name)" $toc.Segments[$i].Length
            if ($null -eq $segment) {
                return $null
            }
            try {
                $position = [Array]::BinarySearch($segment.Names, $rel, [System.StringComparer]::OrdinalIgnoreCase)
                if ($position -lt 0) {
                    continue
                }
                if ($segment.Ticks[$position] -ne $ticks -or $segment.Sizes[$position] -ne $size -or !(testGramSegmentCurrent $segment.Header)) {
                    return $null
                }
                $start = getGramPreviewStart (readGramPlaceTable $segment) (readGramBlockTable $segment) $position $book $location $firstLine
                if ($null -eq $start) {
                    return $null
                }
                $checkpoints = @{}
                if ($start.Line -gt 1) {
                    $own = @{}
                    $own[[int]$start.Line] = [int]$start.Char
                    $checkpoints["$book`t$location"] = $own
                }
                return @{ Path = (toLongPath $path); Ticks = $ticks; Size = $size; Places = $start.Places; Checkpoints = $checkpoints }
            } finally {
                closeGramSegments @($segment)
            }
        }
    } catch {
        return $null
    }
    return $null
}
