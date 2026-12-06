# gram 索引（2-gram の索引。決まりは search/gram_index.ps1）の読み書き（状態層）。
# 索引はインデックス名ごとのフォルダ（$workspace.GramDir\<インデックス名>）に、区画のファイル（c<番号>.seg）と目録（toc.tsv）を置く。
# 前の版の形の目録・区画は読まず（readGramToc・openGramSegment が $null を返す）、目録が無いときと同じく作り直す。
# 区画は書き終えてから目録に足すため、途中で止まっても前の目録のままで使える。
# 読む側は共有モード（ReadWrite|Delete）で開くため、書く側が古い区画を消すのを妨げない。消せなくても（開かれている）エラーにしない。
# 消すのは次のインデックス作成の始め（目録に載っていない区画）で、まとめ直して外した区画は 1 世代だけ残す（目録の old）。

# 本文インデックスのファイルの 2-gram を並列に数えるときのスレッドの数の上限と、1 つの作業にまとめる量
${gramWorkerMax} = 4
${gramTaskBytes} = 8MB
${gramTaskFiles} = 200
# 記録まで の区画を作るとき、記録の番号の並びを書く一時ファイルの名前の頭（<頭>.<作業の番号>.tmp。区画を書き終えたら消す）
${gramRunFilePrefix} = "gram-run"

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

function newGramPostings {
    # ファイルごとの 2-gram の値（gramArrays。番号はファイルの番号。値の数の合計 total）から、辞書と文書の一覧を作る。
    # (2-gram, ファイルの番号) の組を 2-gram の順に並べ、@{ Dictionary（uint32[]。2-gram の値の昇順）; Offsets（int[]。2-gram ごとの Owners の始まり。最後は total）; Owners（int[]。ファイルの番号） } を返す
    param (
        [object[]]$gramArrays,
        [long]$total
    )

    $grams = New-Object 'uint32[]' $total
    $owners = New-Object 'int[]' $total
    $position = 0
    $distinct = New-Object 'System.Collections.Generic.HashSet[uint32]'
    for ($i = 0; $i -lt $gramArrays.Count; $i++) {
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
    return @{ Dictionary = $dictionary; Offsets = $offsets; Owners = $owners }
}

function writeGramSegment {
    # 区画のファイルを書く。一時ファイルに書き終えてから名前を付けるため、途中で止まっても区画としては見えない。
    #   files     : 名前（RelPath。大文字と小文字を区別せず昇順）の順の @{ RelPath; Ticks; Size }
    #   gramArrays: files と同じ順の、ファイルごとの 2-gram の値（uint32[]。重複なし）
    #   extraParts: 文書の一覧の後ろに足す部分（@{ Tag; Bytes } の配列。文書まで の区画は持たない。記録まで の区画の部分を
    #               読む側が飛ばせることを確かめるために使う）と、そのときの細かさ（granularity）
    # 区画は 文書まで（文書の表・辞書・文書の一覧）。記録の数は数えない（-1）。@{ Length; Postings } を返す
    param (
        [string]$path,
        [object[]]$files,
        [object[]]$gramArrays,
        [object[]]$extraParts = @(),
        [string]$granularity = ${gramGranularityDocument}
    )

    $count = $files.Count
    $ticks = New-Object 'long[]' $count
    $sizes = New-Object 'long[]' $count
    $records = New-Object 'int[]' $count
    fillGramInts $records 0 $count ${gramRecordsUnknown}
    $total = 0
    for ($i = 0; $i -lt $count; $i++) {
        $ticks[$i] = [long]$files[$i].Ticks
        $sizes[$i] = [long]$files[$i].Size
        $total += $gramArrays[$i].Length
    }
    $nameBytes = [System.Text.Encoding]::UTF8.GetBytes(([string[]]@($files | ForEach-Object { [string]$_.RelPath }) -join "`n"))
    $postings = newGramPostings $gramArrays $total
    $gramCount = $postings.Dictionary.Length

    $extras = @($extraParts | ForEach-Object { @{ Tag = $_.Tag; Length = $_.Bytes.Length } })
    $layout = newGramSegmentLayout $count $nameBytes.Length $gramCount $total $granularity $extras
    $longPath = toLongPath $path
    $tmp = "$longPath.tmp"
    $stream = [System.IO.FileStream]::new($tmp, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None)
    try {
        $header = convertToGramSegmentHeader $layout
        $stream.Write($header, 0, $header.Length)
        # 文書の表
        writeGramArray $stream $ticks 8 0 $count
        writeGramArray $stream $sizes 8 0 $count
        writeGramArray $stream $records 4 0 $count
        $stream.Write($nameBytes, 0, $nameBytes.Length)
        # 辞書
        writeGramArray $stream $postings.Dictionary 4 0 $gramCount
        writeGramArray $stream $postings.Offsets 4 0 ($gramCount + 1)
        # 文書の一覧
        writeGramArray $stream $postings.Owners 4 0 $total
        foreach ($extra in $extraParts) {
            $stream.Write($extra.Bytes, 0, $extra.Bytes.Length)
        }
        $footer = [System.BitConverter]::GetBytes([int]${gramSegmentFooter})
        $stream.Write($footer, 0, 4)
    } finally {
        $stream.Dispose()
    }
    [System.IO.File]::Move($tmp, $longPath)
    return @{ Length = $layout.Length; Postings = $total }
}

function openGramSegment {
    # 区画のファイルを開き、壊れていなければ @{ Stream; Header; Names; Ticks; Sizes; Path } を返す（Candidates は検索のとき足す）。
    # 読むのは見出しと文書の表だけ（辞書・文書の一覧は検索のとき位置を指して読む。記録まで の区画の部分は読まない）。
    # 無い・読めない・壊れている（長さが見出しと目録に合わない・末尾の印が違う）・前の版の形・欄か文字のそろえ方が今と違うときは $null
    param (
        [string]$path,
        [long]$tocLength
    )

    $stream = $null
    try {
        $stream = openGramShared $path
        $length = $stream.Length
        if ($length -lt (${gramSegmentFixedBytes} + 4)) {
            $stream.Dispose()
            return $null
        }
        $headerBytes = getGramSegmentHeaderLength (readGramBytes $stream 0 ${gramSegmentFixedBytes})
        if ($headerBytes -lt 0 -or $headerBytes + 4 -gt $length) {
            $stream.Dispose()
            return $null
        }
        $header = convertFromGramSegmentHeader (readGramBytes $stream 0 $headerBytes)
        $footer = [System.BitConverter]::ToInt32((readGramBytes $stream ($length - 4) 4), 0)
        if (!(testGramSegmentIntact $header $length $tocLength $footer)) {
            $stream.Dispose()
            return $null
        }
        $files = $header.FileCount
        $layout = $header.Layout
        $names = @()
        if ($files -gt 0) {
            $text = [System.Text.Encoding]::UTF8.GetString((readGramBytes $stream $layout.NamesPos $header.NameBytes))
            $names = [string[]]$text.Split([char]"`n")
            if ($names.Length -ne $files) {
                $stream.Dispose()
                return $null
            }
        } else {
            $names = [string[]]@()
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

function getGramFilterCandidates {
    # 区画の中で、絞りの条件（filter。testGramFilterUsable が $true のもの）のすべての節を満たすファイルの番号の集まりを HashSet[int] で返す。
    # 節が無ければ $null（すべてが候補の意味にはしない）。呼ぶ側は testGramFilterUsable で、節の無い条件を先に外す
    param (
        $segment,
        $filter
    )

    $set = $null
    foreach ($clause in $filter.Clauses) {
        $found = getGramCandidates $segment $clause.Grams
        if ($null -eq $set) { $set = $found } else { $set.IntersectWith($found) }
    }
    return , $set
}

function getGramQueryCandidates {
    # 区画 1 つで、絞りの条件（filter。testGramFilterUsable が $true のもの）を満たす文書の番号の集まりを HashSet[int] で返す。
    # C# の部品 core があり、区画を行まで引けるとき（getGramRecordQueryLayout）は、同じ記録（行）が全部の節を満たす文書だけにし、
    # segment.Records に候補の記録の数を入れる（当たりは 1 行に収まるので、結果は文書まで で絞ったときと同じ）。
    # 引けない区画・C# が記録の一覧を読めなかった（決まりに合わない）・C# が例外を出したときは、文書の一覧だけで絞る（segment.Records は $null）。
    # 記録の一覧を読めなかった区画は覚えて、次の検索でも C# に渡さない（区画は書き終えてから名前を付けるので、同じ区画の中身は変わらない）
    param (
        $segment,
        $filter,
        $core = $null
    )

    $segment.Records = $null
    $layout = $(if ($null -ne $core -and !$segment.RecordUnreadable) { getGramRecordQueryLayout $segment.Header })
    if ($null -ne $layout) {
        try {
            $clauses = @($filter.Clauses | ForEach-Object { , [uint32[]]$_.Grams })
            $answer = queryNativeGramSegment $core $segment.Stream $layout $clauses (!$segment.RecordChecked)
            if ($answer.Done) {
                $segment.RecordChecked = $true
                $segment.Records = [long]$answer.RecordCount
                return , ([System.Collections.Generic.HashSet[int]]::new([int[]]$answer.Documents))
            }
            $segment.RecordUnreadable = $true
        } catch {
            # 読めなかった（ファイルの読み取りの失敗など）。この検索は文書の一覧だけで絞る
            $segment.Records = $null
        }
    }
    return , (getGramFilterCandidates $segment $filter)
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

function getFileGramValues {
    # 本文インデックスのファイル 1 つの 2-gram を、重複なし・昇順の uint32[] で返す。
    # 読む前と後でファイルの更新日時・大きさが、数えたとき（ticks・size）と同じときだけ返す（読む間に書き換わったら、
    # 古い日時に新しい中身の 2-gram を付けてしまうため）。読めない・大きすぎるときは $null（索引に載せず、必ず照合する）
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
        $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
        addTextGrams $set (getContentIndexBodyText (readContentIndexText $path))
        $after = [System.IO.FileInfo]::new((toLongPath $path))
        if ($after.Length -ne $size -or $after.LastWriteTimeUtc.Ticks -ne $ticks) {
            return $null
        }
        $values = New-Object 'uint32[]' $set.Count
        $set.CopyTo($values)
        [System.Array]::Sort($values)
        return , $values
    } catch {
        return $null
    }
}

function getGramTasks {
    # 本文インデックスのファイル（items。@{ Size } を含む）を、1 つの作業にまとめる範囲（@{ Start; Count }）に前から区切る
    # （大きさの合計が gramTaskBytes に届くか、数が gramTaskFiles に届いたら区切る）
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
    return , $tasks.ToArray()
}

function newGramTaskArguments {
    # 作業 1 つ（task 番目の範囲）に渡す引数（countGramTask の引数の並び）を作る。
    # native（@{ Core; RunPrefix }）を渡すと、C# の部品で数え、記録の番号の並びを <RunPrefix>.<作業の番号>.tmp に書く
    param (
        [object[]]$items,
        [hashtable]$task,
        $native,
        [int]$number
    )

    $range = $items[$task.Start..($task.Start + $task.Count - 1)]
    $paths = [string[]]@($range | ForEach-Object { $_.Path })
    $ticks = [long[]]@($range | ForEach-Object { $_.Ticks })
    $sizes = [long[]]@($range | ForEach-Object { $_.Size })
    $nativeTask = $null
    if ($null -ne $native) {
        $nativeTask = @{ Core = $native.Core; RunPath = "$($native.RunPrefix).$number.tmp" }
    }
    return @($paths, $ticks, $sizes, $nativeTask)
}

function countGramTask {
    # 作業 1 つ分のファイル（paths・ticks・sizes）の 2-gram を数え、同じ並びの配列を返す（数えられなかったものは $null）。
    # native が $null なら PowerShell の道（getFileGramValues。uint32[]）。native（@{ Core; RunPath }）なら C# の部品の道
    # （scanGramFilesNative。@{ Grams; Counts; Records; RunPath; RunOffset; RunLength }）
    param (
        [string[]]$paths,
        [long[]]$ticks,
        [long[]]$sizes,
        $native
    )

    if ($null -ne $native) {
        return , (scanGramFilesNative $paths $ticks $sizes $native)
    }
    $found = New-Object 'object[]' $paths.Count
    for ($i = 0; $i -lt $paths.Count; $i++) {
        $found[$i] = getFileGramValues $paths[$i] $ticks[$i] $sizes[$i]
    }
    return , $found
}

function scanGramFilesNative {
    # C# の部品で、ファイルの並びの 2-gram と記録の番号の並びを数える（記録まで の区画の材料）。記録の番号の並びは一時ファイル native.RunPath に書く。
    # 読めない・大きすぎる・読む間に書き換わったファイルは $null（getFileGramValues と同じく区画に載せず、必ず照合する）
    param (
        [string[]]$paths,
        [long[]]$ticks,
        [long[]]$sizes,
        [hashtable]$native
    )

    $longPaths = [string[]]@($paths | ForEach-Object { toLongPath $_ })
    $runPath = toLongPath $native.RunPath
    $stream = [System.IO.FileStream]::new($runPath, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read, 1MB)
    try {
        $scan = scanNativeGramFiles $native.Core $longPaths $ticks $sizes ${contentIndexSearchMaxBytes} ([string]${contentIndexMark}) ([string[]]@(${contentIndexPlaceKeys})) ${gramRecordPointInterval} $stream
    } finally {
        $stream.Dispose()
    }
    $found = New-Object 'object[]' $paths.Count
    for ($i = 0; $i -lt $paths.Count; $i++) {
        if ($scan.Done[$i]) {
            $found[$i] = @{
                Grams = $scan.Grams[$i]; Counts = $scan.Counts[$i]; Records = $scan.Records[$i]
                RunPath = $runPath; RunOffset = $scan.RunOffsets[$i]; RunLength = $scan.RunLengths[$i]
                Points = $scan.Points[$i]; Places = $scan.Places[$i]; PlaceTexts = $scan.PlaceTexts[$i]
            }
        }
    }
    return , $found
}

function getFilesGramValues {
    # 本文インデックスのファイル（items。@{ Path; Ticks; Size }）の 2-gram を数える（並列）。items と同じ順の配列を返す
    # （数えられなかったものは $null。値の形は countGramTask）。shouldStop が $true を返したら、始めていない分を数えずに $null を返す。
    # native（@{ Core; RunPrefix }）を渡すと C# の部品で数える。C# が例外を出したら、そのまま投げる（呼ぶ側が PowerShell の道でやり直す）
    param (
        [object[]]$items,
        [int]$workers = 0,
        [scriptblock]$shouldStop = $null,
        $native = $null
    )

    $results = New-Object 'object[]' $items.Count
    if ($items.Count -eq 0) {
        return , $results
    }
    $tasks = getGramTasks $items
    if ($workers -le 0) {
        $workers = [Math]::Min([Environment]::ProcessorCount, ${gramWorkerMax})
    }
    $workers = [Math]::Min($workers, $tasks.Count)
    if ($workers -le 1) {
        for ($k = 0; $k -lt $tasks.Count; $k++) {
            if ($shouldStop -and (& $shouldStop)) {
                break
            }
            $arguments = newGramTaskArguments $items $tasks[$k] $native $k
            putGramTaskResult $results $tasks[$k].Start (countGramTask $arguments[0] $arguments[1] $arguments[2] $arguments[3])
        }
        return , $results
    }

    # 各スレッドには必要な関数・値だけを読み込む。インデックス作成の処理のため、スレッドの優先度を下げる
    $state = newWorkerState @("countGramTask", "getFileGramValues", "addTextGrams", "getContentIndexBodyText", "readContentIndexText", "toLongPath",
        "scanGramFilesNative", "scanNativeGramFiles") @("contentIndexSearchMaxBytes", "contentIndexMark", "contentIndexPlaceKeys", "gramRecordPointInterval")
    $pool = [WorkerPool]::new($workers, $state, $Host, "BelowNormal")
    $pending = New-Object System.Collections.Generic.Queue[hashtable]
    $jobScript = {
        param ($paths, $ticks, $sizes, $native)
        $ErrorActionPreference = "Stop"
        @{ Grams = (countGramTask $paths $ticks $sizes $native) }
    }.ToString()
    try {
        $next = 0
        while ($next -lt $tasks.Count -or $pending.Count -gt 0) {
            while ($pending.Count -lt $workers * 2 -and $next -lt $tasks.Count) {
                if ($shouldStop -and (& $shouldStop)) {
                    $next = $tasks.Count
                    break
                }
                $job = $pool.Submit($jobScript, (newGramTaskArguments $items $tasks[$next] $native $next))
                $pending.Enqueue(@{ Job = $job; Start = $tasks[$next].Start })
                $next++
            }
            if ($pending.Count -eq 0) {
                break
            }
            $entry = $pending.Dequeue()
            $output = $pool.Receive($entry.Job)
            if ($output.Count -gt 0) {
                putGramTaskResult $results $entry.Start $output[0].Grams
            }
        }
    } finally {
        foreach ($entry in $pending) {
            $pool.Cancel($entry.Job)
        }
        $pool.Close()
    }
    return , $results
}

function putGramTaskResult {
    # 作業 1 つの結果（found。作業の範囲の並び）を、全体の結果（results）の start から写す
    param (
        [object[]]$results,
        [int]$start,
        [object[]]$found
    )

    for ($i = 0; $i -lt $found.Count; $i++) {
        $results[$start + $i] = $found[$i]
    }
}

function writeNativeGramSegment {
    # C# の部品で、記録まで の区画のファイルを書く（文書の表・辞書・文書の一覧・記録の一覧・記録の表・場所の表は C#、見出しと末尾の印はここ）。
    # 一時ファイルに書き終えてから名前を付けるため、途中で止まっても区画としては見えない。
    #   files: 名前（RelPath。大文字と小文字を区別せず昇順）の順の @{ RelPath; Ticks; Size }
    #   scans: files と同じ順の、scanGramFilesNative の結果（@{ Grams; Counts; Records; RunPath; RunOffset; RunLength; Points; Places; PlaceTexts }）
    # 文書の表・辞書・文書の一覧は、同じファイルから writeGramSegment が作るものと同じ（記録の数だけが違う）。@{ Length; Postings } を返す
    param (
        [string]$path,
        [object[]]$files,
        [object[]]$scans,
        $core
    )

    $count = $files.Count
    $fields = @{
        Ticks = (New-Object 'long[]' $count); Sizes = (New-Object 'long[]' $count); Records = (New-Object 'int[]' $count)
        Grams = (New-Object 'uint32[][]' $count); Counts = (New-Object 'int[][]' $count)
        RunPaths = (New-Object 'string[]' $count); RunOffsets = (New-Object 'long[]' $count); RunLengths = (New-Object 'long[]' $count)
        Names = [System.Text.Encoding]::UTF8.GetBytes(([string[]]@($files | ForEach-Object { [string]$_.RelPath }) -join "`n"))
        Permille = ${gramFrequentPermille}; Interval = ${gramRecordPointInterval}
        Points = (New-Object 'int[][]' $count); Places = (New-Object 'int[][]' $count); PlaceTexts = (New-Object 'byte[][]' $count)
    }
    for ($i = 0; $i -lt $count; $i++) {
        $fields.Ticks[$i] = [long]$files[$i].Ticks
        $fields.Sizes[$i] = [long]$files[$i].Size
        $fields.Records[$i] = $scans[$i].Records
        $fields.Grams[$i] = $scans[$i].Grams
        $fields.Counts[$i] = $scans[$i].Counts
        $fields.RunPaths[$i] = $scans[$i].RunPath
        $fields.RunOffsets[$i] = $scans[$i].RunOffset
        $fields.RunLengths[$i] = $scans[$i].RunLength
        $fields.Points[$i] = [int[]]$scans[$i].Points
        $fields.Places[$i] = [int[]]$scans[$i].Places
        $fields.PlaceTexts[$i] = [byte[]]$scans[$i].PlaceTexts
    }
    # 見出しの長さは、部分の数と名前だけで決まる（数と長さは C# が書いた後に分かる）
    $headerBytes = (newGramSegmentLayout 0 0 0 0 ${gramGranularityRecord} (getGramRecordParts 0 0 0)).HeaderBytes
    $longPath = toLongPath $path
    $tmp = "$longPath.tmp"
    $stream = [System.IO.FileStream]::new($tmp, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::None, 1MB)
    try {
        $stream.Write((New-Object 'byte[]' $headerBytes), 0, $headerBytes)
        $written = writeNativeGramParts $core $stream $fields
        $layout = newGramSegmentLayout $count $fields.Names.Length $written.GramCount $written.PostingCount ${gramGranularityRecord} (getGramRecordParts $written.RecordListLength $written.RecordTableLength $written.PlaceTableLength)
        $lengths = @($written.DocumentsLength, $written.DictionaryLength, $written.DocumentListLength, $written.RecordListLength, $written.RecordTableLength, $written.PlaceTableLength)
        if (!(testGramPartsWritten $layout $lengths $stream.Position)) {
            throw "C# の部品が書いた gram 索引の区画の長さが、見出しと合いません"
        }
        $header = convertToGramSegmentHeader $layout
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        $stream.Write($header, 0, $header.Length)
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::End)
        $stream.Write([System.BitConverter]::GetBytes([int]${gramSegmentFooter}), 0, 4)
    } finally {
        $stream.Dispose()
    }
    [System.IO.File]::Move($tmp, $longPath)
    return @{ Length = $layout.Length; Postings = [long]$written.PostingCount }
}

function openGramSegmentsOf {
    # 目録（toc）の区画を新しい順に開く。ひとつでも開けない・壊れているときは、目録ごと捨てて区画を消す
    # （開けない区画の行を、ほかの区画の行が隠さないため。次に作るときに全部を作り直す）。
    # @{ Segments（開いた区画の List。呼ぶ側が closeGramSegments で閉じる）; Toc（捨てたら $null）; DiscardedNext（捨てた目録の次の番号） } を返す
    param (
        [string]$dir,
        $toc
    )

    $segments = New-Object System.Collections.Generic.List[object]
    $discardedNext = $null
    if ($toc) {
        for ($i = $toc.Segments.Count - 1; $i -ge 0; $i--) {
            $segment = openGramSegment "$dir\$($toc.Segments[$i].Name)" $toc.Segments[$i].Length
            if ($null -eq $segment) {
                closeGramSegments $segments.ToArray()
                $segments.Clear()
                $discardedNext = $toc.Next
                $toc = $null
                removeGramFilesNotInToc $dir $null
                break
            }
            $segment.Name = $toc.Segments[$i].Name
            $segments.Add($segment)
        }
    }
    return @{ Segments = $segments; Toc = $toc; DiscardedNext = $discardedNext }
}

function getGramUpdatePlan {
    # 今の区画（segments。新しい順）と本文インデックスのファイル（items）から、何を数えるかを決める。
    # まとめ直すのは、名前が昇順でない区画がある（並び替えの不具合のころに作られたもの）・作る細かさにそろっていない
    # （C# の部品を後から入れた。testGramGranularityRebuild）・区画が多すぎる（testGramMergeNeeded）とき。
    # まとめた後の数の基準は、生きている組の数（古い区画に残った重複と消えたファイルの分を、「今のファイルの数 / 全区画のファイルの数」の割合で除く）。
    # @{ Merge; Todo（数えるファイル。名前の昇順）; Existing（今の目録の区画の名前） } を返す
    param (
        [object[]]$items,
        [object[]]$segments,
        $toc,
        [string]$granularity
    )

    $postings = 0L
    $listedFiles = 0L
    $unsorted = $false
    $kinds = New-Object System.Collections.Generic.List[string]
    foreach ($segment in $segments) {
        $postings += $segment.Header.PostingCount
        $listedFiles += $segment.Header.FileCount
        $kinds.Add([string]$segment.Header.Granularity)
        if (!(testGramNamesSorted $segment.Names)) { $unsorted = $true }
    }
    if ($listedFiles -gt $items.Count) {
        $postings = [long][Math]::Floor([double]$postings * $items.Count / $listedFiles)
    }
    $existing = if ($toc) { @($toc.Segments | ForEach-Object { $_.Name }) } else { @() }
    $merge = [bool]($toc -and ($unsorted -or (testGramGranularityRebuild $granularity $kinds.ToArray()) -or (testGramMergeNeeded ($segments.Count + 1) $postings)))
    # 作り直すときは、まとめた区画が新しい版になるよう、今の区画は使わない
    $todo = if ($merge) { $items } else { getGramFilesToAdd $items $segments }
    $todo = @($todo)
    if ($todo.Count -gt 0) {
        $todo = sortGramItemsByName $todo
    }
    return @{ Merge = $merge; Todo = $todo; Existing = $existing }
}

function writeGramSegmentsOf {
    # ファイル（todo。名前の昇順）の 2-gram を数え、組の数で区切って区画を書く（番号は next から）。
    # 数えられたファイルだけを区画に載せる（載せなかったものは必ず照合される）。native（@{ Core; RunPrefix }）なら C# の部品で 記録まで の区画を書く。
    # shouldStop が $true を返したら、区画を書かずに @{ Stopped = $true } を返す。@{ Stopped; Segments（@{ Name; Length } の List）; Next; Files } を返す
    param (
        [string]$dir,
        [object[]]$todo,
        [int]$next,
        [int]$workers,
        [scriptblock]$shouldStop,
        $native
    )

    $values = getFilesGramValues $todo $workers $shouldStop $native
    if ($shouldStop -and (& $shouldStop)) {
        return @{ Stopped = $true }
    }
    $listed = New-Object System.Collections.Generic.List[object]
    $arrays = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $todo.Count; $i++) {
        if ($null -ne $values[$i]) {
            $listed.Add($todo[$i])
            $arrays.Add($values[$i])
        }
    }
    $values = $null
    $segments = New-Object System.Collections.Generic.List[hashtable]
    if ($listed.Count -gt 0) {
        $counts = New-Object 'int[]' $arrays.Count
        for ($i = 0; $i -lt $arrays.Count; $i++) {
            $counts[$i] = if ($null -ne $native) { $arrays[$i].Grams.Length } else { $arrays[$i].Length }
        }
        foreach ($batch in (splitGramBatches $counts)) {
            $name = getGramSegmentName $next
            $next++
            $files = $listed.GetRange($batch.Start, $batch.Count).ToArray()
            $part = $arrays.GetRange($batch.Start, $batch.Count).ToArray()
            $written = if ($null -ne $native) { writeNativeGramSegment "$dir\$name" $files $part $native.Core } else { writeGramSegment "$dir\$name" $files $part }
            $segments.Add(@{ Name = $name; Length = $written.Length })
        }
    }
    return @{ Stopped = $false; Segments = $segments; Next = $next; Files = $listed.Count }
}

function newGramSegmentsOf {
    # ファイル（todo）から新しい区画を書く（writeGramSegmentsOf）。C# の部品（core）があれば 記録まで の区画を書き、
    # C# の部品が例外を出したら、書きかけの区画と一時ファイルを消して（今の目録 toc に載っていないものを消す）、PowerShell の道で 文書まで の区画を書き直す
    # （そのときは、戻り値の NativeFailed に C# の例外の文面を入れる）。
    # 記録の番号の並びの一時ファイル（gram-run.<作業の番号>.tmp）は、書き終えたら消す
    param (
        [string]$dir,
        [object[]]$todo,
        [int]$next,
        [int]$workers,
        [scriptblock]$shouldStop,
        $core,
        $toc
    )

    $failed = $null
    if ($null -ne $core) {
        try {
            return (writeGramSegmentsOf $dir $todo $next $workers $shouldStop @{ Core = $core; RunPrefix = "$dir\${gramRunFilePrefix}" })
        } catch {
            $failed = $_.Exception.Message
            removeGramFilesNotInToc $dir $toc
        } finally {
            removeGramRunFiles $dir
        }
    }
    $built = writeGramSegmentsOf $dir $todo $next $workers $shouldStop $null
    $built.NativeFailed = $failed
    return $built
}

function readGramNativeFailedMark {
    # C# の部品で作るのに失敗した印（索引の置き場 dir の native_failed.txt。中身は失敗したときの DLL の版の印）を読む。無い・読めなければ空
    param (
        [string]$dir
    )

    $path = toLongPath "$($dir.TrimEnd('\'))\${gramNativeFailedFileName}"
    try {
        if (![System.IO.File]::Exists($path)) {
            return ""
        }
        return [System.IO.File]::ReadAllText($path).Trim()
    } catch {
        return ""
    }
}

function writeGramNativeFailedMark {
    # C# の部品で作るのに失敗した印を書く（mark: 今の DLL の版の印）。mark が $null なら印を消す（C# の部品で全部を作り直せた）。
    # 書けない・消せなくてもエラーにしない（次の回に作り直しを試すだけ）
    param (
        [string]$dir,
        $mark
    )

    $path = toLongPath "$($dir.TrimEnd('\'))\${gramNativeFailedFileName}"
    try {
        if ($null -eq $mark) {
            if ([System.IO.File]::Exists($path)) {
                [System.IO.File]::Delete($path)
            }
        } else {
            [System.IO.File]::WriteAllText($path, [string]$mark, (New-Object System.Text.UTF8Encoding($false)))
        }
    } catch {
        Write-Verbose "gram 索引の、C# の部品で作るのに失敗した印を書けませんでした: $path"
    }
}

function removeGramRunFiles {
    # 記録の番号の並びの一時ファイル（gram-run.*.tmp）を消す。消せなくてもエラーにしない（次の回の始めに *.tmp として消える）
    param (
        [string]$dir
    )

    $longDir = toLongPath $dir
    if (![System.IO.Directory]::Exists($longDir)) {
        return
    }
    foreach ($file in [System.IO.Directory]::GetFiles($longDir, "${gramRunFilePrefix}.*.tmp")) {
        try {
            [System.IO.File]::Delete($file)
        } catch {
            Write-Verbose "記録の番号の並びの一時ファイルを消せませんでした（次の回の始めに消します）: $file"
        }
    }
}

function updateGramIndexOf {
    # インデックス 1 つ（name）の gram 索引を、本文インデックスのファイルの今の状態に合わせる。
    # 区画に載っていないファイル（新しい・更新日時か大きさが変わった）の 2-gram を数え、区画として足す。
    # 区画が多くなったとき・作る細かさにそろっていないとき（getGramUpdatePlan）は、すべてのファイルを数え直して作り直す。
    # C# の部品が使えるときは 記録まで の区画、使えないときは 文書まで の区画を作る（getGramBuildGranularity）。
    # C# の部品で作るのに失敗したら、印（今の DLL の版の印）を残し、同じ DLL の間は細かさをそろえるための作り直しをしない（testGramNativeRetry）。
    # C# の部品で全部を作り直せたら、印を消す。
    # 目録に載っていない区画は始めに消す。shouldStop が $true を返したら、目録を書かずに止める（書いた区画は次の回に消える）。
    # @{ Added（足した区画の数）; Files（数えたファイルの数）; Merged（作り直したか）; Stopped; NativeFailed（C# の部品の例外の文面。無ければ $null） } を返す
    param (
        [string]$indexRoot,
        [string]$gramRoot,
        [string]$name,
        [scriptblock]$shouldStop = $null,
        [int]$workers = 0
    )

    $result = @{ Added = 0; Files = 0; Merged = $false; Stopped = $false; NativeFailed = $null }
    $dir = "$($gramRoot.TrimEnd('\'))\$name"
    $items = [object[]](findContentIndexFiles $indexRoot $name $true)
    if ($items.Count -eq 0) {
        [void](removeDirectoryUnder $dir $gramRoot)
        return $result
    }
    $toc = readGramToc $dir
    removeGramFilesNotInToc $dir $toc
    $opened = openGramSegmentsOf $dir $toc
    $toc = $opened.Toc
    try {
        $core = getNativeCore
        $mark = if ($null -ne $core) { [string]$core.Mark } else { "" }
        $retry = ($null -ne $core) -and (testGramNativeRetry (readGramNativeFailedMark $dir) $mark)
        $plan = getGramUpdatePlan $items $opened.Segments.ToArray() $toc (getGramBuildGranularity $retry)
        if ($plan.Todo.Count -eq 0) {
            return $result
        }
        if (!(newDirectoryUnder $dir $gramRoot)) {
            throw "gram 索引の置き場の外か、途中にリンクがあるため、作れません: $dir"
        }
        $next = if ($toc) { $toc.Next } elseif ($opened.DiscardedNext) { $opened.DiscardedNext } else { 1 }
        $built = newGramSegmentsOf $dir $plan.Todo $next $workers $shouldStop $core $toc
        if ($built.Stopped) {
            $result.Stopped = $true
            return $result
        }
        writeGramToc $dir (newGramTocAfter $toc $plan.Merge $plan.Existing $built.Segments.ToArray() $built.Next)
        if ($built.NativeFailed) {
            writeGramNativeFailedMark $dir $mark
        } elseif ($null -ne $core -and ($plan.Merge -or $null -eq $toc)) {
            writeGramNativeFailedMark $dir $null
        }
        $result.Added = $built.Segments.Count
        $result.Files = $built.Files
        $result.Merged = $plan.Merge
        $result.NativeFailed = $built.NativeFailed
    } finally {
        closeGramSegments $opened.Segments.ToArray()
    }
    return $result
}

function testGramIndexWanted {
    # 画面を開いたときの裏の仕事（updateGramIndexes の missingOnly）で、インデックス 1 つ（索引の置き場 dir）を作るか。
    # 目録が無い・読めない（前の版の形を含む）とき、または C# の部品を後から入れて、記録まで に作り直すとき（区画の見出しだけを読む）。
    # 今の DLL（版の印 mark）で作るのに失敗した印があるインデックスは、細かさのためには作り直さない（testGramNativeRetry）
    param (
        [string]$dir,
        [string]$granularity,
        [string]$mark = ""
    )

    $toc = readGramToc $dir
    if ($null -eq $toc) {
        return $true
    }
    if ($granularity -cne ${gramGranularityRecord} -or !(testGramNativeRetry (readGramNativeFailedMark $dir) $mark)) {
        return $false
    }
    $kinds = New-Object System.Collections.Generic.List[string]
    foreach ($entry in $toc.Segments) {
        $segment = openGramSegment "$dir\$($entry.Name)" $entry.Length
        if ($null -eq $segment) {
            return $true
        }
        $kinds.Add([string]$segment.Header.Granularity)
        closeGramSegments @($segment)
    }
    return (testGramGranularityRebuild $granularity $kinds.ToArray())
}

function updateGramIndexes {
    # インデックスのフォルダ（indexRoot）の直下にあるインデックスすべての gram 索引を合わせ、無くなったインデックスの索引を消す。
    # インデックス 1 つの失敗は、そのインデックスを飛ばして続ける（索引が古いだけで検索は安全側に倒れる）。
    # @{ Added; Files; Failed（落ちたインデックスの @{ Name; Reason }）; NativeFailed（C# の部品で作れず PowerShell の道で作ったインデックスの @{ Name; Reason }） } を返す。shouldStop が $true を返したら止める。
    #   missingOnly: 目録が無い・読めない（前の版の形を含む）インデックスだけを作る（画面を開いたときの裏の仕事。目録を読むだけで済むので軽い）
    #   pauseMilliseconds: ファイルを数えたインデックスの後に休む時間（画面と同じプロセスで動く裏の仕事が、画面と CPU・ディスク・GC を取り合い続けないため）
    param (
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir,
        [scriptblock]$shouldStop = $null,
        [int]$workers = 0,
        [bool]$missingOnly = $false,
        [int]$pauseMilliseconds = 0
    )

    $summary = @{ Added = 0; Files = 0; Failed = (New-Object System.Collections.Generic.List[hashtable]); NativeFailed = (New-Object System.Collections.Generic.List[hashtable]) }
    $longIndex = toLongPath $indexRoot.TrimEnd("\")
    $names = @()
    if ([System.IO.Directory]::Exists($longIndex)) {
        $names = getGramIndexNames ([string[]]@([System.IO.Directory]::GetDirectories($longIndex) | ForEach-Object { [System.IO.Path]::GetFileName($_) }))
    }
    $core = getNativeCore
    $granularity = getGramBuildGranularity ($null -ne $core)
    $mark = if ($null -ne $core) { [string]$core.Mark } else { "" }
    $known = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in $names) {
        [void]$known.Add($name)
        if ($shouldStop -and (& $shouldStop)) {
            return $summary
        }
        if ($missingOnly -and !(testGramIndexWanted "$($gramRoot.TrimEnd('\'))\$name" $granularity $mark)) {
            continue
        }
        try {
            $one = updateGramIndexOf $indexRoot $gramRoot $name $shouldStop $workers
            $summary.Added += $one.Added
            $summary.Files += $one.Files
            if ($one.NativeFailed) {
                $summary.NativeFailed.Add(@{ Name = $name; Reason = [string]$one.NativeFailed })
            }
            if ($pauseMilliseconds -gt 0 -and $one.Files -gt 0) {
                Start-Sleep -Milliseconds $pauseMilliseconds
            }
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
