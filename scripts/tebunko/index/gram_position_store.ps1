# gram 索引の区画の、組の表（節 5）と位置の並び（節 6）の読み書き（状態層）。形は gram_index.ps1 の getGramTableSectionLayout・getGramPositionsSectionLayout。
# 位置の並びは、ファイルごとの塊（blob）にする。キー (2-gram の値 << 32) | 位置 を uint64 の昇順に並べ、gramPositionBlockEntries 件ごとのブロックに分けて Deflate で圧縮する。
# 塊: 件数（int32。-1 は位置を持たない）・ブロック数（int32）・ブロックの先頭の値（uint64 × ブロック数）・ブロックの圧縮データの始まり（int32 × (ブロック数 + 1)）・圧縮データ。
# 読む側は、先頭の値の表を二分探索して、当たるブロックだけを展開する。

function compressGramPositionBlock {
    # uint64 の配列の start から count 個を Deflate で圧縮したバイト列を返す
    param (
        [uint64[]]$keys,
        [int]$start,
        [int]$count
    )

    $raw = New-Object 'byte[]' ($count * 8)
    [System.Buffer]::BlockCopy($keys, $start * 8, $raw, 0, $count * 8)
    $memory = New-Object System.IO.MemoryStream
    $deflate = New-Object System.IO.Compression.DeflateStream($memory, [System.IO.Compression.CompressionMode]::Compress, $true)
    try {
        $deflate.Write($raw, 0, $raw.Length)
    } finally {
        $deflate.Dispose()
    }
    $bytes = $memory.ToArray()
    $memory.Dispose()
    return , $bytes
}

function newGramPositionBlobNone {
    # 位置を持たないファイルの塊（件数 -1・ブロック数 0。8 バイトだけ）
    return , ([System.BitConverter]::GetBytes([int]-1) + [System.BitConverter]::GetBytes([int]0))
}

function newGramPositionBlob {
    # 昇順の uint64 のキーから、ファイルの塊を作る
    param (
        [uint64[]]$keys
    )

    $total = $keys.Length
    $per = ${gramPositionBlockEntries}
    $blockCount = [int][Math]::Ceiling($total / [double]$per)
    $first = New-Object 'uint64[]' $blockCount
    $offsets = New-Object 'int[]' ($blockCount + 1)
    $parts = New-Object 'System.Collections.Generic.List[byte[]]'
    $dataBytes = 0
    for ($b = 0; $b -lt $blockCount; $b++) {
        $take = [Math]::Min($per, $total - $b * $per)
        $first[$b] = $keys[$b * $per]
        $compressed = compressGramPositionBlock $keys ($b * $per) $take
        $parts.Add($compressed)
        $dataBytes += $compressed.Length
        $offsets[$b + 1] = $dataBytes
    }
    $head = 8 + 8 * $blockCount + 4 * ($blockCount + 1)
    $blob = New-Object 'byte[]' ($head + $dataBytes)
    [System.Buffer]::BlockCopy([int[]]@($total, $blockCount), 0, $blob, 0, 8)
    [System.Buffer]::BlockCopy($first, 0, $blob, 8, 8 * $blockCount)
    [System.Buffer]::BlockCopy($offsets, 0, $blob, 8 + 8 * $blockCount, 4 * ($blockCount + 1))
    for ($b = 0; $b -lt $blockCount; $b++) {
        [System.Buffer]::BlockCopy($parts[$b], 0, $blob, $head + $offsets[$b], $parts[$b].Length)
    }
    return , $blob
}

function readGramPositionFile {
    # 塊の表の部分（先頭の値・圧縮データの始まり）を読む。位置を持たない（件数 -1）・壊れている・読めないときは $null
    #   戻り値: @{ Entries; Pos; First（uint64[]）; Offsets（int[]）; DataPos; Expanded（展開したブロックの数）}
    param (
        $stream,
        [long]$pos
    )

    try {
        $head = readGramBytes $stream $pos 8
        $entries = [System.BitConverter]::ToInt32($head, 0)
        $blockCount = [System.BitConverter]::ToInt32($head, 4)
        $per = ${gramPositionBlockEntries}
        if ($entries -lt 0 -or $blockCount -ne [int][Math]::Ceiling($entries / [double]$per)) {
            return $null
        }
        $tableBytes = 8 * [long]$blockCount + 4 * ([long]$blockCount + 1)
        if ($pos + 8 + $tableBytes -gt $stream.Length) {
            return $null
        }
        $table = readGramBytes $stream ($pos + 8) ([int]$tableBytes)
        $first = New-Object 'uint64[]' $blockCount
        $offsets = New-Object 'int[]' ($blockCount + 1)
        [System.Buffer]::BlockCopy($table, 0, $first, 0, 8 * $blockCount)
        [System.Buffer]::BlockCopy($table, 8 * $blockCount, $offsets, 0, 4 * ($blockCount + 1))
        $dataPos = $pos + 8 + $tableBytes
        if ($offsets[0] -ne 0 -or $dataPos + $offsets[$blockCount] -gt $stream.Length) {
            return $null
        }
        for ($b = 0; $b -lt $blockCount; $b++) {
            if ($offsets[$b + 1] -le $offsets[$b]) {
                return $null
            }
        }
        return @{ Entries = $entries; Pos = $pos; First = $first; Offsets = $offsets; DataPos = $dataPos; Expanded = 0 }
    } catch {
        return $null
    }
}

function readGramPositionBlock {
    # 1 つのブロックだけを展開して、uint64 の配列（昇順）を返す。壊れていれば例外
    param (
        $stream,
        $file,
        [int]$block
    )

    $per = ${gramPositionBlockEntries}
    $count = [Math]::Min($per, $file.Entries - $block * $per)
    $start = $file.Offsets[$block]
    $compressed = readGramBytes $stream ($file.DataPos + $start) ($file.Offsets[$block + 1] - $start)
    $memory = New-Object System.IO.MemoryStream(, $compressed)
    $deflate = New-Object System.IO.Compression.DeflateStream($memory, [System.IO.Compression.CompressionMode]::Decompress)
    $raw = New-Object 'byte[]' ($count * 8)
    try {
        $done = 0
        while ($done -lt $raw.Length) {
            $read = $deflate.Read($raw, $done, $raw.Length - $done)
            if ($read -le 0) {
                throw "位置のブロックが途中で終わっています"
            }
            $done += $read
        }
    } finally {
        $deflate.Dispose()
        $memory.Dispose()
    }
    $keys = New-Object 'uint64[]' $count
    [System.Buffer]::BlockCopy($raw, 0, $keys, 0, $raw.Length)
    $file.Expanded = [int]$file.Expanded + 1
    return , $keys
}

function getGramPositionList {
    # 2-gram の値 gram の位置の昇順の配列を返す（無ければ空）。先頭の値の表を二分探索して、当たるブロックだけを展開する。
    # ブロックごとに stopSignal.Stop を見て、立っていたらそこまでで返す
    param (
        $stream,
        $file,
        [uint32]$gram,
        $stopSignal = $null
    )

    $low = [uint64]$gram -shl 32
    $high = $low -bor [uint64]4294967295
    $found = [Array]::BinarySearch($file.First, $low)
    $block = if ($found -ge 0) { $found } else { [Math]::Max(0, (-bnot $found) - 1) }
    $result = New-Object 'System.Collections.Generic.List[int]'
    $startBlock = $block
    $blockCount = $file.First.Length
    while ($block -lt $blockCount -and ($block -eq $startBlock -or $file.First[$block] -le $high)) {
        if ($null -ne $stopSignal -and $stopSignal.Stop) {
            break
        }
        $keys = readGramPositionBlock $stream $file $block
        $from = [Array]::BinarySearch($keys, $low)
        if ($from -lt 0) {
            $from = -bnot $from
        }
        $to = [Array]::BinarySearch($keys, $high)
        $to = if ($to -ge 0) { $to + 1 } else { -bnot $to }
        if ($to -gt $from) {
            $ints = New-Object 'int[]' (2 * ($to - $from))
            [System.Buffer]::BlockCopy($keys, 8 * $from, $ints, 0, 8 * ($to - $from))
            for ($i = 0; $i -lt $ints.Length; $i += 2) {
                $result.Add($ints[$i])
            }
        }
        $block++
    }
    return , $result.ToArray()
}

function testGramPositionKey {
    # キー (gram << 32) | position が塊にあるか。cache（@{}）にはブロックの番号 → 展開した配列を入れ、同じブロックを繰り返し展開しない
    param (
        $stream,
        $file,
        [uint32]$gram,
        [int]$position,
        $cache = $null
    )

    $key = ([uint64]$gram -shl 32) -bor [uint64]$position
    $found = [Array]::BinarySearch($file.First, $key)
    if ($found -ge 0) {
        return $true
    }
    $block = (-bnot $found) - 1
    if ($block -lt 0) {
        return $false
    }
    if ($null -ne $cache -and $cache.ContainsKey($block)) {
        $keys = $cache[$block]
    } else {
        $keys = readGramPositionBlock $stream $file $block
        if ($null -ne $cache) {
            $cache[$block] = $keys
        }
    }
    return ([Array]::BinarySearch($keys, $key) -ge 0)
}

function readGramPositionDir {
    # 節 6 の、ファイルごとの塊の始まりの表を読み、絶対位置の long[]（長さ fileCount + 1。最後は塊の終わり）を返す。壊れていれば $null
    param (
        $stream,
        $section,
        [int]$fileCount
    )

    try {
        $layout = getGramPositionsSectionLayout $section.Pos $fileCount
        if ($section.Length -lt $layout.DataPos - $section.Pos) {
            return $null
        }
        $head = readGramBytes $stream $section.Pos 8
        if ([System.BitConverter]::ToInt32($head, 0) -ne $fileCount -or [System.BitConverter]::ToInt32($head, 4) -ne ${gramPositionBlockEntries}) {
            return $null
        }
        $offsets = readGramArray $stream $layout.DirPos ($fileCount + 1) 'long' 8
        $dataLength = $section.Pos + $section.Length - $layout.DataPos
        $result = New-Object 'long[]' ($fileCount + 1)
        for ($i = 0; $i -le $fileCount; $i++) {
            $isBad = ($i -eq 0 -and $offsets[0] -ne 0) -or ($i -gt 0 -and $offsets[$i] -lt $offsets[$i - 1]) -or $offsets[$i] -gt $dataLength
            if ($isBad) {
                return $null
            }
            $result[$i] = $layout.DataPos + $offsets[$i]
        }
        return , $result
    } catch {
        return $null
    }
}

function findGramTableEntry {
    # 節 5（組の表）から 2-gram の値 gram を二分探索し、@{ Count; HasPos } を返す（無ければ $null）。表は丸ごと読まず、位置を指して 4 バイトずつ読む
    param (
        $stream,
        $section,
        [uint32]$gram
    )

    try {
        $gramCount = [System.BitConverter]::ToInt32((readGramBytes $stream $section.Pos 4), 0)
        $layout = getGramTableSectionLayout $section.Pos $gramCount
        if ($gramCount -lt 0 -or $layout.Length -gt $section.Length) {
            return $null
        }
        $low = 0
        $high = $gramCount - 1
        while ($low -le $high) {
            $middle = $low + (($high - $low) -shr 1)
            $value = [System.BitConverter]::ToUInt32((readGramBytes $stream ($layout.GramsPos + 4L * $middle) 4), 0)
            if ($value -eq $gram) {
                $count = [System.BitConverter]::ToInt32((readGramBytes $stream ($layout.CountsPos + 4L * $middle) 4), 0)
                $flag = (readGramBytes $stream ($layout.FlagsPos + $middle) 1)[0]
                return @{ Count = $count; HasPos = ($flag -eq 1) }
            }
            if ($value -lt $gram) {
                $low = $middle + 1
            } else {
                $high = $middle - 1
            }
        }
        return $null
    } catch {
        return $null
    }
}

function writeGramTableSection {
    # 節 5 の中身を stream の今の位置から書く。grams は昇順・重複なし。counts は出現数・flags は位置を持つか（1 = 持つ）
    param (
        $stream,
        [uint32[]]$grams,
        [int[]]$counts,
        [byte[]]$flags
    )

    $count = $grams.Length
    $stream.Write([System.BitConverter]::GetBytes([int]$count), 0, 4)
    $stream.Write([System.BitConverter]::GetBytes([int]0), 0, 4)
    writeGramArray $stream $grams 4 0 $count
    writeGramArray $stream $counts 4 0 $count
    writeGramArray $stream $flags 1 0 $count
}

function beginGramPositionsSection {
    # 節 6 を stream の今の位置から書き始める。ファイル数とブロックの件数・場所の表の空きを書き、状態（hashtable）を返す
    param (
        $stream,
        [int]$fileCount
    )

    $start = $stream.Position
    $layout = getGramPositionsSectionLayout $start $fileCount
    $stream.Write([System.BitConverter]::GetBytes([int]$fileCount), 0, 4)
    $stream.Write([System.BitConverter]::GetBytes([int]${gramPositionBlockEntries}), 0, 4)
    $empty = New-Object 'long[]' ($fileCount + 1)
    writeGramArray $stream $empty 8 0 ($fileCount + 1)
    return @{ Stream = $stream; Start = $start; FileCount = $fileCount; DirPos = $layout.DirPos; DataPos = $layout.DataPos; Offsets = (New-Object 'long[]' ($fileCount + 1)); Index = 0; Written = [long]0 }
}

function addGramPositionBlob {
    # ファイルの塊を続けて書く（ファイルの順に 1 回ずつ）
    param (
        $state,
        [byte[]]$blob
    )

    if ($state.Index -ge $state.FileCount) {
        throw "位置の塊がファイルの数より多く渡されました"
    }
    $state.Offsets[$state.Index] = $state.Written
    $state.Stream.Write($blob, 0, $blob.Length)
    $state.Written += $blob.Length
    $state.Index++
}

function endGramPositionsSection {
    # 場所の表を書き戻して、stream の位置を節の終わりに戻し、節の長さ（バイト数）を返す
    param (
        $state
    )

    if ($state.Index -ne $state.FileCount) {
        throw "位置の塊の数がファイルの数と合いません"
    }
    $state.Offsets[$state.FileCount] = $state.Written
    $end = $state.DataPos + $state.Written
    [void]$state.Stream.Seek($state.DirPos, [System.IO.SeekOrigin]::Begin)
    writeGramArray $state.Stream $state.Offsets 8 0 ($state.FileCount + 1)
    [void]$state.Stream.Seek($end, [System.IO.SeekOrigin]::Begin)
    return ($end - $state.Start)
}
