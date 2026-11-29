# gram 索引の位置の並び（区画の節 6）から、語の当たりの候補の行を出す（状態層）。
# 照合は今までどおり searchContentIndexFiles が行う: 候補の行だけを集めた小さな本文（行ごとに 1 つの場所を持たせたもの）を作って渡すので、
# 一致の決まり（大文字と小文字・メタ情報の行・図形とコメントのセル番地・1 行に複数の一致・行番号）は全文の経路と同じ関数が決める。
# 位置の並びは偶数位置の組だけを持つので、語が本文の位置 p に一致すると、語の k 文字目からの組は位置 p + k にあり、
# p が偶数なら k が偶数の組が、p が奇数なら k が奇数の組が、索引に入っている（組の決め方は gram_index.ps1 の selectGramAxes）。
# 使えないとき（位置を持たないファイル・区画が消えた・読めない・ファイルが変わった）は $null を返し、呼び出し側が全文の経路で読む。

function getGramCandidatePositions {
    # 区画の位置の並び（file。readGramPositionFile の結果）から、語の当たりの位置 p（語の始まり）を昇順・重複なしで返す（int[]）。
    # 軸の組の位置 q ごとに p = q - k を求め、同じ偶奇のほかの組が位置 p + k にあるかを確かめる。
    # 軸の並びの 1 万件ごとに stopSignal を見て、立っていたら $null を返す
    param (
        $stream,
        $file,
        $plan,
        $stopSignal = $null
    )

    $found = New-Object System.Collections.Generic.List[int]
    $cache = @{}
    foreach ($class in $plan.Classes) {
        $axis = $class.Axis
        $list = getGramPositionList $stream $file ([uint32]$axis.Gram) $stopSignal
        if ($null -ne $stopSignal -and $stopSignal.Stop) {
            return $null
        }
        for ($i = 0; $i -lt $list.Length; $i++) {
            if (($i % 10000) -eq 9999 -and $null -ne $stopSignal -and $stopSignal.Stop) {
                return $null
            }
            $p = $list[$i] - $axis.K
            if ($p -lt 0) {
                continue
            }
            $match = $true
            foreach ($other in $class.Others) {
                if (!(testGramPositionKey $stream $file ([uint32]$other.Gram) ($p + $other.K) $cache)) {
                    $match = $false
                    break
                }
            }
            if ($match) {
                $found.Add($p)
            }
        }
    }
    $positions = $found.ToArray()
    [System.Array]::Sort($positions)
    return , $positions
}

function readGramFileChars {
    # 本文インデックスのファイル（UTF-16LE・BOM 付き）の、文字の位置 start から count 文字を読む（stream は共有モードで開いたもの）
    param (
        $stream,
        [int]$start,
        [int]$count
    )

    if ($count -le 0) {
        return ""
    }
    return [System.Text.Encoding]::Unicode.GetString((readGramBytes $stream (2L + 2L * $start) (2 * $count)))
}

function getGramFileSlices {
    # 区画の場所の一覧・ブロック表（GramPlaces = @{ Table; Blocks; File }）から、ファイル 1 つの分を取り出す。
    # @{ Places（getGramFilePlaces の形の一覧）; PlaceArrays（Count・Start・End・FirstLine）; BlockArrays（Count・Place・Char・Line）}
    param (
        $source
    )

    $table = $source.Table
    $file = $source.File
    $from = $table.FileStarts[$file]
    $count = $table.FileStarts[$file + 1] - $from
    $blocks = $source.Blocks
    $blockFrom = $blocks.FileStarts[$file]
    $blockCount = $blocks.FileStarts[$file + 1] - $blockFrom
    return @{
        Places = (getGramFilePlaces $table $file)
        PlaceArrays = @{ Count = $count; Start = (getGramIntSlice $table.Start $from $count); End = (getGramIntSlice $table.End $from $count); FirstLine = (getGramIntSlice $table.FirstLine $from $count) }
        BlockArrays = @{ Count = $blockCount; Place = (getGramIntSlice $blocks.Place $blockFrom $blockCount); Char = (getGramIntSlice $blocks.Char $blockFrom $blockCount); Line = (getGramIntSlice $blocks.Line $blockFrom $blockCount) }
    }
}

function buildGramCandidateText {
    # 候補の位置（positions。昇順）を含む行だけを集めた本文と場所の一覧を作る。
    # 本文は、行ごとに「行 + 改行」を並べたもの。場所は行ごとに 1 つ（元の場所の名前・セル番地の有無はそのまま、FirstLine はその行の本当の行番号）。
    # 行は、位置から行のブロック表のアンカー（行の先頭の位置・行番号）を引き、そこから行の終わりまでを本文インデックスのファイル（stream）から読んで求める。
    # 同じ行に入る位置は 1 行にまとめる。stopSignal が立ったら $null を返す
    param (
        $stream,
        [int[]]$positions,
        $slices,
        $stopSignal = $null
    )

    $span = 2 * ${gramBlockChars}
    $places = $slices.Places
    $builder = New-Object System.Text.StringBuilder
    $lines = New-Object System.Collections.Generic.List[hashtable]
    $k = 0
    $winPlace = -1
    $winStart = 0
    $winEnd = 0
    $winText = ""
    $cursorChar = 0
    $cursorLine = 0
    $lineLimit = -1
    for ($n = 0; $n -lt $positions.Length; $n++) {
        if (($n % 10000) -eq 9999 -and $null -ne $stopSignal -and $stopSignal.Stop) {
            return $null
        }
        $p = $positions[$n]
        if ($p -lt $lineLimit) {
            continue
        }
        while ($k -lt $places.Count -and $p -ge $places[$k].End) {
            $k++
        }
        if ($k -ge $places.Count) {
            break
        }
        $place = $places[$k]
        if ($p -lt $place.Start) {
            continue
        }
        if ($winPlace -ne $k -or $p -lt $winStart -or $p -ge $winEnd) {
            $anchor = findGramLineAnchor $slices.PlaceArrays $slices.BlockArrays $p
            $winPlace = $k
            $winStart = $anchor.Char
            $cursorChar = $anchor.Char
            $cursorLine = $anchor.Line
            $winEnd = [Math]::Min($place.End, $winStart + $span)
            $winText = readGramFileChars $stream $winStart ($winEnd - $winStart)
        }
        $relative = $p - $winStart
        $lineEnd = $winText.IndexOf([char]10, $relative)
        while ($lineEnd -lt 0 -and $winEnd -lt $place.End) {
            $more = [Math]::Min($span, $place.End - $winEnd)
            $winText += readGramFileChars $stream $winEnd $more
            $winEnd += $more
            $lineEnd = $winText.IndexOf([char]10, $relative)
        }
        if ($lineEnd -lt 0) {
            $lineEnd = $winText.Length
        }
        $lineStart = if ($relative -gt 0) { $winText.LastIndexOf([char]10, $relative - 1) + 1 } else { 0 }
        $cursorLine += countGramLineFeeds $winText ($cursorChar - $winStart) $lineStart
        $cursorChar = $winStart + $lineStart
        $start = $builder.Length
        [void]$builder.Append($winText, $lineStart, $lineEnd - $lineStart).Append([char]10)
        $lines.Add(@{ Book = $place.Book; Location = $place.Location; CellPrefixed = $place.CellPrefixed; FirstLine = $cursorLine; Start = $start; End = $builder.Length })
        $lineLimit = $winStart + $lineEnd + 1
    }
    return @{ Text = $builder.ToString(); Places = $lines }
}

function getGramCandidateText {
    # 本文インデックスのファイル（GramPositions と GramPlaces を持つもの。gram_search.ps1 の attachGramPlaces が足す）の、語の当たりの候補の行だけを集めた
    # 本文と場所の一覧（buildGramCandidateText）を返す。使えないとき（位置を持たない塊・区画が読めない・ファイルの大きさが違う・例外）は $null
    # （呼び出し側は全文の経路で読む）。stopSignal が立ったら、空の本文を返す（呼び出し側が次のファイルの前に止まる）
    param (
        $contentIndexFile,
        $stopSignal = $null
    )

    $positions = $contentIndexFile["GramPositions"]
    $source = $contentIndexFile["GramPlaces"]
    if ($null -eq $positions -or $null -eq $source -or $null -eq $source.Blocks) {
        return $null
    }
    $segmentStream = $null
    $fileStream = $null
    try {
        $segmentStream = openGramShared $positions.Path
        $file = readGramPositionFile $segmentStream $positions.Blob
        if ($null -eq $file) {
            return $null
        }
        $candidates = getGramCandidatePositions $segmentStream $file $positions.Plan $stopSignal
        if ($null -eq $candidates) {
            return @{ Text = ""; Places = (New-Object System.Collections.Generic.List[hashtable]) }
        }
        $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
        $fileStream = [System.IO.FileStream]::new($contentIndexFile.Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share, 1)
        if ($fileStream.Length -ne [long]$contentIndexFile.Size) {
            return $null
        }
        $built = buildGramCandidateText $fileStream $candidates (getGramFileSlices $source) $stopSignal
        if ($null -eq $built) {
            return @{ Text = ""; Places = (New-Object System.Collections.Generic.List[hashtable]) }
        }
        return $built
    } catch {
        return $null
    } finally {
        if ($fileStream) { $fileStream.Dispose() }
        if ($segmentStream) { $segmentStream.Dispose() }
    }
}
