# 検索用の本文インデックスのファイル（content_index_format.ps1）の読み書き（状態層）。
# 本文インデックスのファイルは work\content_index の中のフォルダごと・元のファイルの拡張子ごとに、大きさで分けて置く（content_index.xlsx.001.tsv など）。UTF-16LE（BOM 付き）で書く
# （UTF-8 より文字列への変換が速い。日本語が多いと大きさはほとんど変わらない）。

function writeContentIndexFile {
    # 本文インデックスのファイルを書く。一時ファイル（<名前>.tmp）に書き終えてから置き換えるため、途中で止まっても前のファイルが残る
    param (
        [string]$path,
        [string]$text
    )

    $longPath = toLongPath $path
    $tmp = "$longPath.tmp"
    [System.IO.File]::WriteAllText($tmp, $text, [System.Text.UnicodeEncoding]::new($false, $true))
    if ([System.IO.File]::Exists($longPath)) {
        # 3 つ目の引数（控え）に $null を渡すと PowerShell が空の文字列にして例外になるため、NullString を渡す
        [System.IO.File]::Replace($tmp, $longPath, [NullString]::Value)
    } else {
        [System.IO.File]::Move($tmp, $longPath)
    }
}


function readContentIndexText {
    # 本文インデックスのファイルを文字列で読む（インデックス作成中の置き換えと同時に読めるよう、共有モードは ReadWrite|Delete）
    param (
        [string]$path
    )

    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $stream = [System.IO.FileStream]::new((toLongPath $path), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::Unicode, $true)
    try {
        return $reader.ReadToEnd()
    } finally {
        $reader.Dispose()
    }
}


function readContentIndexRange {
    # 本文インデックスのファイル（UTF-16LE・BOM 付き）の、文字の位置 start（含む）から end（含まない）までを start から数えて、
    # firstLine 行目の先頭（firstLine が 1 以下なら start）から lines 個目の改行までを文字列で返す（それより前の行は持たない）。
    # BOM が無い（UTF-16LE でない）ときは $null（呼び出し側が全体を読む）。
    # checkpoints（ハッシュテーブル）を渡すと、通った 200 行ごとの行の先頭（行の番号 → 文字の位置）を足す
    # （start の行の番号が baseLine。次に読むとき、目当ての行の手前の位置から読めるようにする）
    param (
        [string]$path,
        [int]$start,
        [int]$end,
        [int]$firstLine,
        [int]$lines,
        [int]$baseLine = 1,
        $checkpoints = $null
    )

    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $stream = [System.IO.FileStream]::new((toLongPath $path), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    try {
        $bom = New-Object byte[] 2
        if ($stream.Read($bom, 0, 2) -ne 2 -or $bom[0] -ne 0xFF -or $bom[1] -ne 0xFE) { return $null }
        [void]$stream.Seek(2L + 2L * $start, [System.IO.SeekOrigin]::Begin)
        $reader = [System.IO.StreamReader]::new($stream, [System.Text.UnicodeEncoding]::new($false, $false), $false)
        $builder = New-Object System.Text.StringBuilder
        $buffer = New-Object char[] 65536
        $remaining = $end - $start
        $newlines = 0
        $skip = [Math]::Max(0, $firstLine - 1)
        $started = ($skip -eq 0)
        while ($remaining -gt 0 -and $newlines -lt $lines) {
            $consumed = ($end - $start) - $remaining
            $got = $reader.Read($buffer, 0, [Math]::Min($buffer.Length, $remaining))
            if ($got -le 0) { break }
            $keepFrom = if ($started) { 0 } else { -1 }
            $from = 0
            while ($from -lt $got) {
                $found = [Array]::IndexOf($buffer, [char]10, $from, $got - $from)
                if ($found -lt 0) { break }
                $newlines++
                $from = $found + 1
                if ($null -ne $checkpoints) {
                    $nextLine = $baseLine + $newlines
                    if (($nextLine - 1) % 200 -eq 0) { $checkpoints[$nextLine] = $start + $consumed + $from }
                }
                if (!$started -and $newlines -eq $skip) { $started = $true; $keepFrom = $from }
            }
            # 読み飛ばす行のチャンクは捨てる（行数だけ数える）
            if ($keepFrom -ge 0 -and $keepFrom -lt $got) { [void]$builder.Append($buffer, $keepFrom, $got - $keepFrom) }
            $remaining -= $got
        }
        return $builder.ToString()
    } finally {
        $stream.Dispose()
    }
}


function testIndexBookDir {
    # インデックスの中のフォルダが、元のファイルごとのフォルダ（<ファイル名.xlsx>\<場所>.tsv。本文インデックスのファイルに入れる前の TSV の置き場所）か。
    # 名前だけでは、名前が .xlsx などで終わる本物のフォルダ（元のフォルダの名前をそのまま使う）と区別できないため、中身も見る:
    #   ・名前が Office・テキストの拡張子で終わる（indexBookDirPattern）
    #   ・サブフォルダも本文インデックスのファイル（content_index.<拡張子>.tsv）も無い
    #   ・withTsv なら、TSV が 1 つ以上ある（取り込んだが中身が空のファイルのフォルダは、本文インデックスのファイルに入れるものが無い）
    # 読めないフォルダは $false（本文インデックスのファイルに入れる・消す対象にしない）
    param (
        [string]$dir,
        [bool]$withTsv = $true
    )

    if ([System.IO.Path]::GetFileName($dir.TrimEnd("\")) -notmatch ${indexBookDirPattern}) {
        return $false
    }
    $long = toLongPath $dir
    try {
        # 途中で戻っても、調べたフォルダを掴んだまま残さない（testAnyEntry・配列で受ける GetFiles）
        if (testAnyEntry ([System.IO.Directory]::EnumerateDirectories($long))) {
            return $false
        }
        $hasTsv = $false
        foreach ($file in [System.IO.Directory]::GetFiles($long, "*.tsv")) {
            if ([System.IO.Path]::GetFileName($file) -like ${contentIndexFilePattern}) {
                return $false
            }
            $hasTsv = $true
        }
        return ($hasTsv -or !$withTsv)
    } catch {
        return $false
    }
}

function getIndexFolderBooks {
    # 今の形式のインデックスのフォルダ 1 つ（直下の <ファイル名.xlsx>\<場所>.tsv）と、メモリで渡された元のファイルの本文（memoryBooks）から、
    # 本文インデックスのファイルに入れる元のファイルの並びを作る。
    # 並びは今の検索結果と同じ順（前の名前の付け方（フォルダのパス + encodeIndexPlace 場所 + ".tsv"）で並べたときと同じ順に
    # なるよう、実際のファイル名（英語の固定名・符号化したシート名）から場所を戻し、その前の名前の付け方の文字列を並べ替えの鍵にする）。
    # 元のファイルは、フォルダの名前（序数の比べ）で先に分けてから並べる。名前がハイフン・全角と半角・かな・アクセント・ソフトハイフンなどだけ違う元のファイルでも、
    # 場所が混ざらず（鍵を通しで並べると、カルチャの比べでは a-b.xlsx と ab.xlsx の場所が交互に並ぶ）、1 つにもまとまらない:
    #   ・元のファイルの中の場所は、鍵の順（sortByCultureThenOrdinal）
    #   ・元のファイルは、最初の場所の鍵の順（sortByCultureThenOrdinal）。場所が混ざらない名前なら、鍵を通しで並べたときと同じ順
    # 本文インデックスのファイルに書かれる順として効くのは、元のファイルの中の場所の順だけ。元のファイルの順は、TSV を読む順（readNewContentIndexBooks）で、
    # 新しく足す元のファイルを本文インデックスのファイルに書く順は planContentIndexParts が元のファイル名で決め直す（同じ sortByCultureThenOrdinal）
    #   memoryBooks: @{ Name（元のファイル名）; Places（@{ Place; Text（その場所の TSV のファイルの中身。BOM を除く） } の並び） } の並び。
    #                置き場のフォルダがあるときと同じ鍵で並べる。同じ名前の置き場のフォルダ（大文字と小文字を区別しない）があれば、メモリの本文を使い、
    #                そのフォルダは消す対象（Dir）にだけ残す（前の回の残り。中身はメモリの本文より古い）
    # @{ Name; Dir（入れ終えたら消す元のファイルごとのフォルダ。無ければ $null）;
    #    Places（@{ Place; Path; Text } の並び。置き場の TSV は Text が無く、メモリの本文は Path が $null） } の並びを返す
    param (
        [string]$folder,
        $memoryBooks = $null
    )

    $longDir = toLongPath $folder
    $books = New-Object System.Collections.Generic.List[hashtable]
    $bookKeys = New-Object System.Collections.Generic.List[string]
    $memoryNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($book in @($memoryBooks | Where-Object { $null -ne $_ })) {
        # 同じ名前（大文字と小文字を区別しない）が 2 つあるのは呼び出しの誤り（C# の部品も組み立てない）
        if (!$memoryNames.Add([string]$book.Name)) { throw "getIndexFolderBooks: 同じ名前の元のファイルの本文がメモリで 2 つ渡されました: $($book.Name)" }
    }
    $staleDirs = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($sub in [System.IO.Directory]::EnumerateDirectories($longDir)) {
        if (!(testIndexBookDir $sub)) {
            continue
        }
        $name = [System.IO.Path]::GetFileName($sub)
        if ($memoryNames.Contains($name)) {
            $staleDirs[$name] = $sub
            continue
        }
        $places = New-Object System.Collections.Generic.List[hashtable]
        foreach ($path in [System.IO.Directory]::GetFiles($sub, "*.tsv", [System.IO.SearchOption]::TopDirectoryOnly)) {
            # 長いパス（\\?\ 付き）は [System.IO.Path]::GetDirectoryName で崩れることがあるため、
            # ここで分かっている $sub・$name をそのまま使い、$path から作り直さない。
            $places.Add(@{ Place = (convertIndexFileNameToPlace ([System.IO.Path]::GetFileNameWithoutExtension($path))); Path = $path })
        }
        addIndexFolderBook $books $bookKeys $sub $name $places
    }
    foreach ($book in @($memoryBooks)) {
        if ($null -eq $book) { continue }
        $name = [string]$book.Name
        $places = New-Object System.Collections.Generic.List[hashtable]
        foreach ($place in @($book.Places | Where-Object { $null -ne $_ })) { $places.Add(@{ Place = [string]$place.Place; Path = $null; Text = [string]$place.Text }) }
        $stale = if ($staleDirs.ContainsKey($name)) { $staleDirs[$name] } else { "" }
        addIndexFolderBook $books $bookKeys ([System.IO.Path]::Combine($longDir, $name)) $name $places $stale
    }
    $bookKeyArray = $bookKeys.ToArray()
    $bookArray = $books.ToArray()
    sortByCultureThenOrdinal $bookKeyArray $bookArray
    return , [System.Collections.Generic.List[hashtable]]$bookArray
}

function addIndexFolderBook {
    # getIndexFolderBooks の元のファイル 1 つ（場所の並び places）を、場所を鍵の順に並べて books に足し、最初の場所の鍵を bookKeys に足す（場所が無ければ足さない）。
    # 鍵は sub（元のファイルごとのフォルダのパス）+ encodeIndexPlace 場所 + ".tsv"。Join-Path は \\?\ 付きの長いパスで「drive」が null という
    # エラーになるため、プロバイダーを介さない [System.IO.Path]::Combine で組み立てる。dir は入れ終えたら消すフォルダ（既定は sub。空なら消すものは無い）
    param (
        $books,
        $bookKeys,
        [string]$sub,
        [string]$name,
        $places,
        [string]$dir = $sub
    )

    if ($places.Count -eq 0) { return }
    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($place in $places) { $keys.Add([System.IO.Path]::Combine($sub, ("{0}.tsv" -f (encodeIndexPlace $place.Place)))) }
    $keyArray = $keys.ToArray()
    $placeArray = $places.ToArray()
    sortByCultureThenOrdinal $keyArray $placeArray
    $books.Add(@{ Name = $name; Dir = $(if ($dir) { $dir } else { $null }); Places = [System.Collections.Generic.List[hashtable]]$placeArray })
    $bookKeys.Add($keyArray[0])
}


function convertFolderToContentIndex {
    # 今の形式のインデックスのフォルダ 1 つ（直下の <ファイル名.xlsx>\<場所>.tsv）から、拡張子ごと・番号ごとの本文インデックスのファイル
    # （destFolder\content_index.xlsx.001.tsv など）を書く。destFolder に前の本文インデックスのファイルがあれば、それとまぜる（planContentIndexParts）:
    #   ・TSV のある元のファイルは、TSV の中身で入れ替える（前の本文インデックスのファイルに無ければ、最後の番号の本文インデックスのファイルに足す。
    #     contentIndexFileMaxBytes 以上なら次の番号の本文インデックスのファイルを作る）
    #   ・removeBooks に挙げた元のファイルは外す（元のファイルが無くなった）
    #   ・それ以外の元のファイルは、前の本文インデックスのファイルのまま。変わらない本文インデックスのファイルは書き直さない
    # 元のファイルが無くなった本文インデックスのファイルは消す。removeTsv なら、本文インデックスのファイルを書き終えた後に、
    # 読み込んだ元のファイルのフォルダ（TSV）を消す（TSV は一時的な置き場で、残すとインデックスの容量が倍になるため）。
    # 書き終える前に止まっても、TSV か前の本文インデックスのファイルのどちらかに中身が残る。
    # 検索の上限（contentIndexSearchMaxBytes）を超えるものは入れない（検索はファイル単位で飛ばし、同じファイルの小さな元のファイルも検索に出なくなるため）:
    #   ・新しく入れる元のファイルが 1 つで上限を超えるときは、約 contentIndexFileMaxBytes の塊に分けて、塊ごとに専用の本文インデックスのファイル（版 3）に入れる
    #     （splitContentIndexBookBlock・planContentIndexParts）。1 行がそれだけで上限を超えるなど、分けても入らないときだけ、入れずに外し
    #     （前の本文インデックスのファイルにあれば、そのコピーも外す）、取り込み直しにする
    #   ・前の本文インデックスのファイルが上限を超えるときは、丸ごとは読まず、中の元のファイル名だけを読んで、そのファイルを消し、中の元のファイルを取り込み直しにする
    # @{ Books; Tsv; Chars; Files（本文インデックスのファイルの数）; Written（書き直した数）;
    #    Texts（そのフォルダのすべての本文インデックスのファイルの中身）;
    #    Requeued（取り込み直しにする元のファイル名）; Dropped（消した上限超えのファイル @{ File; Count（取り込み直しにする数） }）;
    #    Native（C# の部品で組み立てたら "built"、C# が組み立てずに PowerShell の道でやり直したら "fallback"、DLL を使わないなら ""）;
    #    NativeReason（やり直した理由） } を返す
    # memoryBooks: 置き場の TSV の代わりにメモリで渡す本文（getIndexFolderBooks。TSV と同じ中身なら結果も同じ。Tsv はメモリの場所も数える）
    param (
        [string]$folder,
        [string]$destFolder,
        [string[]]$removeBooks = @(),
        [bool]$removeTsv = $false,
        [long]$maxBytes = ${contentIndexFileMaxBytes},
        $memoryBooks = $null
    )

    if ($removeTsv) { removeEmptyMemoryBookDirs $folder $memoryBooks }
    # C# の部品（DLL）が使えるときは、中身の組み立てを C# で行う。組み立てなかったときは、下の PowerShell の道でやり直す
    $nativeTry = invokeNativeContentIndex $folder $destFolder $removeBooks $removeTsv $maxBytes $memoryBooks
    if ($null -ne $nativeTry.Result) {
        return $nativeTry.Result
    }

    $books = getIndexFolderBooks $folder $memoryBooks
    $new = readNewContentIndexBooks $books
    $keep = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in (@($removeBooks) + @($new.Books | ForEach-Object { $_.Name }))) { [void]$keep.Add($name) }
    $previous = readPreviousContentIndexParts (toLongPath $destFolder) $keep
    $oldTexts = $previous.Texts
    $requeue = @($new.TooLarge) + @($previous.Requeue)
    $plan = planContentIndexParts $previous.Parts $new.Books (@($removeBooks) + @($new.TooLarge)) $maxBytes
    $texts = New-Object System.Collections.Generic.List[string]
    # 本文インデックスに入った元のファイルの数（分けた元のファイルは、塊が複数のファイルにあっても 1 つ）
    $bookNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $written = 0
    $chars = 0L
    $writtenNames = newNameTable
    foreach ($part in $plan) {
        $name = getContentIndexFileName $part.Extension $part.Part
        $path = Join-Path $destFolder $name
        if ($part.Books.Count -eq 0) {
            if ([System.IO.File]::Exists((toLongPath $path))) { [System.IO.File]::Delete((toLongPath $path)) }
            continue
        }
        $text = writeContentIndexPart $part $destFolder $oldTexts
        if ($part.Changed) {
            $writtenNames[$name] = $true
            $written++
        }
        $texts.Add($text)
        foreach ($book in $part.Books) { [void]$bookNames.Add([string]$book.Name) }
        $chars += $text.Length
    }
    foreach ($file in $previous.Remove) {
        # 上限を超えていた前のファイルは、新しいものを書き終えてから消す（同じ名前に書き直したものは消さない）
        if (!$writtenNames.ContainsKey($file)) { [System.IO.File]::Delete((toLongPath (Join-Path $destFolder $file))) }
    }
    if ($removeTsv) {
        foreach ($book in $books) {
            # 消すのは、元のフォルダ（folder）の下で途中にリンクが無いものだけ。偽なら消さずに続ける（TSV が残るだけで、中身は本文インデックスのファイルにある）。
            # メモリで渡した元のファイルは、同じ名前の前の回の残りのフォルダがあるときだけ消す
            if ($book.Dir) { [void](removeDirectoryUnder $book.Dir $folder) }
        }
    }
    return @{ Books = $bookNames.Count; Tsv = $new.Tsv; Chars = $chars; Files = $texts.Count; Written = $written; Texts = [string[]]$texts.ToArray(); Requeued = [string[]]$requeue; Dropped = $previous.Dropped; Native = $nativeTry.State; NativeReason = $nativeTry.Reason }
}

function removeEmptyMemoryBookDirs {
    # メモリで渡した元のファイルのうち、場所が 1 つも無いもの（中身が空）と同じ名前の、前の回の残りの元のファイルごとのフォルダ（TSV）を消す
    # （置き場の TSV で取り込んだときに空のフォルダで入れ替わるのと同じく、古い TSV を後で本文インデックスに入れないため。本文インデックスのファイルは変えない）。
    # 消すのは、元のフォルダ（folder）の下で途中にリンクが無いものだけ
    param (
        [string]$folder,
        $memoryBooks
    )

    foreach ($book in @($memoryBooks | Where-Object { $null -ne $_ -and @($_.Places | Where-Object { $null -ne $_ }).Count -eq 0 })) {
        $dir = [System.IO.Path]::Combine((toLongPath $folder), [string]$book.Name)
        if ([System.IO.Directory]::Exists($dir) -and (testIndexBookDir $dir $false)) {
            [void](removeDirectoryUnder $dir $folder)
        }
    }
}

function invokeNativeContentIndex {
    # convertFolderToContentIndex の C# の部品の道（docs/design/structure/native.md の T2）。DLL が使えるときは中身の組み立てを C# で行い、
    # 書く・消すはここ（saveBuiltContentIndex）で行う。@{ Result（組み立てて書いたときの convertFolderToContentIndex の戻り値。ほかは $null）;
    # State（DLL を使わないなら ""、C# が組み立てなかったら "fallback"）; Reason（組み立てなかった理由） } を返す
    param (
        [string]$folder,
        [string]$destFolder,
        [string[]]$removeBooks,
        [bool]$removeTsv,
        [long]$maxBytes,
        $memoryBooks = $null
    )

    $native = getNativeCore
    if ($null -eq $native) {
        return @{ Result = $null; State = ""; Reason = "" }
    }
    $built = buildNativeContentIndex $native (newContentIndexRequestFields $folder $destFolder $removeBooks $maxBytes $memoryBooks)
    if ($built.Done) {
        return @{ Result = (saveBuiltContentIndex $built $folder $destFolder $removeTsv); State = "built"; Reason = "" }
    }
    return @{ Result = $null; State = "fallback"; Reason = [string]$built.Reason }
}

function writeContentIndexPart {
    # 計画（planContentIndexParts）の本文インデックスのファイル 1 つ（part）を destFolder に書き、ファイルの中身（文字列）を返す。
    # 書き直しが要らない（Changed でない）ときは書かずに、前の中身（oldTexts: ファイル名 → 中身）を返す。ファイルの 1 行目の版は part.Version
    param (
        $part,
        [string]$destFolder,
        $oldTexts
    )

    $name = getContentIndexFileName $part.Extension $part.Part
    if (!$part.Changed) {
        return [string]$oldTexts[$name]
    }
    assertContentIndexDestFolder $destFolder
    $text = convertToContentIndexText $part.Books $part.Version
    writeContentIndexFile (Join-Path $destFolder $name) $text
    return $text
}

function assertContentIndexDestFolder {
    # 本文インデックスのファイルを書く前に、destFolder を作る（あれば何もしない）。
    # ここで確かめるのは、destFolder そのものがリンクでないことだけ（親を根にするため）。置き場から destFolder までの途中のリンクは、
    # 呼ぶ側（publishIndexFolders。インデックスの置き場を根に testRemovablePath で確かめて飛ばす）が確かめてある前提。偽なら何も書かずに例外にする
    param (
        [string]$destFolder
    )

    if (!(newDirectoryUnder $destFolder (Split-Path $destFolder -Parent))) {
        throw "インデックスの置き場の外か、途中にリンクがあるため、インデックスのファイルを置けません: ${destFolder}"
    }
}

function newContentIndexRequestFields {
    # C# の部品の本文の組み立て（buildNativeContentIndex）に渡す頼みの項目（名前 → 値）。
    # 形式の定数は判断層（content_index_format.ps1・index_name.ps1・office_file_kind_view.ps1 など）の値をそのまま渡す（C# は定数を持たない）。
    #   maxBytes: この大きさ以上の本文インデックスのファイルにはもう足さない（convertFolderToContentIndex の maxBytes）
    #   memoryBooks: メモリで渡す元のファイルの本文（getIndexFolderBooks の memoryBooks）。C# には、元のファイル名・場所ごとの元のファイルの番号・場所・中身の 4 つの並びで渡す
    param (
        [string]$folder,
        [string]$destFolder,
        [string[]]$removeBooks,
        [long]$maxBytes,
        $memoryBooks = $null
    )

    $memoryNames = New-Object System.Collections.Generic.List[string]
    $memoryPlaceBooks = New-Object System.Collections.Generic.List[int]
    $memoryPlaces = New-Object System.Collections.Generic.List[string]
    $memoryTexts = New-Object System.Collections.Generic.List[string]
    foreach ($book in @($memoryBooks | Where-Object { $null -ne $_ })) {
        foreach ($place in @($book.Places | Where-Object { $null -ne $_ })) {
            $memoryPlaceBooks.Add($memoryNames.Count)
            $memoryPlaces.Add([string]$place.Place)
            $memoryTexts.Add([string]$place.Text)
        }
        $memoryNames.Add([string]$book.Name)
    }

    # 拡張子 → 種類（getContentIndexFileKind と同じ。Office の表・テキスト・PDF の順）
    $kindExtensions = New-Object System.Collections.Generic.List[string]
    $kindNames = New-Object System.Collections.Generic.List[string]
    foreach ($extension in ${officeFileKinds}.Keys) { $kindExtensions.Add($extension); $kindNames.Add(${officeFileKinds}[$extension]) }
    foreach ($extension in ${textExtensions}) { $kindExtensions.Add($extension); $kindNames.Add("テキスト") }
    foreach ($extension in ${pdfExtensions}) { $kindExtensions.Add($extension); $kindNames.Add("PDF") }
    $kindsOfPlace = New-Object System.Collections.Generic.List[string]
    $fileNamesOfPlace = New-Object System.Collections.Generic.List[string]
    foreach ($entry in ${placeKindFileNames}.GetEnumerator()) { $kindsOfPlace.Add($entry.Key); $fileNamesOfPlace.Add($entry.Value) }
    return @{
        Folder = (toLongPath $folder); DestFolder = (toLongPath $destFolder); RemoveBooks = [string[]]@($removeBooks)
        PartMaxBytes = $maxBytes; SearchMaxBytes = [long]${contentIndexSearchMaxBytes}
        Mark = [string]${contentIndexMark}; Version = [int]${contentIndexVersion}; SplitVersion = [int]${contentIndexSplitVersion}
        FileNamePrefix = ${contentIndexFileNamePrefix}; FilePattern = ${contentIndexFilePattern}; FileNamePattern = ${contentIndexFileNamePattern}
        BookDirPattern = ${indexBookDirPattern}; ObjectPlacePattern = ${objectPlacePattern}; ObjectPlaceNumberPattern = ${objectPlaceNumberPattern}
        PlaceKinds = $kindsOfPlace.ToArray(); PlaceKindFileNames = $fileNamesOfPlace.ToArray()
        PlaceKindShape = ${placeKindShape}; PlaceKindComment = ${placeKindComment}; PlaceKindHeaderFooter = ${placeKindHeaderFooter}; PlaceKindEmbed = ${placeKindEmbed}
        KindExtensions = $kindExtensions.ToArray(); KindNames = $kindNames.ToArray()
        MemoryBookNames = $memoryNames.ToArray(); MemoryPlaceBooks = $memoryPlaceBooks.ToArray(); MemoryPlaces = $memoryPlaces.ToArray(); MemoryTexts = $memoryTexts.ToArray()
    }
}

function saveBuiltContentIndex {
    # C# の部品が組み立てた本文インデックスのファイルの中身（buildNativeContentIndex の結果）を、convertFolderToContentIndex の
    # PowerShell の道と同じ順で書く・消す（元のファイルが無くなったファイルは消す・変わったファイルだけ書き直す・TSV のフォルダを消す）。
    # 戻り値は convertFolderToContentIndex と同じ形（C# の道では、取り込み直し・外した上限超えのファイルは無い。あるときは C# が組み立てない）
    param (
        $built,
        [string]$folder,
        [string]$destFolder,
        [bool]$removeTsv
    )

    $texts = New-Object System.Collections.Generic.List[string]
    $written = 0
    $chars = 0L
    foreach ($part in $built.Parts) {
        $path = Join-Path $destFolder $part.Name
        if ($part.Empty) {
            if ([System.IO.File]::Exists((toLongPath $path))) { [System.IO.File]::Delete((toLongPath $path)) }
            continue
        }
        if ($part.Changed) {
            assertContentIndexDestFolder $destFolder
            writeContentIndexFile $path $part.Text
            $written++
        }
        $texts.Add($part.Text)
        $chars += $part.Text.Length
    }
    if ($removeTsv) {
        foreach ($bookDir in $built.BookDirs) {
            # 消すのは、元のフォルダ（folder）の下で途中にリンクが無いものだけ（convertFolderToContentIndex と同じ）
            [void](removeDirectoryUnder $bookDir $folder)
        }
    }
    return @{ Books = $built.Books; Tsv = $built.Tsv; Chars = $chars; Files = $texts.Count; Written = $written; Texts = [string[]]$texts.ToArray(); Requeued = [string[]]@(); Dropped = [hashtable[]]@(); Native = "built"; NativeReason = "" }
}

function readNewContentIndexBooks {
    # 本文インデックスのファイルに入れる元のファイル（getIndexFolderBooks の結果）の TSV を読み、入れるまとまりを作る。
    # 1 つで検索の上限（contentIndexSearchMaxBytes）を超える元のファイルは、塊に分ける（splitContentIndexBookBlock）。
    # 分けても入らない（1 行が上限を超える）元のファイルは入れず、名前を TooLarge に入れる（取り込み直しにする）。
    # @{ Books（@{ Name; Block } か、分けたものは @{ Name; Chunks } の並び）; TooLarge（入れなかった元のファイル名）; Tsv（読んだ TSV の数） } を返す
    param (
        $books
    )

    $newBooks = New-Object System.Collections.Generic.List[hashtable]
    $tooLarge = New-Object System.Collections.Generic.List[string]
    $tsvCount = 0
    foreach ($book in $books) {
        foreach ($place in $book.Places) {
            # メモリで渡した本文（Text がある）は読まない
            if (!$place.ContainsKey("Text")) { $place.Text = [System.IO.File]::ReadAllText($place.Path) }
            $tsvCount++
        }
        try {
            $chunks = splitContentIndexBookBlock $book
        } catch {
            if ($_.Exception.Message -ne (getContentIndexTooLargeMessage)) { throw }
            $tooLarge.Add($book.Name)
            continue
        }
        if ($chunks.Count -eq 1) {
            $newBooks.Add(@{ Name = $book.Name; Block = $chunks[0] })
        } else {
            $newBooks.Add(@{ Name = $book.Name; Chunks = $chunks })
        }
    }
    return @{ Books = $newBooks; TooLarge = $tooLarge.ToArray(); Tsv = $tsvCount }
}

function getOversizeRequeueNames {
    # 上限を超える本文インデックスのファイルの中の元のファイル名のうち、取り込み直しにするもの（keep に無いもの）を返す。
    # ファイルは丸ごとは読まず、名前だけを流れで読む（readContentIndexBookNamesStreaming）
    param (
        [string]$path,
        $keep
    )

    $names = readContentIndexBookNamesStreaming $path
    return , @($names | Where-Object { !$keep.Contains($_) })
}

function readPreviousContentIndexParts {
    # 前の本文インデックスのファイル（番号の付いた名前のもの。longDest のフォルダの直下）を読む。
    #   keep: 取り込み直しにしない元のファイル名（この回に入れ替える・外す元のファイル）
    # 検索の上限（contentIndexSearchMaxBytes）を超えるファイルは、丸ごとは読まない（メモリを使い切らないため）。中の元のファイル名だけを流れで読み
    # （readContentIndexBookNamesStreaming）、keep に無いものを取り込み直しにして、そのファイルは消す対象にする。
    # @{ Parts（planContentIndexParts に渡す前のファイルの並び）; Texts（ファイル名 → 中身）; Requeue（取り込み直しにする元のファイル名）;
    #    Remove（消す上限超えのファイル名）; Dropped（@{ File; Count（取り込み直しにする数） } の並び） } を返す
    param (
        [string]$longDest,
        $keep
    )

    $parts = New-Object System.Collections.Generic.List[hashtable]
    $texts = newNameTable
    $requeue = New-Object System.Collections.Generic.List[string]
    $remove = New-Object System.Collections.Generic.List[string]
    $dropped = New-Object System.Collections.Generic.List[hashtable]
    if ([System.IO.Directory]::Exists($longDest)) {
        foreach ($old in [System.IO.Directory]::GetFiles($longDest, ${contentIndexFilePattern})) {
            $file = [System.IO.Path]::GetFileName($old)
            $info = readContentIndexFileName $file
            if ($null -eq $info) { continue }
            if ([System.IO.FileInfo]::new((toLongPath $old)).Length -gt ${contentIndexSearchMaxBytes}) {
                $names = getOversizeRequeueNames $old $keep
                $requeue.AddRange([string[]]$names)
                $remove.Add($file)
                $dropped.Add(@{ File = $file; Count = $names.Count })
                continue
            }
            $text = readContentIndexText $old
            $texts[(getContentIndexFileName $info.Extension $info.Part)] = $text
            $parts.Add(@{ Extension = $info.Extension; Part = $info.Part; Books = (splitContentIndexTextByBook $text); Version = (getContentIndexTextVersion $text) })
        }
    }
    return @{ Parts = $parts; Texts = $texts; Requeue = $requeue.ToArray(); Remove = $remove.ToArray(); Dropped = $dropped.ToArray() }
}

function findOversizeContentIndexFolders {
    # 本文インデックスのファイルが検索の上限（contentIndexSearchMaxBytes）を超えるフォルダ（フルパス）を返す（前の版が作ったもの。中身は読まない）。
    # インデックス作成の始めに、変わっていないフォルダでも書き出し直して直すために使う
    param (
        [string]$root
    )

    $found = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $items = findContentIndexFiles $root
    foreach ($item in $items) {
        if ($item.Size -gt ${contentIndexSearchMaxBytes}) {
            [void]$found.Add($(if ($item.RelDir) { "$($root.TrimEnd("\"))\$($item.RelDir)" } else { $root.TrimEnd("\") }))
        }
    }
    return , @($found)
}

function assertContentIndexBookFits {
    # 作業フォルダ dir の TSV（元のファイル bookName 1 つぶん）の、1 行がそれだけで本文インデックスのファイルを検索の上限（maxBytes）より大きくするなら例外にする
    # （置き場へ移す前に、取り込みの失敗として取り込み一覧に残すため）。元のファイルが大きくても、塊に分けて入れる（splitContentIndexBookBlock）ので、
    # 分けても入らないのは 1 行が上限を超えるときだけ。大きさは書き出しと同じ数え方（UTF-16 のバイト数・BOM と版の行を含む）。
    # TSV のバイト数から上限に届かないと分かれば、読まない（行は TSV より長くならない）。読むときは 1 行ずつ
    param (
        [string]$dir,
        [string]$bookName,
        [long]$maxBytes = ${contentIndexSearchMaxBytes}
    )

    $headBytes = measureContentIndexPartBytes @(@{ Block = (convertBookToContentIndexBlock @{ Name = $bookName; Places = @() }) })
    foreach ($file in @([System.IO.Directory]::GetFiles((toLongPath $dir), "*.tsv"))) {
        $place = convertIndexFileNameToPlace ([System.IO.Path]::GetFileNameWithoutExtension($file))
        $fixedBytes = $headBytes + (getContentIndexPlaceMetaText $bookName $place).Length * 2L
        # UTF-8 の TSV は、文字数がバイト数以下。行の終わりの改行 1 文字ぶんを足す
        if ($fixedBytes + [System.IO.FileInfo]::new($file).Length * 2L + 2L -le $maxBytes) { continue }
        $reader = [System.IO.File]::OpenText($file)
        try {
            while ($null -ne ($line = $reader.ReadLine())) {
                if ($fixedBytes + ($line.Length + 1L) * 2L -gt $maxBytes) { throw (getContentIndexTooLargeMessage) }
            }
        } finally {
            $reader.Dispose()
        }
    }
}

function assertContentIndexBookTextsFit {
    # assertContentIndexBookFits のメモリの本文の版。元のファイル bookName 1 つぶんの場所の並び（places。@{ Place; Text }）で、
    # 1 行がそれだけで本文インデックスのファイルを検索の上限（maxBytes）より大きくするなら例外にする（数え方・文言は同じ）
    param (
        [string]$bookName,
        $places,
        [long]$maxBytes = ${contentIndexSearchMaxBytes}
    )

    $headBytes = measureContentIndexPartBytes @(@{ Block = (convertBookToContentIndexBlock @{ Name = $bookName; Places = @() }) })
    foreach ($place in @($places)) {
        $fixedBytes = $headBytes + (getContentIndexPlaceMetaText $bookName ([string]$place.Place)).Length * 2L
        $text = [string]$place.Text
        if ($fixedBytes + $text.Length * 2L + 2L -le $maxBytes) { continue }
        $reader = New-Object System.IO.StringReader($text)
        while ($null -ne ($line = $reader.ReadLine())) {
            if ($fixedBytes + ($line.Length + 1L) * 2L -gt $maxBytes) { throw (getContentIndexTooLargeMessage) }
        }
    }
}

function updateFolderContentIndex {
    # インデックスのフォルダ 1 つで、置かれた TSV（追加・更新した元のファイル）を本文インデックスのファイルに入れ、TSV を消す。
    # removeBooks に挙げた元のファイル（無くなったもの）は本文インデックスのファイルから外す。
    # memoryBooks は、置き場の TSV の代わりにメモリで渡す元のファイルの本文（convertFolderToContentIndex の memoryBooks）
    param (
        [string]$folder,
        [string[]]$removeBooks = @(),
        $memoryBooks = $null
    )

    return convertFolderToContentIndex $folder $folder $removeBooks $true ${contentIndexFileMaxBytes} $memoryBooks
}

function findContentIndexFiles {
    # インデックスのフォルダ以下の本文インデックスのファイルを列挙し、フォルダの順・フォルダの中は名前の順に並べて返す。
    #   root   : インデックスのフォルダ（相対パスの基準）
    #   relPath: その中のフォルダ（空は root 自身）
    #   recurse: $false なら、そのフォルダの本文インデックスのファイルだけ
    # 各要素は @{ Path（\\?\ 付き）; Root; RelDir（root からのフォルダ）; RelPath; Ticks; Size }
    param (
        [string]$root,
        [string]$relPath = "",
        [bool]$recurse = $true
    )

    $root = $root.TrimEnd("\")
    $relPath = $relPath.Trim("\")
    $dir = if ($relPath) { "${root}\${relPath}" } else { $root }
    $longDir = toLongPath $dir
    if (![System.IO.Directory]::Exists($longDir)) {
        return , @()
    }
    $option = if ($recurse) { [System.IO.SearchOption]::AllDirectories } else { [System.IO.SearchOption]::TopDirectoryOnly }
    $found = [System.IO.DirectoryInfo]::new($longDir).GetFiles(${contentIndexFilePattern}, $option)
    $plainDir = fromLongPath $longDir
    $list = New-Object System.Collections.Generic.List[hashtable]
    foreach ($file in $found) {
        $full = $plainDir + $file.FullName.Substring($longDir.Length)
        $rel = $full.Substring($root.Length + 1)
        $list.Add(@{
            Path = $file.FullName; Root = $root; RelPath = $rel
            RelDir = [string][System.IO.Path]::GetDirectoryName($rel)
            Ticks = $file.LastWriteTimeUtc.Ticks; Size = $file.Length
        })
    }
    # フォルダの順、フォルダの中は本文インデックスのファイルの名前の順（現在のカルチャ・大文字と小文字を区別しない）
    $items = sortContentIndexEntries $list $false
    return , $items
}

function getCultureRanks {
    # 文字列の集まり values を、今のカルチャ・大文字と小文字を区別しない順（Sort-Object と同じ比べ方）に並べたときの順位の表（文字列 → 順位）を返す。
    # 比べて同じになる文字列は同じ順位にする
    param (
        [System.Collections.Generic.HashSet[string]]$values
    )

    $array = [string[]]@($values)
    $comparer = [System.StringComparer]::CurrentCultureIgnoreCase
    [System.Array]::Sort($array, $comparer)
    $ranks = New-Object 'System.Collections.Generic.Dictionary[string,long]' ([System.StringComparer]::Ordinal)
    $rank = 0L
    for ($i = 0; $i -lt $array.Length; $i++) {
        if ($i -gt 0 -and $comparer.Compare($array[$i - 1], $array[$i]) -ne 0) { $rank = $i }
        $ranks[$array[$i]] = $rank
    }
    return , $ranks
}

function sortContentIndexEntries {
    # 本文インデックスのファイルの並び（findContentIndexFiles の要素）を、byRoot なら Root・RelDir・ファイル名の順、そうでなければ RelDir・ファイル名の順に並べた配列を返す
    # （今のカルチャ・大文字と小文字を区別しない。Sort-Object にスクリプトブロックを渡した並びと同じ）。
    # 1 件ごとにスクリプトブロックを呼ぶ Sort-Object は件数に比例して遅いので、それぞれの順位を .NET で求め、順位をつないだ数で並べる
    param (
        $items,
        [bool]$byRoot = $true,
        # 順位をつなぐ桁（2^20）。順位の数がこれ以上になったら Sort-Object に落とす（テストでは小さくする）
        [long]$rankLimit = 1048576
    )

    $count = $items.Count
    $array = New-Object 'hashtable[]' $count
    $roots = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $dirs = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    $fileNames = New-Object 'string[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $item = $items[$i]
        $array[$i] = $item
        [void]$roots.Add([string]$item.Root)
        [void]$dirs.Add([string]$item.RelDir)
        $fileNames[$i] = [string][System.IO.Path]::GetFileName([string]$item.RelPath)
        [void]$names.Add($fileNames[$i])
    }
    if ($roots.Count -ge $rankLimit -or $dirs.Count -ge $rankLimit -or $names.Count -ge $rankLimit) {
        # 順位が rankLimit を超えると、つないだ数が重なる。そのときは今までどおり Sort-Object で並べる
        $keys = @(if ($byRoot) { @{ Expression = { $_.Root } } }) + @(@{ Expression = { $_.RelDir } }, @{ Expression = { [System.IO.Path]::GetFileName($_.RelPath) } })
        return , [hashtable[]]@($array | Sort-Object $keys)
    }
    $rootRanks = getCultureRanks $roots
    $dirRanks = getCultureRanks $dirs
    $nameRanks = getCultureRanks $names
    # 順位はそれぞれ rankLimit より小さいので、rankLimit ずつずらしてつなぐ
    $keys = New-Object 'long[]' $count
    for ($i = 0; $i -lt $count; $i++) {
        $rootRank = if ($byRoot) { $rootRanks[[string]$array[$i].Root] } else { 0L }
        $keys[$i] = ($rootRank * $rankLimit + $dirRanks[[string]$array[$i].RelDir]) * $rankLimit + $nameRanks[$fileNames[$i]]
    }
    [System.Array]::Sort($keys, $array)
    return , $array
}


function findIndexFoldersWithBooks {
    # インデックスのフォルダ以下で、元のファイルごとのフォルダ（<ファイル名.xlsx>。本文インデックスのファイルに入れる前の TSV）が
    # 直下にあるフォルダを返す（インデックス作成が途中で止まったとき）。root 自身も含む
    param (
        [string]$root
    )

    $found = New-Object System.Collections.Generic.List[string]
    $longRoot = toLongPath $root.TrimEnd("\")
    if (![System.IO.Directory]::Exists($longRoot)) {
        return , $found.ToArray()
    }
    $dirs = @($longRoot) + @([System.IO.Directory]::GetDirectories($longRoot, "*", [System.IO.SearchOption]::AllDirectories))
    foreach ($dir in $dirs) {
        if (!(testSameName $dir $longRoot) -and (testIndexBookDir $dir $false)) { continue }
        if (testAnyEntry ([System.IO.Directory]::EnumerateDirectories($dir)) { param ($sub) testIndexBookDir $sub }) {
            $found.Add((fromLongPath $dir))
        }
    }
    return , $found.ToArray()
}


function publishIndexFolders {
    # インデックス作成で TSV を置いた・元のファイルが無くなったフォルダを、まとめて書き出す。フォルダごとに次を続けて行う:
    #   1. 本文インデックスのファイルを書く（前の本文インデックスのファイルとまぜ、無くなった元のファイルは外す）
    #   2. 元のファイルごとのフォルダの TSV を消す
    # @{ Count（書き出したフォルダの数）; Skipped（飛ばしたフォルダの @{ Rel; Stage; Reason } の配列）; Published（本文インデックスのファイルを書き終えたフォルダ。引数のキーのまま。リンクで飛ばしたものは含まない）;
    #    Requeued（取り込み直しにする元のファイルの、インデックスからの相対パス）} を返す。
    # 高速化モジュール（DLL）が組み立てず PowerShell の道でやり直したフォルダは、理由をログに 1 行（色なし。1 回のインデックス作成で同じフォルダ・理由は 1 行）出す。
    #   pending: フォルダ（フルパス）→ 無くなった元のファイル名の集まり
    #   memory : フォルダ（フルパス。pending と同じキー）→ メモリで渡す元のファイルの本文（updateFolderContentIndex の memoryBooks）。無いフォルダは置き場の TSV だけ
    # 例外はフォルダごとに受け止め、失敗したフォルダは飛ばして残りを続ける（飛ばしたことはログに黄色で出す）:
    #   ・前の本文インデックスのファイルを読む所（書く前。壊れている・読めないなど）で落ちたら、何も消さず・書き換えない
    #     （TSV も壊れたファイルも残る。次のインデックス作成の始めに、またまとめ直しを試す）。
    #     書き込みの途中（置き場所が作れない・ファイルを書けない）や TSV の削除で落ちたときは、書いたものと残った TSV が混ざるが、次の回に TSV を入れ直して直る
    param (
        $pending,
        [string]$indexRoot = $workspace.IndexDir,
        $memory = $null,
        # フォルダの本文インデックスのファイルを書き終えた直後に、そのフォルダ（引数のキーのまま）を渡して呼ぶ（呼ぶ側がジャーナルに「出」を足す。無ければ呼ばない）
        [scriptblock]$onPublished = $null
    )

    $skipped = New-Object System.Collections.Generic.List[hashtable]
    $published = New-Object System.Collections.Generic.List[string]
    $requeued = New-Object System.Collections.Generic.List[string]
    $fullRoot = [System.IO.Path]::GetFullPath((fromLongPath $indexRoot)).TrimEnd("\")
    foreach ($folder in @($pending.Keys)) {
        # 書く・消す前に、置き場（indexRoot）の下で途中にリンク（ジャンクション等）が無いことを確かめる。
        # リンクの先の外のフォルダの本文インデックスのファイル・TSV を、消さず・書かないため（偽ならそのフォルダは飛ばし、TSV を残す）。
        # 置き場そのもの（フォルダが直接の本文インデックスのとき）は、確かめの対象外（置き場そのものがリンクの構成は使える）
        $fullFolder = [System.IO.Path]::GetFullPath((fromLongPath $folder)).TrimEnd("\")
        $isRoot = testSameName $fullFolder $fullRoot
        if (!$isRoot -and !(testRemovablePath $folder $indexRoot)) {
            writeIndexerLog "インデックスの置き場の外を指すパス（途中のリンクを含む）のため、書き出しませんでした: ${folder}" "Yellow"
            continue
        }
        $stage = "インデックスの書き出し"
        $rel = if ($isRoot) { "" } else { $fullFolder.Substring($fullRoot.Length).TrimStart("\") }
        try {
            $memoryBooks = if ($null -ne $memory -and $memory.ContainsKey($folder)) { $memory[$folder] } else { $null }
            # メモリの本文だけのフォルダは、置き場にまだ無い（置き場の TSV を置かないため）。本文インデックスを書く前に作る（置き場の下で途中にリンクが無いときだけ）
            if ($null -ne $memoryBooks -and !(newDirectoryUnder $folder $indexRoot)) { throw "インデックスの置き場の外か、途中にリンクがあるため、インデックスのファイルを置けません: ${folder}" }
            $result = updateFolderContentIndex $folder ([string[]]@($pending[$folder])) $memoryBooks
            # 本文インデックスのファイルを書き終えたフォルダ
            $published.Add($folder)
            if ($null -ne $onPublished) { & $onPublished $folder }
            # 高速化モジュール（DLL）が組み立てず、PowerShell の道でやり直したときは、理由をログに 1 行出す（色なしの記録）。
            # 同じフォルダ・同じ理由は、1 回のインデックス作成で 1 行だけ（ずっとやり直しになるフォルダで、まとめのたびに出さない）
            if ($result.Native -eq "fallback") {
                $shown = if ($rel) { $rel } else { "." }
                if ($script:contentIndexFallbackLogged.Add("$shown`t$($result.NativeReason)")) {
                    writeIndexerLog "    高速化モジュールを使わずにまとめました（${shown}）: $($result.NativeReason)"
                }
            }
            foreach ($name in $result.Requeued) { $requeued.Add($(if ($rel) { "${rel}\$name" } else { $name })) }
            foreach ($drop in $result.Dropped) {
                writeIndexerLog (getContentIndexDroppedText $(if ($rel) { "${rel}\$($drop.File)" } else { $drop.File }) $drop.Count) "Yellow"
            }
        } catch {
            $reason = $_.Exception.Message
            $skipped.Add(@{ Rel = $rel; Stage = $stage; Reason = $reason })
            writeIndexerLog (getContentIndexPublishSkippedText $rel $stage $reason) "Yellow"
        }
    }
    return @{ Count = $published.Count; Skipped = $skipped.ToArray(); Published = $published.ToArray(); Requeued = $requeued.ToArray() }
}

# 高速化モジュール（DLL）を使わずにまとめたことをログに出したフォルダと理由（publishIndexFolders。1 回のインデックス作成で同じものを 1 行だけ出すため）。
# インデックス作成の始めに resetContentIndexFallbackLog で空にする
$script:contentIndexFallbackLogged = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)

function resetContentIndexFallbackLog {
    # 高速化モジュール（DLL）を使わずにまとめたことの記録を空にする（インデックス作成の始めに呼ぶ）
    $script:contentIndexFallbackLogged.Clear()
}


function getCachedContentIndexPlaces {
    # 検索のキャッシュ（newTsvTextCache）の 1 件の、場所の一覧を返す。C# の部品で照合したときは場所の一覧を入れない（形は入れる前に確かめてある）ので、
    # 無ければここで読み、キャッシュに入れて次から使い回す
    param (
        [object[]]$entry
    )

    if ($null -eq $entry[3]) {
        $entry[3] = readContentIndexPlaces $entry[2]
    }
    return , $entry[3]
}


function getCachedContentIndexPlaces {
    # 検索のキャッシュ（newTsvTextCache）の 1 件の、場所の一覧を返す。C# の部品で照合したときは場所の一覧を入れない（形は入れる前に確かめてある）ので、
    # 無ければここで読み、キャッシュに入れて次から使い回す
    param (
        [object[]]$entry
    )

    if ($null -eq $entry[3]) {
        $entry[3] = readContentIndexPlaces $entry[2]
    }
    return , $entry[3]
}


function readContentIndexLines {
    # 本文インデックスのファイルの中の、元のファイル book・場所 location の firstLine 行目から count 行を返す（画面の選択行のプレビュー。
    # 行の数え方は検索と同じ）。戻り値は @{ Rows = @{ LineNumber; Line } の配列; End = 頼んだ数より少なく返ったか（場所の終わりまで読んだ）; Marks = 更新した控え }。
    # cache（検索のキャッシュ）に同じ本文インデックスのファイルの内容があれば、ファイルを読み直さない。読めない・見つからなければ Rows は空・End は $true。
    #
    # marks は、繰り返し読むときに先頭から読み飛ばさないための控え（@{ Path; Ticks; Size; Places; Checkpoints }。
    # ファイルのパス・更新日時・大きさが同じ間だけ使う）。呼び出し側が引数で渡し、戻り値の Marks で受け取る
    # （読み足しは別の runspace で動くため、$script: には置かない。渡された控えは書き換えず、新しいものを返す）。
    # Places は場所の一覧、Checkpoints は場所ごと（Book と Location をタブでつないだ名前。序数の比べの newNameTable）の、200 行ごとの行の先頭の位置（行の番号 → 文字の位置）
    param (
        [string]$path,
        [string]$book,
        [string]$location,
        [int]$firstLine,
        [int]$count,
        $cache = $null,
        $marks = $null
    )

    $first = [Math]::Max(1, $firstLine)
    $last = $first + $count - 1
    if ($count -le 0) { return @{ Rows = @(); End = $false; Marks = $marks } }
    $nothing = @{ Rows = @(); End = $true; Marks = $marks }
    $text = $null
    $places = $null
    $longPath = toLongPath $path
    $entry = $null
    if ($null -ne $cache -and $cache.Texts.TryGetValue($longPath, [ref]$entry) -and $entry.Count -ge 4) {
        $info = [System.IO.FileInfo]::new($longPath)
        if ($info.Exists -and $entry[0] -eq $info.LastWriteTimeUtc.Ticks -and $entry[1] -eq $info.Length) {
            $text = $entry[2]
            $places = getCachedContentIndexPlaces $entry
        }
    }
    $isRange = $false
    $newMarks = $marks
    $checkpoints = $null
    $allCheckpoints = $null
    $placeKey = "$book`t$location"
    try {
        if ($null -eq $text) {
            # キャッシュに無いときは、ファイルの全体を文字列にしない。控えがあれば、その場所の目当ての行の手前の位置から必要な行までだけを読む
            # （続けて読むたびに、全体を読み直さず、場所の先頭からも読み飛ばさない）
            $info = [System.IO.FileInfo]::new($longPath)
            if (!$info.Exists) { return $nothing }
            if ($null -ne $marks -and (testSameName $marks.Path $longPath) -and $marks.Ticks -eq $info.LastWriteTimeUtc.Ticks -and $marks.Size -eq $info.Length) {
                $places = $marks.Places
                $allCheckpoints = $(if ($null -ne $marks.Checkpoints) { $marks.Checkpoints.Clone() } else { newNameTable })
                $found = $false
                foreach ($place in $places) {
                    if (!(testSameName $place.Book $book) -or !(testSameName $place.Location $location)) { continue }
                    $found = $true
                    # 位置は場所ごとに控える（行の番号が同じでも、別の場所の位置は使わない）
                    $checkpoints = $(if ($allCheckpoints.ContainsKey($placeKey)) { $allCheckpoints[$placeKey].Clone() } else { @{} })
                    $allCheckpoints[$placeKey] = $checkpoints
                    $base = 1
                    $startPosition = $place.Start
                    foreach ($key in $checkpoints.Keys) {
                        if ($key -le $first -and $key -gt $base) { $base = $key; $startPosition = $checkpoints[$key] }
                    }
                    $text = readContentIndexRange $path $startPosition $place.End ($first - $base + 1) ($last - $base + 1) $base $checkpoints
                    break
                }
                # 控えが今のファイルのものなら、無い場所はファイルを読まずに空
                if (!$found) { return $nothing }
                if ($null -ne $text) {
                    # 読んでいる間にファイルが置き換わっていたら、古い位置で読んだ行は使わず、全体を読み直す
                    $again = [System.IO.FileInfo]::new($longPath)
                    if ($again.Exists -and $again.LastWriteTimeUtc.Ticks -eq $info.LastWriteTimeUtc.Ticks -and $again.Length -eq $info.Length) { $isRange = $true } else { $text = $null }
                }
            }
            if ($null -eq $text) {
                $text = readContentIndexText $path
                $places = readContentIndexPlaces $text
                $allCheckpoints = newNameTable
                $allCheckpoints[$placeKey] = ($checkpoints = @{})
            }
            $newMarks = @{ Path = $longPath; Ticks = $info.LastWriteTimeUtc.Ticks; Size = $info.Length; Places = $places; Checkpoints = $allCheckpoints }
        }
    } catch [System.IO.IOException] {
        return $nothing
    } catch [System.UnauthorizedAccessException] {
        return $nothing
    }
    $rows = New-Object System.Collections.Generic.List[psobject]
    $isTextBook = (getContentIndexFileKind $book) -eq "テキスト"
    foreach ($place in $places) {
        if (!(testSameName $place.Book $book) -or !(testSameName $place.Location $location)) { continue }
        # 範囲だけ読んだときは、text の先頭が $first 行目の先頭
        $number = if ($isRange) { $first - 1 } else { 0 }
        $placeEnd = if ($isRange) { $text.Length } else { [Math]::Min($place.End, $text.Length) }
        $pos = if ($isRange) { 0 } else { $place.Start }
        # ファイルの全体を読んだときは、通った 200 行ごとの行の先頭を控える（範囲を読んだときは readContentIndexRange が控える）
        $record = !$isRange -and $null -ne $checkpoints
        while ($pos -lt $placeEnd) {
            $n = $text.IndexOf([char]10, $pos, $placeEnd - $pos)
            if ($n -lt 0) { $n = $placeEnd }
            $number++
            if ($record -and $number -gt 1 -and ($number - 1) % 200 -eq 0) { $checkpoints[$number] = $pos }
            if ($number -gt $last) { break }
            if ($number -ge $first) {
                $line = $text.Substring($pos, $n - $pos)
                if ($isTextBook) {
                    # 前後の行はどこが一致したかが分からないため、先頭から切る
                    $line = truncateHitLine $line -1
                }
                $rows.Add([pscustomobject]@{ LineNumber = $number; Line = $line })
            }
            $pos = $n + 1
        }
        break
    }
    return @{ Rows = $rows.ToArray(); End = ($rows.Count -lt $count); Marks = $newMarks }
}


function readContentIndexHeadPlace {
    # 本文インデックスのファイルの先頭の chars 文字だけを読み、@{ Split（分けた塊のファイル（版 3）か）; Place（最初の場所。readContentIndexPlaces の 1 件。無ければ $null） } を返す。
    # 分けた場所は、続きの塊のファイルでも、その場所がファイルの最初にある（splitContentIndexBookBlock は、1 つの塊に入らない場所を新しい塊の頭から始める）ので、先頭だけで分かる。
    # 読めない・形が崩れているときは $null
    param (
        [string]$path,
        [int]$chars = 8192
    )

    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    try {
        $stream = [System.IO.FileStream]::new((toLongPath $path), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
        try {
            $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::Unicode, $true)
            $buffer = New-Object char[] $chars
            $head = [string]::new($buffer, 0, $reader.Read($buffer, 0, $chars))
        } finally {
            $stream.Dispose()
        }
        if ((getContentIndexTextVersion $head) -ne ${contentIndexSplitVersion}) {
            return @{ Split = $false; Place = $null }
        }
        $places = readContentIndexPlaces $head
        # 開いてよい名前でない元のファイルの場所は場所の一覧に入らないので、一覧の最初が塊の頭の場所とは限らない。
        # 最初の場所より前に場所の名前の行がほかにもあれば（頭の場所が一覧に無い）、最初の場所は無いものにする
        $place = $null
        if ($places.Count -gt 0) {
            $heads = [regex]::Matches($head.Substring(0, [Math]::Min($places[0].Start, $head.Length)), "(?m)^$([regex]::Escape(${contentIndexMark})) (?:$((${contentIndexPlaceKeys} | ForEach-Object { [regex]::Escape($_) }) -join '|'))=").Count
            if ($heads -eq 1) { $place = $places[0] }
        }
        return @{ Split = $true; Place = $place }
    } catch {
        return $null
    }
}


function getContentIndexSplitChain {
    # 分けた塊のファイル path にある場所（book・location）の、すべての塊のファイル（同じフォルダ・同じ拡張子）を、@{ Path; FirstLine（その塊の最初の行が、場所の何行目か） } の
    # 並びで、FirstLine の順に返す。path の先頭の場所（head.Place）が book・location でなければ、その場所は path だけにある（分けた場所は塊の頭から始まる）ので、path 1 つ
    param (
        [string]$path,
        [string]$book,
        [string]$location,
        $head
    )

    $chain = New-Object System.Collections.Generic.List[hashtable]
    $place = $head.Place
    if ($null -eq $place -or !(testSameName $place.Book $book) -or !(testSameName $place.Location $location)) {
        $chain.Add(@{ Path = $path; FirstLine = 1 })
        return , $chain
    }
    $chain.Add(@{ Path = $path; FirstLine = $place.FirstLine })
    $dir = [System.IO.Path]::GetDirectoryName($path)
    $own = [System.IO.Path]::GetFileName($path)
    $info = readContentIndexFileName $own
    foreach ($file in [System.IO.Directory]::GetFiles((toLongPath $dir), ${contentIndexFilePattern})) {
        $leaf = [System.IO.Path]::GetFileName($file)
        $other = readContentIndexFileName $leaf
        if ((testSameName $leaf $own) -or $null -eq $other -or $null -eq $info -or $other.Extension -ne $info.Extension) { continue }
        $side = readContentIndexHeadPlace (Join-Path $dir $leaf)
        if ($null -ne $side -and $side.Split -and $null -ne $side.Place -and (testSameName $side.Place.Book $book) -and (testSameName $side.Place.Location $location)) {
            $chain.Add(@{ Path = (Join-Path $dir $leaf); FirstLine = $side.Place.FirstLine })
        }
    }
    return , @($chain | Sort-Object { $_.FirstLine })
}


function readContentIndexLinesAcrossParts {
    # readContentIndexLines と同じ（本文インデックスのファイル path の中の、元のファイル book・場所 location の firstLine 行目から count 行を返す）だが、
    # 1 つの場所が複数の塊のファイル（版 3。splitContentIndexBookBlock）に分かれているときは、前の塊・続きの塊のファイルも読み、
    # 行の番号は場所の中の通しの番号（検索の結果の行番号と同じ）で返す。分けたファイルでなければ readContentIndexLines をそのまま呼ぶ
    # 戻り値は readContentIndexLines と同じ形。Marks は最後に読んだ 1 つのファイルのものだけ（画面は控えを 1 つだけ持つため）。
    # 塊の切れ目をまたいだ直後の読みは、控えのパスが合わず、その塊のファイル（約 4MB）を読み直す。読むのは切れ目をまたぐときだけで、
    # 同じ塊の中を続けて読むときは控えが効く
    param (
        [string]$path,
        [string]$book,
        [string]$location,
        [int]$firstLine,
        [int]$count,
        $cache = $null,
        $marks = $null
    )

    $head = readContentIndexHeadPlace $path
    if ($null -eq $head -or !$head.Split -or $count -le 0) {
        return readContentIndexLines $path $book $location $firstLine $count $cache $marks
    }
    $first = [Math]::Max(1, $firstLine)
    $last = $first + $count - 1
    $chain = getContentIndexSplitChain $path $book $location $head
    $rows = New-Object System.Collections.Generic.List[psobject]
    $newMarks = $marks
    for ($i = 0; $i -lt $chain.Count; $i++) {
        $offset = $chain[$i].FirstLine - 1
        $nextFirst = if ($i + 1 -lt $chain.Count) { $chain[$i + 1].FirstLine } else { [int]::MaxValue }
        # 頼まれた行より後ろから始まる塊・頼まれた行より前で終わる塊は読まない
        if ($chain[$i].FirstLine -gt $last -or $nextFirst -le $first) { continue }
        $localFirst = [Math]::Max(1, $first - $offset)
        $result = readContentIndexLines $chain[$i].Path $book $location $localFirst ($last - $offset - $localFirst + 1) $cache $newMarks
        $newMarks = $result.Marks
        foreach ($row in $result.Rows) {
            $rows.Add([pscustomobject]@{ LineNumber = $row.LineNumber + $offset; Line = $row.Line })
        }
    }
    return @{ Rows = $rows.ToArray(); End = ($rows.Count -lt $count); Marks = $newMarks }
}


function findContentIndexBookHead {
    # 元のファイル book の最初の場所（その場所の 1 行目がある所）を、本文インデックスのファイルから探す（ファイル名検索の行のプレビュー）。
    # 探すのは root\relDir の、book の拡張子の本文インデックスのファイルだけ（番号の順）。cache（検索のキャッシュ）に内容があれば、ファイルを読み直さない。
    # 見つかれば @{ Path（本文インデックスのファイル）; Location（場所の名前） }、無ければ $null（本文インデックスに入っていない＝検索できる文字が無い）。
    # 読めないときは例外のまま投げる
    param (
        [string]$root,
        [string]$relDir,
        [string]$book,
        $cache = $null
    )

    $dir = if ($relDir) { Join-Path $root.TrimEnd("\") $relDir } else { $root.TrimEnd("\") }
    $longDir = toLongPath $dir
    $extension = getContentIndexExtension $book
    if (!$extension -or ![System.IO.Directory]::Exists($longDir)) { return $null }
    $files = New-Object System.Collections.Generic.List[hashtable]
    foreach ($file in [System.IO.Directory]::GetFiles($longDir, ${contentIndexFilePattern})) {
        $name = readContentIndexFileName ([System.IO.Path]::GetFileName($file))
        if ($null -ne $name -and [string]::Equals($name.Extension, $extension, [System.StringComparison]::Ordinal)) { $files.Add(@{ Path = $file; Part = $name.Part }) }
    }
    foreach ($file in @($files | Sort-Object { $_.Part })) {
        $places = $null
        $entry = $null
        if ($null -ne $cache -and $cache.Texts.TryGetValue($file.Path, [ref]$entry) -and $entry.Count -ge 4) {
            $info = [System.IO.FileInfo]::new($file.Path)
            if ($entry[0] -eq $info.LastWriteTimeUtc.Ticks -and $entry[1] -eq $info.Length) { $places = getCachedContentIndexPlaces $entry }
        }
        if ($null -eq $places) { $places = readContentIndexPlaces (readContentIndexText $file.Path) }
        foreach ($place in $places) {
            if ((testSameName $place.Book $book) -and $place.FirstLine -eq 1) {
                return @{ Path = (fromLongPath $file.Path); Location = $place.Location }
            }
        }
    }
    return $null
}


function readContentIndexBookNamesStreaming {
    # 本文インデックスのファイル（UTF-16LE）に入っている元のファイルの相対パス（「ファイル名=」の行の値）を、先頭から順に配列で返す。
    # 大きすぎて丸ごとは読み込めないファイルのために、文字単位で区切り読みし、メモリには 1 行ぶんの上限（maxLineChars）までしか持たない。
    # 上限を超える行は改行まで読み捨てる（StreamReader.ReadLine は長い行を丸ごと読むので使わない）。読めなければ空の配列
    param (
        [string]$path,
        [int]$maxLineChars = 32768
    )

    $names = New-Object System.Collections.Generic.List[string]
    $pattern = [regex]::new("^$([regex]::Escape((getContentIndexBookHeadPrefix)))([^\r\n]*)", [System.Text.RegularExpressions.RegexOptions]::Multiline)
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    try {
        $stream = [System.IO.FileStream]::new((toLongPath $path), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    } catch [System.IO.IOException] {
        return , @()
    } catch [System.UnauthorizedAccessException] {
        return , @()
    }
    try {
        $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::Unicode, $true)
        $buffer = New-Object char[] 65536
        $carry = ""
        $discarding = $false
        while ($true) {
            $got = $reader.Read($buffer, 0, $buffer.Length)
            if ($got -le 0) { break }
            $text = $carry + [string]::new($buffer, 0, $got)
            if ($discarding) {
                # 上限を超えた行の続きは、改行まで捨てる
                $newline = $text.IndexOf([char]10)
                if ($newline -lt 0) { $carry = ""; continue }
                $text = $text.Substring($newline + 1)
                $discarding = $false
            }
            $last = $text.LastIndexOf([char]10)
            if ($last -lt 0) {
                $carry = $text
                $complete = ""
            } else {
                $complete = $text.Substring(0, $last + 1)
                $carry = $text.Substring($last + 1)
            }
            foreach ($match in $pattern.Matches($complete)) {
                if ($match.Length -le $maxLineChars) {
                    $names.Add((decodeContentIndexValue $match.Groups[1].Value))
                }
            }
            if ($carry.Length -gt $maxLineChars) {
                $carry = ""
                $discarding = $true
            }
        }
        # 最後の行に改行が無いとき
        if (!$discarding -and $carry.Length -gt 0) {
            $match = $pattern.Match($carry)
            if ($match.Success -and $match.Length -le $maxLineChars) {
                $names.Add((decodeContentIndexValue $match.Groups[1].Value))
            }
        }
    } finally {
        $stream.Dispose()
    }
    return , $names.ToArray()
}
