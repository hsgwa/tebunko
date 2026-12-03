# gram 索引（gram_index.ps1・gram_index_store.ps1）で絞った、照合する本文インデックスのファイルを集める（状態層）。
# 集めた本文インデックスのファイルは、今までどおり searchContentIndex で照合する。結果（行・行番号・順番）は、すべてを照合したときと同じになる:
#   検索語を含むファイルには、検索語のすべての 2-gram が必ず入っているため、含まないと分かったファイルだけを外す。
#   索引が無い・読めない・壊れている、ファイルが索引より新しい（更新日時か大きさが違う）・索引に載っていないものは、必ず照合する。

function getGramContentIndexFiles {
    # 照合する本文インデックスのファイルを、getContentIndexFiles と同じ形（@{ Folders; ContentIndexFiles }）に Gram（@{ Total; Candidates }）と All（gram 索引で絞る前の、列挙したすべての本文インデックスのファイル。前の結果の使い回しが、インデックスが変わっていないことを確かめるのに使う）を足して返す。
    # 絞り込みを使えないとき（検索語から作った絞りの条件（newSearchFilter）で今の索引が絞れない。2-gram を作れない語など・gram 索引の置き場が無い）と、1 つも外せなかったときは $null
    # （呼び出し側が getContentIndexFiles ですべての本文インデックスのファイルを集める）。
    #   simpleMatch: 文字どおりに探すか（正規表現のときは、式から必ず含まれる文字を取り出して絞る）
    #   folders    : getContentIndexFiles と同じ（文字列、または @{ Root; RelPath; Recurse }）
    #   stopSignal : Stop を持つもの（検索の要求。$null は止めない）。Stop が立ったら、フォルダの列挙とインデックス名ごとの絞り込みの切れ目で止め、$null を返す（呼び出し側が Stop を見て終える）
    #   segmentCache: 開いた区画の入れ物（newGramSegmentCache。検索の司令が 1 つ持つ）。渡すと、前の検索で開いた区画の読んだ中身を使い回す。$null は検索のたびに開き直す
    param (
        [string]$word,
        [bool]$simpleMatch,
        [object[]]$folders,
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir,
        [scriptblock]$onProgress = $null,
        $stopSignal = $null,
        $segmentCache = $null,
        # @{ Index = $null } を渡すと、列挙した結果（getContentIndexFiles の形）を Index に入れる（絞れずに $null を返したとき、呼び出し側が列挙をやり直さない）
        $enumerated = $null
    )

    $filter = newSearchFilter $word $simpleMatch
    if (!(testGramFilterUsable $filter) -or ![System.IO.Directory]::Exists((toLongPath $gramRoot))) {
        return $null
    }
    if ($null -ne $segmentCache) {
        useGramSegmentCacheRoot $segmentCache $gramRoot
    }
    $index = getContentIndexFiles $folders $onProgress $stopSignal
    if ($null -ne $enumerated) { $enumerated.Index = @{ Folders = $index.Folders; ContentIndexFiles = $index.ContentIndexFiles } }
    $all = $index.ContentIndexFiles
    # 列挙の Root（resolveContentIndexRoot）と同じ形にして比べる
    $indexRootPath = resolveContentIndexRoot $indexRoot
    if ($null -eq $indexRootPath) { $indexRootPath = $indexRoot.TrimEnd("\") }

    # インデックス名ごとに分ける（別の場所のインデックスは絞らない）
    $groups = New-Object 'System.Collections.Generic.Dictionary[string,System.Collections.Generic.List[object]]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $all) {
        if (!([string]$item.Root).Equals($indexRootPath, [System.StringComparison]::OrdinalIgnoreCase)) {
            continue
        }
        $separator = ([string]$item.RelPath).IndexOf("\")
        if ($separator -lt 1) {
            continue
        }
        $name = ([string]$item.RelPath).Substring(0, $separator)
        if (!$groups.ContainsKey($name)) {
            $groups[$name] = New-Object 'System.Collections.Generic.List[object]'
        }
        $groups[$name].Add($item)
    }

    $dropped = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($name in $groups.Keys) {
        if ($null -ne $stopSignal -and $stopSignal.Stop) { return $null }
        $segments = New-Object System.Collections.Generic.List[object]
        try {
            if (!(openGramIndexSegments "$($gramRoot.TrimEnd('\'))\$name" $segments $segmentCache)) {
                continue
            }
            foreach ($segment in $segments) {
                $segment.Candidates = getGramFilterCandidates $segment $filter
            }
            $selected = selectGramFiles $groups[$name].ToArray() $segments.ToArray()
            $keptPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            foreach ($item in $selected.Files) {
                [void]$keptPaths.Add([string]$item.Path)
            }
            foreach ($item in $groups[$name]) {
                if (!$keptPaths.Contains([string]$item.Path)) {
                    [void]$dropped.Add([string]$item.Path)
                }
            }
        } catch {
            # 読めなかったインデックスは絞らない（すべて照合する）
        } finally {
            # 入れ物に入れた区画も、ファイルは検索ごとに閉じる（開いたままにすると、ワークスペースの移動・インデックスの削除・まとめ直しで消す区画を妨げる）
            closeGramSegments $segments.ToArray()
        }
    }

    if ($null -ne $stopSignal -and $stopSignal.Stop) { return $null }
    $files = New-Object System.Collections.Generic.List[hashtable]
    foreach ($item in $all) {
        if (!$dropped.Contains([string]$item.Path)) {
            $files.Add($item)
        }
    }
    if ($dropped.Count -eq 0) {
        # 1 つも外せなかった（索引が無い・古い・どのファイルも語を含みうる）。絞れていないので、$null を返し、呼び出し側が全部のファイルを照合する
        return $null
    }
    $index.ContentIndexFiles = $files.ToArray()
    $index.Gram = @{ Total = $all.Count; Candidates = $files.Count }; $index.All = $all
    return $index
}

function openGramIndexSegments {
    # インデックス名のフォルダ dir の目録に載った区画を、新しい順に開いて segments（List）に足す。
    # 目録が無い・読めない・空、または開けない区画があれば $false（そのインデックスは絞らない。開いた分は呼び出し側が閉じる）。
    # segmentCache（newGramSegmentCache。$null 可）を渡すと、読んだ中身を使い回し、目録から外れた区画（まとめ直し・消したインデックス）を入れ物からも外す
    param (
        [string]$dir,
        $segments,
        $segmentCache = $null
    )

    $toc = readGramToc $dir
    if ($null -ne $segmentCache) {
        removeStaleGramSegments $segmentCache $dir $toc
    }
    if ($null -eq $toc -or $toc.Segments.Count -eq 0) {
        return $false
    }
    for ($i = $toc.Segments.Count - 1; $i -ge 0; $i--) {
        $name = $toc.Segments[$i].Name
        $segment = if ($null -ne $segmentCache) { openCachedGramSegment $segmentCache $dir $name $toc.Segments[$i].Length } else { openGramSegment "$dir\$name" $toc.Segments[$i].Length }
        if ($null -eq $segment) {
            return $false
        }
        $segments.Add($segment)
    }
    return $true
}

function newGramSegmentCache {
    # 開いた区画の入れ物を作る（検索の司令が 1 つ持ち、getGramContentIndexFiles に渡す）。
    #   Root   : 入れ物の中身の gram 索引の置き場（ワークスペースを切り替えて置き場が変わったら、中身を捨てる）
    #   Entries: インデックス名のフォルダ → （区画の名前 → @{ Segment（openGramSegment の結果）; Length（目録の長さ）; Ticks（ファイルの更新日時。UTC の Ticks）; Size（ファイルの大きさ） }）
    # ファイルのハンドルは持ち続けない。持つのは、区画の読んだ中身（見出し・名前の表・更新日時と大きさの表）だけ
    return @{
        Root    = ""
        Entries = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    }
}

function useGramSegmentCacheRoot {
    # 入れ物を gram 索引の置き場 gramRoot で使う。前と違う置き場なら、中身を捨てる
    param (
        $cache,
        [string]$gramRoot
    )

    $root = $gramRoot.TrimEnd("\")
    if (!([string]$cache.Root).Equals($root, [System.StringComparison]::OrdinalIgnoreCase)) {
        $cache.Entries.Clear()
        $cache.Root = $root
    }
}

function getGramSegmentCacheOf {
    # 入れ物の、インデックス名のフォルダ dir の分（区画の名前 → 中身）。無ければ作る
    param (
        $cache,
        [string]$dir
    )

    $key = $dir.TrimEnd("\")
    $entries = $null
    if (!$cache.Entries.TryGetValue($key, [ref]$entries)) {
        $entries = New-Object 'System.Collections.Generic.Dictionary[string,hashtable]' ([System.StringComparer]::OrdinalIgnoreCase)
        $cache.Entries[$key] = $entries
    }
    return , $entries
}

function removeStaleGramSegments {
    # 入れ物から、インデックス名のフォルダ dir の区画のうち、目録 toc（readGramToc。$null は目録が無い・読めない）に無いものを外す。
    # 見るのは dir の分だけ（ほかのインデックスの分はなめない）
    param (
        $cache,
        [string]$dir,
        $toc
    )

    $entries = $null
    if (!$cache.Entries.TryGetValue($dir.TrimEnd("\"), [ref]$entries)) {
        return
    }
    $keep = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    if ($null -ne $toc) {
        foreach ($segment in $toc.Segments) { [void]$keep.Add([string]$segment.Name) }
    }
    foreach ($name in @($entries.Keys)) {
        if (!$keep.Contains($name)) {
            [void]$entries.Remove($name)
        }
    }
}

function openCachedGramSegment {
    # インデックス名のフォルダ dir の区画 name を開く（openGramSegment と同じ形を返す。無い・読めない・壊れているときは $null）。
    # 入れ物に、目録の長さ・ファイルの更新日時・大きさが同じ区画があれば、見出し・名前の表・更新日時と大きさの表を読み直さず、ファイルだけを開き直して使う
    # （区画は書き終えてから名前を付けるので、同じ名前・同じ更新日時・同じ大きさなら中身も同じ）。
    # 無ければ openGramSegment で開いて入れる。開いたファイルは、呼び出し側が closeGramSegments で閉じる
    param (
        $cache,
        [string]$dir,
        [string]$name,
        [long]$tocLength
    )

    $path = "$($dir.TrimEnd('\'))\$name"
    $entries = getGramSegmentCacheOf $cache $dir
    try {
        $info = [System.IO.FileInfo]::new((toLongPath $path))
        $exists = $info.Exists
    } catch {
        $exists = $false
    }
    $entry = $null
    if ($entries.TryGetValue($name, [ref]$entry)) {
        if ($exists -and $entry.Length -eq $tocLength -and $entry.Ticks -eq $info.LastWriteTimeUtc.Ticks -and $entry.Size -eq $info.Length) {
            $stream = $null
            try {
                $stream = openGramShared $path
                if ($stream.Length -eq $entry.Size) {
                    $entry.Segment.Stream = $stream
                    return $entry.Segment
                }
            } catch {
                # 開けなければ、入れ物から外して開き直す（下の openGramSegment が読めるかを決める）
                $stream = $null
            }
            if ($stream) { $stream.Dispose() }
        }
        [void]$entries.Remove($name)
    }
    if (!$exists) {
        return $null
    }
    $segment = openGramSegment $path $tocLength
    if ($null -ne $segment) {
        $entries[$name] = @{ Segment = $segment; Length = $tocLength; Ticks = $info.LastWriteTimeUtc.Ticks; Size = $info.Length }
    }
    return $segment
}

function getGramSegmentCacheItems {
    # 入れ物の中身を平らにした一覧（@{ Path（区画のパス）; Segment }。名前の順）。確かめ・記録に使う。呼び出し側は @() で受ける
    param (
        $cache
    )

    $items = New-Object System.Collections.Generic.List[hashtable]
    foreach ($dir in @($cache.Entries.Keys | Sort-Object)) {
        foreach ($name in @($cache.Entries[$dir].Keys | Sort-Object)) {
            $items.Add(@{ Path = "$dir\$name"; Segment = $cache.Entries[$dir][$name].Segment })
        }
    }
    return $items.ToArray()
}
