# gram 索引（gram_index.ps1・gram_index_store.ps1）で絞った、照合する本文インデックスのファイルを集める（状態層）。
# 集めた本文インデックスのファイルは、今までどおり searchContentIndex で照合する。結果（行・行番号・順番）は、すべてを照合したときと同じになる:
#   検索語を含むファイルには、検索語のすべての 2-gram が必ず入っているため、含まないと分かったファイルだけを外す。
#   索引が無い・読めない・壊れている、ファイルが索引より新しい（更新日時か大きさが違う）・索引に載っていないものは、必ず照合する。

function getGramContentIndexFiles {
    # 照合する本文インデックスのファイルを、getContentIndexFiles と同じ形（@{ Folders; ContentIndexFiles }）に Gram（@{ Total; Candidates; Records（行まで引いた区画の候補の記録の数の合計。どの区画も行まで引かなければ $null）; Ranged（候補の行だけを途中から読むファイルの数） }）と All（gram 索引で絞る前の、列挙したすべての本文インデックスのファイル。前の結果の使い回しが、インデックスが変わっていないことを確かめるのに使う）を足して返す。
    # 行まで引けた区画で決まったファイルは、列挙した要素の写しに Range（候補の行だけを本文の途中から読む道しるべ。C# の RecordRange）を足して入れる
    # （照合の searchContentIndexFiles が、そのファイルを頭から読まずに候補の行だけを読む。列挙した要素そのもの（All）は書き換えない）。
    # 絞り込みを使えないとき（検索語から作った絞りの条件（newSearchFilter）で今の索引が絞れない。2-gram を作れない語など・gram 索引の置き場が無い）と、1 つも外せず候補の行も分からなかったときは $null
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

    $groups = groupGramContentIndexFiles $all $indexRootPath
    $dropped = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $ranges = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
    # 行まで引く C# の部品（無ければ文書まで。区画ごとに決める）と、行まで引いた区画の候補の記録の数の合計（どの区画も行まで引かなければ $null）
    $core = getNativeCore
    $records = $null
    foreach ($name in $groups.Keys) {
        if ($null -ne $stopSignal -and $stopSignal.Stop) { return $null }
        $narrowed = dropGramIndexFiles "$($gramRoot.TrimEnd('\'))\$name" $groups[$name] $filter $segmentCache $core $dropped $ranges
        if ($null -ne $narrowed) { $records = [long]$records + $narrowed }
    }

    if ($null -ne $stopSignal -and $stopSignal.Stop) { return $null }
    $files = New-Object System.Collections.Generic.List[hashtable]
    foreach ($item in $all) {
        if ($dropped.Contains([string]$item.Path)) {
            continue
        }
        $range = $null
        if ($ranges.TryGetValue([string]$item.Path, [ref]$range)) {
            $item = $item.Clone()
            $item.Range = $range
        }
        $files.Add($item)
    }
    if ($dropped.Count -eq 0 -and $ranges.Count -eq 0) {
        # 1 つも外せず、候補の行も分からなかった（索引が無い・古い・どのファイルも語を含みうる）。絞れていないので、$null を返し、呼び出し側が全部のファイルを照合する
        return $null
    }
    $index.ContentIndexFiles = $files.ToArray()
    $index.Gram = @{ Total = $all.Count; Candidates = $files.Count; Records = $records; Ranged = $ranges.Count }; $index.All = $all
    return $index
}

function groupGramContentIndexFiles {
    # 列挙した本文インデックスのファイル（all）のうち、本文インデックスの置き場 indexRootPath の中のものを、インデックス名ごとに分ける
    # （インデックス名 → List。別の場所のインデックスは絞らないので入れない）
    param (
        [object[]]$all,
        [string]$indexRootPath
    )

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
    return , $groups
}

function dropGramIndexFiles {
    # インデックス名のフォルダ dir の gram 索引で、そのインデックスのファイル（items）のうち絞りの条件 filter を満たさないもののパスを dropped に足す。
    # 区画ごとに、C# の部品 core があり行まで引ける区画は同じ記録が全部の節を満たす文書だけを、ほかは文書の一覧で全部の節を満たす文書だけを候補にする
    # （getGramQueryCandidates）。索引が無い・読めないときは何も足さない（すべて照合する）。
    # 行まで引いた区画の候補の記録の数の合計を返す（どの区画も行まで引かなかったときは $null。古い区画に残った文書も数える目安）。
    # 照合するファイルのうち、行まで引けた区画で決まり、候補の行だけを途中から読めるもの（getGramRecordRanges）は、パス → 道しるべを ranges に足す
    param (
        [string]$dir,
        $items,
        $filter,
        $segmentCache,
        $core,
        $dropped,
        $ranges = $null
    )

    $segments = New-Object System.Collections.Generic.List[object]
    $records = $null
    try {
        if (!(openGramIndexSegments $dir $segments $segmentCache)) {
            return $null
        }
        foreach ($segment in $segments) {
            $segment.Candidates = getGramQueryCandidates $segment $filter $core
            if ($null -ne $segment.Records) { $records = [long]$records + $segment.Records }
        }
        $selected = selectGramFiles $items.ToArray() $segments.ToArray()
        $keptPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        # 道しるべを持つ区画が無ければ（C# の部品が無い・行まで引けなかった）、ファイルごとに道しるべを探さない（ファイルの数だけ関数を呼ぶ手間を省く）
        $ranged = $false
        if ($null -ne $ranges) { foreach ($segment in $segments) { if ($null -ne $segment.Ranges) { $ranged = $true } } }
        for ($i = 0; $i -lt $selected.Files.Count; $i++) {
            [void]$keptPaths.Add([string]$selected.Files[$i].Path)
            if (!$ranged) { continue }
            $range = getSelectedGramRange $segments $selected $i
            if ($null -ne $range) { $ranges[[string]$selected.Files[$i].Path] = $range }
        }
        foreach ($item in $items) {
            if (!$keptPaths.Contains([string]$item.Path)) {
                [void]$dropped.Add([string]$item.Path)
            }
        }
        return $records
    } catch {
        # 読めなかったインデックスは絞らない（すべて照合する）。途中まで足したものは無い（足すのは最後）
        return $null
    } finally {
        # 入れ物に入れた区画も、ファイルは検索ごとに閉じる（開いたままにすると、ワークスペースの移動・インデックスの削除・まとめ直しで消す区画を妨げる）
        closeGramSegments $segments.ToArray()
        # 道しるべは ranges に写したので、入れ物に残る区画から外す（次の検索まで持ち続けない）
        foreach ($segment in $segments) { $segment.Ranges = $null }
    }
}

function getSelectedGramRange {
    # selectGramFiles の答え selected の i 番目のファイルの、候補の行だけを途中から読む道しるべ（そのファイルを決めた区画の Ranges。getGramQueryCandidates）。
    # 区画で決まらなかった・その区画を行まで引かなかった・道しるべの無いファイルは $null（頭から全部読む）
    param (
        $segments,
        $selected,
        [int]$i
    )

    $decided = $selected.Segments[$i]
    if ($decided -lt 0 -or $null -eq $segments[$decided].Ranges) {
        return $null
    }
    $range = $null
    if ($segments[$decided].Ranges.TryGetValue([int]$selected.Positions[$i], [ref]$range)) {
        return $range
    }
    return $null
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
