# gram 索引（gram_index.ps1・gram_index_store.ps1）で絞った、照合する本文インデックスのファイルを集める（状態層）。
# 集めた本文インデックスのファイルは、今までどおり searchContentIndex で照合する。結果（行・行番号・順番）は、すべてを照合したときと同じになる:
#   検索語を含むファイルには、検索語のすべての 2-gram が必ず入っているため、含まないと分かったファイルだけを外す。
#   索引が無い・読めない・壊れている、ファイルが索引より新しい（更新日時か大きさが違う）・索引に載っていないものは、必ず照合する。

function getGramContentIndexFiles {
    # 照合する本文インデックスのファイルを、getContentIndexFiles と同じ形（@{ Folders; ContentIndexFiles }）に Gram（@{ Total; Candidates }）と All（gram 索引で絞る前の、列挙したすべての本文インデックスのファイル。前の結果の使い回しが、インデックスが変わっていないことを確かめるのに使う）を足して返す。
    # 絞り込みを使えないとき（検索語（正規表現なら必ず含まれる文字）から 2-gram を作れない・gram 索引の置き場が無い）と、1 つも外せなかったときは $null
    # （呼び出し側が getContentIndexFiles ですべての本文インデックスのファイルを集める）。
    #   simpleMatch: 文字どおりに探すか（正規表現のときは、式から必ず含まれる文字を取り出して絞る）
    #   folders    : getContentIndexFiles と同じ（文字列、または @{ Root; RelPath; Recurse }）
    #   stopSignal : Stop を持つもの（検索の要求。$null は止めない）。Stop が立ったら、フォルダの列挙とインデックス名ごとの絞り込みの切れ目で止め、$null を返す（呼び出し側が Stop を見て終える）
    param (
        [string]$word,
        [bool]$simpleMatch,
        [object[]]$folders,
        [string]$indexRoot = $workspace.IndexDir,
        [string]$gramRoot = $workspace.GramDir,
        [scriptblock]$onProgress = $null,
        $stopSignal = $null
    )

    $grams = getSearchGramValues (getGramSearchText $word $simpleMatch)
    if (!(testGramIndexUsable $grams) -or ![System.IO.Directory]::Exists((toLongPath $gramRoot))) {
        return $null
    }
    $index = getContentIndexFiles $folders $onProgress $stopSignal
    $all = $index.ContentIndexFiles
    $indexRootPath = $indexRoot.TrimEnd("\")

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
            $dir = "$($gramRoot.TrimEnd('\'))\$name"
            $toc = readGramToc $dir
            if ($null -eq $toc -or $toc.Segments.Count -eq 0) {
                continue
            }
            $usable = $true
            for ($i = $toc.Segments.Count - 1; $i -ge 0; $i--) {
                $segment = openGramSegment "$dir\$($toc.Segments[$i].Name)" $toc.Segments[$i].Length
                if ($null -eq $segment) {
                    $usable = $false
                    break
                }
                $segments.Add($segment)
            }
            if (!$usable) {
                continue
            }
            foreach ($segment in $segments) {
                $segment.Candidates = getGramCandidates $segment $grams
            }
            $selected = selectGramFiles $groups[$name].ToArray() $segments.ToArray()
            attachGramPlaces $selected $segments.ToArray()
            addDroppedGramPaths $dropped $groups[$name] $selected.Files
        } catch {
            # 読めなかったインデックスは絞らない（すべて照合する）
        } finally {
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

function attachGramPlaces {
    # 残したファイルのうち、区画に今の状態で載っているもの（selected.Listed）に、区画の場所の一覧（GramPlaces = @{ Table; File }）を持たせる。
    # 照合が、本文インデックスのファイルの文字列から場所の一覧を作り直さずに、区画の一覧を使えるようにする（getGramFilePlaces）。
    # 場所の一覧の節が無い区画（前の版）・読めない区画のファイルには持たせない（今までどおり文字列から作る）
    param (
        $selected,
        [object[]]$segments
    )

    $tables = @{}
    foreach ($entry in $selected.Listed) {
        if (!$tables.ContainsKey($entry.Segment)) {
            $segment = $segments[$entry.Segment]
            $tables[$entry.Segment] = $(if (testGramSegmentCurrent $segment.Header) { readGramPlaceTable $segment } else { $null })
        }
        $table = $tables[$entry.Segment]
        if ($null -ne $table) {
            $entry.Item.GramPlaces = @{ Table = $table; File = $entry.Position }
        }
    }
}

function addDroppedGramPaths {
    # 照合から外したファイル（items のうち、残したもの kept に無いもの）のパスを dropped に足す
    param (
        $dropped,
        $items,
        $kept
    )

    $keptPaths = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $kept) {
        [void]$keptPaths.Add([string]$item.Path)
    }
    foreach ($item in $items) {
        if (!$keptPaths.Contains([string]$item.Path)) {
            [void]$dropped.Add([string]$item.Path)
        }
    }
}
