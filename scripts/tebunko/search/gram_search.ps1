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
    $groups = getGramIndexGroups $all $indexRoot
    # 文字どおりに探すとき（正規表現として不正な式も）は、位置の並びからも探す（位置の経路。使えない区画・語は、attachGramPlaces が外す）
    $classes = $(if ($simpleMatch -or !(isValidRegex $word)) { getGramPositionClasses $word } else { $null })
    $positionFiles = 0; $axisTotal = 0L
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
            $attached = attachGramPlaces $selected $segments.ToArray() $classes
            $positionFiles += $attached.Files; $axisTotal += $attached.AxisTotal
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
    if ($dropped.Count -eq 0 -and $positionFiles -eq 0) {
        # 1 つも外せず、位置の経路で照合するファイルも無かった（索引が無い・古い・どのファイルも語を含みうる）。絞れていないので、$null を返し、呼び出し側が全部のファイルを照合する
        return $null
    }
    $index.ContentIndexFiles = $files.ToArray()
    $index.Gram = @{ Total = $all.Count; Candidates = $files.Count; PositionFiles = $positionFiles; AxisTotal = $axisTotal }; $index.All = $all
    return $index
}

function getGramIndexGroups {
    # 列挙した本文インデックスのファイル（all）を、インデックス名ごとに分ける（別の場所のインデックスは絞らない）
    param (
        $all,
        [string]$indexRoot
    )

    $indexRootPath = $indexRoot.TrimEnd("\")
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
    return $groups
}

function getGramSegmentRoute {
    # 区画（開いたもの）で、語を位置の並びから探せるかを決める。classes は getGramPositionClasses（位置の経路を使わない語は $null）。
    # 使えるときは @{ Path; Plan（selectGramAxes の結果）; Dir（ファイルごとの塊の位置）; Blocks（ブロック表）; Table（場所の一覧の表）}、使えないときは $null。
    # 区画に組の表・位置の並びの節が無い（前の版・#332 の版）・節が壊れている・頻出の組だけの語・軸の位置が多すぎる（selectGramAxes が Full を返す）ときは使わない
    param (
        $segment,
        $classes
    )

    $header = $segment.Header
    if ($null -eq $classes -or !$header.Sections.ContainsKey(${gramSectionGramTable}) -or !$header.Sections.ContainsKey(${gramSectionPositions})) {
        return $null
    }
    $entries = @{}
    foreach ($class in $classes.Classes) {
        foreach ($pair in $class.Pairs) {
            $entry = findGramTableEntry $segment.Stream $header.Sections[${gramSectionGramTable}] ([uint32]$pair.Gram)
            if ($null -ne $entry) {
                $entries[[uint32]$pair.Gram] = $entry
            }
        }
    }
    $plan = selectGramAxes $classes.Classes $entries
    $dir = readGramPositionDir $segment.Stream $header.Sections[${gramSectionPositions}] $header.FileCount
    $blocks = readGramBlockTable $segment
    if ($plan.Mode -ne "Position" -or $null -eq $dir -or $null -eq $blocks) {
        return $null
    }
    return @{ Path = $segment.Path; Plan = $plan; Dir = $dir; Blocks = $blocks }
}

function attachGramPlaces {
    # 残したファイルのうち、区画に今の状態で載っているもの（selected.Listed）に、区画の場所の一覧（GramPlaces = @{ Table; Blocks; File }）を持たせる。
    # 照合が、本文インデックスのファイルの文字列から場所の一覧を作り直さずに、区画の一覧を使えるようにする（getGramFilePlaces）。
    # 場所の一覧の節が無い区画（前の版）・読めない区画のファイルには持たせない（今までどおり文字列から作る）。
    # 区画が位置の経路を使えるとき（getGramSegmentRoute）は、GramPositions = @{ Path; Plan; Blob（ファイルの塊の位置）} も持たせる。
    # @{ Files（位置の経路で照合するファイルの数）; AxisTotal（それらの区画の軸の位置の合計）} を返す
    param (
        $selected,
        [object[]]$segments,
        $classes = $null
    )

    $tables = @{}
    $routes = @{}
    $stats = @{ Files = 0; AxisTotal = 0L }
    foreach ($entry in $selected.Listed) {
        if (!$tables.ContainsKey($entry.Segment)) {
            $segment = $segments[$entry.Segment]
            $current = testGramSegmentCurrent $segment.Header
            $tables[$entry.Segment] = $(if ($current) { readGramPlaceTable $segment } else { $null })
            $routes[$entry.Segment] = $(if ($current -and $null -ne $tables[$entry.Segment]) { getGramSegmentRoute $segment $classes } else { $null })
        }
        $table = $tables[$entry.Segment]
        if ($null -eq $table) {
            continue
        }
        $route = $routes[$entry.Segment]
        $entry.Item.GramPlaces = @{ Table = $table; Blocks = $(if ($route) { $route.Blocks } else { $null }); File = $entry.Position }
        if ($route) {
            $entry.Item.GramPositions = @{ Path = $route.Path; Plan = $route.Plan; Blob = $route.Dir[$entry.Position] }
            $stats.Files++
        }
    }
    foreach ($key in $routes.Keys) {
        if ($routes[$key]) { $stats.AxisTotal += $routes[$key].Plan.AxisTotal }
    }
    return $stats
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
