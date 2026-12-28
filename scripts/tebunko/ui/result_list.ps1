# ［検索］タブの結果の表の中身（ファイルごとの見出しと、開いているファイルの行）。
# 検索のヒットは、場所ごとのまとまり（searchContentIndex の Runs の要素）のまま、元のファイルの見出し（FileGroup）の Runs に持つ。表の行（HitRow）は、開いたとき・絞り込み・
# 並べ替え・出力・コピーのときに、必要なファイルの分だけ作る（ensureRows）。表（ResultGrid）には見出しと、開いているファイルの行だけを入れる。
# 検索した直後はすべて閉じているので、検索中の処理はヒットをファイルごとに分けるだけで済み、ヒットが多くても速い。
# 1 つのファイルの行は、先頭から groupRowLimit 件まで（続きの行で次の分を足す。ヒットが何万件でも固まらない）。
# 並べる項目・絞り込み・並べ替えの判断は search\result_list_view.ps1（getResultItems・getGroupRowTarget・sortGroupOrder）。

$script:hitCount = 0             # すべてのヒットの数
$script:fileNameHitCount = 0     # そのうち、ファイル名検索のヒットの数（件数の内訳）
$script:fileGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)  # 元のファイルのフルパス → FileGroup
$script:groupList = New-Object 'System.Collections.Generic.List[object]'    # FileGroup（表の順）
$script:dirtyGroups = New-Object 'System.Collections.Generic.HashSet[object]'  # 検索中にヒットが増えた FileGroup（flushResults で表に反映する）
$script:resultItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]'
$script:traits = newNameTable     # 行の種類の判定（ファイルの種類・テキストか・セル番地つきの場所か）を、ファイルと場所ごとに覚えておく
$script:places = newNameTable     # 場所の表示（describePlace）を、ファイルの種類と場所ごとに覚えておく
$script:fileKinds = newNameTable  # ファイルの種類（getContentIndexFileKind）を、拡張子（最後の . から後ろ）ごとに覚えておく
$script:resultGrouping = $null   # C# の部品でヒットを見出しに分ける頼み（newResultGrouping。部品を使わない検索では $null）
$script:rowWord = ""             # 表の行の強調に使う検索ワードと正規表現（startSearch が setRowPattern で決める）
$script:rowPattern = $null
$script:expandNew = $false       # 検索中に新しく見つかったファイルを開いておくか（［すべて開く］を押したら $true）
$script:expandRowLimit = 0       # ［すべて開く］の間に、新しく見つかったファイルに付ける行の上限（直前に配った数。0 は既定の groupRowLimit）
$script:resultSort = $null       # 列見出しでの並べ替えの状態（@{ Property; Descending }。並べ替えていなければ $null）。表を作り直すと列の SortDirection は消えるので、状態はここに持つ
$ui.ResultGrid.ItemsSource = $script:resultItems

# 見出しの下の行をこの数より多く出し入れするときは、1 件ずつ入れずに表を作り直す（1 件ずつだと画面の更新が重い）
${rebuildThreshold} = 200
# C# の部品に 1 回で頼むヒットの数（1 回の時間を確かめる間隔）
${resultGroupChunk} = 200
# 絞り込みで見出しを回す仕事（resultTable）の、1 回の OnItem で回す見出しの数。1 件ずつ呼ぶと、呼び出しだけで 1 件 50 マイクロ秒ほどかかる
$script:resultTableChunkSize = 50
# 見出しを回す仕事の 1 回と次の回の間（ミリ秒）。1 回の予算（60）の間は画面が動かないので、その合間に操作と描画を通す。
# 長くすると表がそろうのが遅れ、0 に近づけると操作が詰まる
$script:resultTableIntervalMilliseconds = 20
# 見出しを回す仕事（resultTable）が終わったら呼ぶ処理（後から来た仕事が前の仕事を引き継ぐときは、前の分も残す。startResultTableWork）
$script:resultTableDone = New-Object 'System.Collections.Generic.List[scriptblock]'

function clearResults {
    # 新しく検索する前に、結果を空にする（回っている絞り込みの仕事も捨てる）
    param (
        [string]$word,
        [regex]$pattern
    )

    stopUiWork "resultTable"
    $script:hitCount = 0
    $script:fileNameHitCount = 0
    $script:fileGroups.Clear()
    $script:groupList.Clear()
    $script:dirtyGroups.Clear()
    $script:places = newNameTable
    $script:traits = newNameTable
    $script:fileKinds = newNameTable
    # 見出しの型（PowerShell か C# か）は検索ごとに決める（1 つの検索の中では混ぜない）
    $script:resultGrouping = newResultGrouping
    $script:rowWord = $word
    $script:rowPattern = $pattern
    $script:expandNew = $false
    $script:expandRowLimit = 0
    $script:resultSort = $null
    setResultItems (New-Object 'System.Collections.Generic.List[object]')
}

function newResultGrouping {
    # C# の部品（T7。scripts\native\ResultGroups.cs）でヒットを見出しに分ける頼みを作る。部品が使えない・起動時の裏の仕事がまだ決めていなければ
    # $null（PowerShell の道で分ける。結果は同じ）
    $core = getDecidedNativeCore
    if ($null -eq $core) {
        return $null
    }
    return newNativeResultGrouping $core @{
        Groups = $script:fileGroups; Order = $script:groupList; Dirty = $script:dirtyGroups
        DisplayControlPattern = ${displayControlRegex}.ToString(); DisplayReplacement = [string][char]0xFFFD
        LocationsFormat = ${fileLocationsFormat}; PrefixFormat = ${fileLocationPrefixFormat}
    }
}

function groupQueuedHits {
    # 受け渡しの列 queue のヒットを、C# の部品で見出しに分ける（pumpSearch の 1 回の時間 budget（ミリ秒。elapsed で測る）の中で、resultGroupChunk 件ずつ）。
    # 列が空になったか時間を使い切ったら $true。部品を使わない検索のときと、部品の受け持たない形が
    # 列の先頭に来たときは $false（残りは呼ぶ側が PowerShell で分ける）
    param (
        $queue,
        [System.Diagnostics.Stopwatch]$elapsed,
        [int]$budget
    )

    if ($null -eq $script:resultGrouping) {
        return $false
    }
    while ($elapsed.ElapsedMilliseconds -lt $budget) {
        $answer = groupNativeHits $script:resultGrouping $queue ${resultGroupChunk} $script:expandNew $script:expandRowLimit
        $script:hitCount += $answer.Taken
        if ($null -ne $answer.Expanded) {
            # 開いている見出し（［すべて開く］の間）の行は、この回の時間の中で作る（pumpSearch と同じ）
            ensureDisplayRows $answer.Expanded
        }
        if ($answer.NeedsScript) {
            return $false
        }
        if ($null -ne $answer.UnknownKind -or $null -ne $answer.UnknownPlace) {
            addResultGroupingName $queue $answer
        } elseif ($answer.Taken -eq 0) {
            break
        }
    }
    return $true
}

function addResultGroupingName {
    # C# の部品の答え answer にある、覚えに無い拡張子の種類・場所の表記を求めて、頼みの覚えに足す。
    # 求められなければ、その 1 件を列から捨てて例外を出す（残すと、次の回も同じ所で止まり、検索が終わらない）
    param (
        $queue,
        $answer
    )

    $request = $script:resultGrouping.Request
    try {
        if ($null -ne $answer.UnknownKind) {
            $request.Kinds[$answer.UnknownKind] = getContentIndexFileKind $answer.Book
        } else {
            $request.Places[$answer.UnknownPlace] = (getPlace $answer.Book $answer.Location $answer.Kind).Place
        }
    } catch {
        $dropped = $null
        [void]$queue.TryDequeue([ref]$dropped)
        throw
    }
}

function newFileGroup {
    # 元のファイルの見出し（FileGroup）を作って覚える（key は元のファイルのフルパス）。
    # 見つかったファイルの数だけ通るので、答えが同じになる計算（種類）は覚え、要らない置き換えでは関数を呼ばない
    param (
        [string]$key,
        [string]$relDir,
        [string]$book
    )

    $group = if ($null -ne $script:resultGrouping) { $script:resultGrouping.NewGroup::new() } else { [FileGroup]::new() }
    $group.Order = $script:groupList.Count
    $group.Book = $book
    $group.RelDir = $relDir
    $group.FullPath = $key
    # 結果の表に出す値（インデックスから来た文字列の制御文字・向きを変える文字は置き換える。開く・コピーには元の値を使う）
    if (${displayControlRegex}.IsMatch($key + $relDir + $book)) {
        $group.BookDisplay = formatDisplayText $book
        $group.RelDirDisplay = formatDisplayText $relDir
        $group.FullPathDisplay = formatDisplayText $key
    } else {
        $group.BookDisplay = $book
        $group.RelDirDisplay = $relDir
        $group.FullPathDisplay = $key
    }
    # 種類は拡張子だけで決まる（getContentIndexFileKind）ので、拡張子ごとに 1 回だけ求める
    $dot = $book.LastIndexOf(".")
    $extension = ""
    if ($dot -ge 0) { $extension = $book.Substring($dot) }
    $kind = $script:fileKinds[$extension]
    if ($null -eq $kind) {
        $kind = getContentIndexFileKind $book
        $script:fileKinds[$extension] = $kind
    }
    $group.AppKind = $kind
    $group.IsExpanded = $script:expandNew
    if ($script:expandNew) {
        # ［すべて開く］の間は、直前に配った上限を付ける（検索の途中に 1 ファイル groupRowLimit 行まで作らない。検索の終わりに配り直す）
        $group.RowLimit = $script:expandRowLimit
    }
    $script:fileGroups[$key] = $group
    $script:groupList.Add($group)
    return $group
}

function getPlace {
    # 場所の表示（describePlace の @{ Place; Kind } に、Place を画面に出す形にした Display を足したもの）。同じ種類のファイル・場所なら同じなので覚えておく
    param (
        [string]$book,
        [string]$location,
        [string]$fileKind    # getContentIndexFileKind $book（呼ぶ側が 1 回だけ求めた値）
    )

    $key = "$fileKind|$location"   # 種類ごとに分ける（同じ「ページ003」でも、Word は「3 ページ（目安）」、PDF は「3 ページ」）
    $described = $script:places[$key]
    if ($null -eq $described) {
        $described = describePlace $book $location
        $described.Display = formatDisplayText $described.Place
        $script:places[$key] = $described
    }
    return $described
}

function getRowTraits {
    # 行（HitRow）に入れる判定（ファイルの種類 FileKind・テキストか IsText・セル番地つきの場所か IsCellPrefixed）と、場所の表示 Described（getPlace）。
    # ファイルの種類と場所が同じなら同じなので覚えておく（判定は 1 回 0.5 ミリ秒ほどかかり、行ごと・ファイルごとに繰り返すと、数千行で何秒も余計にかかる）
    param (
        [string]$book,
        [string]$location,
        [string]$fileKind = (getContentIndexFileKind $book)    # 呼ぶ側が見出しの AppKind を持っていれば渡す
    )

    $key = "$fileKind|$location"
    $traits = $script:traits[$key]
    if ($null -eq $traits) {
        $traits = @{
            FileKind = $fileKind
            IsText = testTextExtension $book
            IsCellPrefixed = testCellPrefixedPlace $book (splitObjectPlace $location).Kind
            Described = getPlace $book $location $fileKind
        }
        $script:traits[$key] = $traits
    }
    return $traits
}

function addFileGroupLocation {
    # 見出しに、そのファイルで初めてヒットした場所（表の「場所」と同じ表記。describePlace）を足し、右端の表記を作り直す。
    # 見つかったファイルの数だけ通るので、場所が 1 つだけの間（ほとんどのファイル）は、覚えておいた表記をそのまま入れる
    param (
        $group,
        [string]$book,
        [string]$location
    )

    $place = getPlace $book $location $group.AppKind
    if (!$group.AddLabel($place.Place)) {
        return
    }
    $labels = $group.GetLocations()
    if ($labels.Length -eq 1) {
        # 1 か所だけなら、要約はその場所の表記・件数の前には付けない（describeFileLocations・getFileHeaderLocationPrefix と同じ）
        $group.SetLocationText($place.Display, "")
        return
    }
    # 場所の表記にはシート名などインデックスの文字列が入るので、表に出す値は制御文字・向きを変える文字を置き換える
    $group.SetLocationText((formatDisplayText (describeFileLocations $labels)), (formatDisplayText (getFileHeaderLocationPrefix $labels)))
}

function testGroupShown {
    # ファイルが絞り込み（ファイル名。空なら全部）に合うか。ファイルごとに決まるので、行を作らなくても分かる
    param (
        $group
    )

    $filter = $script:filterText
    return ($filter -eq "" -or (testHitFilter $group.Book $filter))
}

function ensureRows {
    # ファイルのヒットのうち、まだ表の行（HitRow）にしていないものを、先頭から target 件目まで行にする（既定は全部。
    # 絞り込みに合うものは ShownRows にも入れる）。行を作るのは重い（1 万行で 1 秒を超える）ので、画面に出す分だけを渡す。
    # ファイルは何件でもまとめて渡せる。多くのファイルの行を作るときは、1 件ずつ呼ばずにまとめて渡す（関数の呼び出しは、行を 1 行作るより重い）。
    # 並べ替えていないときは、まとまりを RowRun から順にたどる。まとまりの中の位置は、作った行の数 - RunStarts[RowRun] で毎回求め、
    # RowRun は次の行が先のまとまりにあるときだけ進める（検索中に最後のまとまりへ行が足されても、抜かさず、範囲の外も読まない）。
    # 並べ替えているとき（HitOrder）は、その番号のヒットを読む（getOrderedRowHits）。
    # 行ごとに通る処理なので、行を作る処理は関数に分けずにここに書く（並べ替えで全件の行を作るときに遅くならないため）
    param (
        $groups,
        [int]$target = -1,
        $shown = $null,    # 絞り込みに合うか（渡したファイルのどれも同じとき、呼ぶ側が判定済みなら渡す。$null なら、ここで testGroupShown で判定する）
        [switch]$Display   # target の代わりに、ファイルごとの行の上限（getGroupRowTarget と同じ）まで作る
    )

    foreach ($group in $groups) {
        $end = $(if ($target -lt 0 -or $target -gt $group.HitCount) { $group.HitCount } else { $target })
        if ($Display) { $end = [Math]::Min($group.HitCount, $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })) }
        if ($group.Rows.Count -ge $end) { continue }
        $groupShown = $(if ($null -ne $shown) { $shown } else { testGroupShown $group })
        if ($group.RowRun -gt 0 -and $group.RunStarts[$group.RowRun] -gt $group.Rows.Count) {
            # 行を作り直すとき（並べ替えで Rows を空にしたなど）は先頭から
            $group.RowRun = 0
        }
        $traitsRun = $null   # traits を求めたまとまり（同じまとまりの行は、どれも同じ値）
        $traits = $null
        $first = $group.Rows.Count
        $hits = $(if ($null -ne $group.HitOrder) { getOrderedRowHits $group $end } else { $null })
        for ($i = $first; $i -lt $end; $i++) {
            $hitIndex = $i
            if ($null -ne $hits) {
                $hitIndex = $hits.Index[$i - $first]
                $run = $hits.Run[$i - $first]
                $offset = $hits.Offset[$i - $first]
            } else {
                $run = $group.Runs[$group.RowRun]
                $offset = $i - $group.RunStarts[$group.RowRun]
                while ($offset -ge $run.Lines.Count) {
                    $group.RowRun++
                    $run = $group.Runs[$group.RowRun]
                    $offset = $i - $group.RunStarts[$group.RowRun]
                }
            }
            # インデックスのフォルダ（work\index）からの相対パスの先頭がインデックス名（splitIndexRelPath と同じ）
            $relDir = [string]$run.RelDir
            $cut = $relDir.IndexOf("\")
            $indexName = if ($cut -lt 0) { $relDir } else { $relDir.Substring(0, $cut) }
            $row = [HitRow]::Create($indexName, $run.Root, $run.RelPath, $relDir, $run.FileName,
                    $run.Book, $run.Location, $run.LineNumbers[$offset], $run.Lines[$offset], $script:rowWord, $script:rowPattern)
            if (![object]::ReferenceEquals($run, $traitsRun)) {
                $traitsRun = $run
                # 覚えてあれば関数を呼ばない（鍵は getRowTraits と同じ。1 件ずつのファイルが多いと、呼び出しの時間がファイルの数だけかかる）
                $traits = $script:traits["$($group.AppKind)|$($run.Location)"]
                if ($null -eq $traits) { $traits = getRowTraits $run.Book $run.Location $group.AppKind }
            }
            # ファイル名検索の行は、場所を「名前」か「フォルダ名」・種別を「ファイル名」にする（describePlace は通さない）
            $row.IsFileName = ($row.LineNumber -eq 0 -and $row.Location -eq "")   # testFileNameHit と同じ判定
            $described = if ($row.IsFileName) {
                $row.IngestError = [string]$run.IngestError
                $row.IngestFailed = $group.IngestFailed
                @{ Place = (getFileNamePlaceText ([bool]$run.FolderMatch)); Kind = ${fileNameHitKind} }
            } else { $traits.Described }
            $row.PlaceText = $described.Place
            $row.Kind = $described.Kind
            $row.IsExcel = ($traits.FileKind -eq "Excel")
            $row.IsText = $traits.IsText
            $row.IsCellPrefixed = $traits.IsCellPrefixed
            $row.Order = $hitIndex
            $row.FileGroup = $group
            $group.Rows.Add($row)
            if ($groupShown) { $group.ShownRows.Add($row) }
        }
    }
}

function getOrderedRowHits {
    # 並べ替えているファイル（HitOrder）で、次に行にする分（作った行の数から end の手前まで）のヒットを、並べ替えた順に返す。
    # @{ Index = 番号の一覧; Run = まとまりの一覧; Offset = まとまりの中の位置の一覧 }（どれも同じ長さ）
    param (
        $group,
        [int]$end
    )

    $first = $group.Rows.Count
    $order = $group.HitOrder
    $count = [Math]::Max(0, $end - $first)
    $hits = @{ Index = (New-Object int[] $count); Run = (New-Object object[] $count); Offset = (New-Object int[] $count) }
    # 全件の行を作るとき（コピーなど）は、番号 → まとまりと位置の表を 1 回作り、行ごとに探さない
    $table = $(if ($count -gt ${groupRowLimit}) { getHitRunIndex $group.Runs } else { $null })
    for ($i = 0; $i -lt $count; $i++) {
        $hitIndex = $(if ($first + $i -lt $order.Length) { $order[$first + $i] } else { $first + $i })
        $hits.Index[$i] = $hitIndex
        if ($null -ne $table) {
            $hits.Run[$i] = $group.Runs[$table.RunOf[$hitIndex]]
            $hits.Offset[$i] = $table.OffsetOf[$hitIndex]
        } else {
            $found = getGroupHit $group.Runs $group.RunStarts $hitIndex
            $hits.Run[$i] = $found.Run
            $hits.Offset[$i] = $found.Offset
        }
    }
    return $hits
}

function ensureDisplayRows {
    # ファイルを開いたときに表に出す分（先頭から、そのファイルの行の上限まで）の行を作る
    param (
        $group
    )

    ensureRows $group -Display
}

function resetShownRows {
    # 作った行のうち絞り込みに合うもの（ShownRows）を作り直す。絞り込みはファイルごとに決まるので、合うファイルは全部の行、合わなければ 0 件。
    #   shown: 絞り込みに合うか（呼ぶ側が判定済みなら渡す。$null なら、ここで testGroupShown で判定する）
    # 行を作っていないファイル（ShownRows も空）は、一覧を作り直さない
    param (
        $group,
        $shown = $null
    )

    if ($group.Rows.Count -eq 0 -and $group.ShownRows.Count -eq 0) {
        return
    }
    if ($null -eq $shown) {
        $shown = testGroupShown $group
    }
    $group.ShownRows = $(if ($shown) {
        New-Object 'System.Collections.Generic.List[object]' (, $group.Rows)
    } else {
        New-Object 'System.Collections.Generic.List[object]'
    })
}

function ensureAllRows {
    # すべてのファイルのヒットを、全部表の行にする（重い。出力からは使わない。getViewRows が使う）
    ensureRows $script:groupList
}

function updateGroupCount {
    # 見出しの件数。絞り込みに合うファイルはヒットの数（行を作っていなくても分かる）、合わないファイルは 0。
    #   shown: 絞り込みに合うか（呼ぶ側が判定済みなら渡す。$null なら、ここで testGroupShown で判定する）
    param (
        $group,
        $shown = $null
    )

    if ($null -eq $shown) {
        $shown = testGroupShown $group
    }
    $group.SetCount($(if ($shown) { $group.HitCount } else { 0 }))
}

function testResultSorted {
    # 結果の表を列見出しで並べ替えているか
    return (testSortStateActive $script:resultSort)
}

function writeResultTrace {
    # 処理の記録（shared\core\trace.ps1）の区分 result（結果の表とコピー）の控えを、ワークスペースの trace フォルダへ足す。
    # 操作（並べ替え・見出しの開閉・続き・すべて開く／折りたたむ・出力の準備・コピー）と検索の終わり（finishResults）に 1 回ずつ呼ぶ。
    # 区分が切りなら何もしない（控えも無いので、ファイルを作らない）
    if (!(testTrace "result")) {
        return
    }
    writeTrace "result" $workspace.TraceDir
}

function getFlushTraceCounts {
    # 処理の記録（afterPumpSearch の区切り）の名前に入れる件数（表への反映を待つ見出しの数・ヒットの数）。待つ見出しが無ければ空
    if ($script:dirtyGroups.Count -eq 0) {
        return ""
    }
    return "見出しの数 $($script:dirtyGroups.Count)・ヒットの数 $($script:hitCount)"
}

function getResultTraceCounts {
    # 処理の記録の名前に入れる件数（見出しの数・表の項目の数）
    return "見出しの数 $($script:groupList.Count)・項目の数 $($script:resultItems.Count)"
}

function getGcTraceCounts {
    # 記録の名前に入れる、ごみ集めの回数（世代 0・1・2）。止まりがごみ集めと重なったかを、区切りの間の差で見分ける。区分 result が切りなら空文字
    if (!(testTrace "result")) {
        return ""
    }
    return "ごみ集め $([GC]::CollectionCount(0))/$([GC]::CollectionCount(1))/$([GC]::CollectionCount(2))"
}

function traceResultDrawn {
    # 表を差し替えたあと、WPF が行を並べて描き終えた時刻（配置と描画の後・手が空いた時）を記録する。差し替えの後の止まりが、どこにあるかを見分ける。
    # 区分 result が切りなら何もしない
    #   after: 何のあとの描画か（記録の名前に入れる）
    param (
        [string]$after
    )

    if (!(testTrace "result")) {
        return
    }
    $dispatcher = $ui.ResultGrid.Dispatcher
    [void]$dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action[string]]{
        param ($name)
        safeQuiet { markTrace "result" "表の描画: 並べて描き終え（$name・$(getGcTraceCounts)）" }
    }, $after)
    [void]$dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::ContextIdle, [Action[string]]{
        param ($name)
        safeQuiet {
            markTrace "result" "表の描画: 手が空いた（$name・$(getGcTraceCounts)）"
            writeResultTrace
        }
    }, $after)
}

function updateMoreRow {
    # 見出しの下の行の末尾の「続き」の行（MoreRow）を、まだ行にしていないヒットに合わせる。
    # 開いていて、残りがあり、絞り込みに合うときだけ置き、そうでなければ（表に入っていれば出して）無くす。
    # ファイルは何件でもまとめて渡せる（多くのファイルを直すときは、1 件ずつ呼ばずにまとめて渡す）
    param (
        $groups
    )

    $texts = @{}   # 残りの数 → 文言（同じ数のファイルが多いので、求めた文を使い回す）
    foreach ($group in $groups) {
        $remaining = $group.HitCount - $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })
        if ($group.IsExpanded -and $remaining -gt 0 -and $group.ShownCount -gt 0) {
            if ($null -eq $group.MoreRow) {
                $group.MoreRow = [MoreRowsItem]::new()
                $group.MoreRow.Group = $group
            }
            if (!$texts.ContainsKey($remaining)) { $texts[$remaining] = getMoreRowsText $remaining }
            $group.MoreRow.SetText($texts[$remaining])
        } elseif ($null -ne $group.MoreRow) {
            if ($group.MoreInView) {
                [void]$script:resultItems.Remove($group.MoreRow)
                $group.MoreInView = $false
            }
            $group.MoreRow = $null
        }
    }
}

function flushResults {
    param (
        [switch]$SkipPaneHeight
    )

    # 検索中に増えたヒットを表に反映する（pumpSearch が 1 回ごとに呼ぶ）。増えたヒットが無い回は何もしない。
    #   SkipPaneHeight: 表とプレビューの境目を決め直さない（呼んだ側が、あとで 1 回決め直すとき）
    # 新しいファイルは見出しを末尾に足し、開いているファイルは行を作って見出しの下に足す。
    # 絞り込みの仕事（resultTable）が回っている間は、表に触らずに dirtyGroups に溜めたままにする（仕事の終わりに、新しい表へ反映する）
    if ($script:dirtyGroups.Count -eq 0 -or (testUiWorkRunning "resultTable")) {
        return
    }
    $filter = $script:filterText
    foreach ($group in $script:dirtyGroups) {
        if ($group.IsExpanded) {
            ensureDisplayRows $group
        }
        # 見つかったファイルの数だけ通るので、件数は関数を呼ばずにここで直す（updateGroupCount と同じ）
        $group.SetCount($(if ($filter -eq "" -or (testHitFilter $group.Book $filter)) { $group.HitCount } else { 0 }))
        if ($group.ShownCount -eq 0) {
            continue
        }
        if (!$group.InView) {
            $script:resultItems.Add($group)
            $group.InView = $true
            $group.DisplayedCount = 0
        }
        if ($group.IsExpanded -and ($group.DisplayedCount -lt (getGroupDisplayCount $group.ShownRows.Count $group.HitCount $group.RowLimit) -or $group.MoreInView -or $group.HitCount -gt (getGroupRowTarget $group.HitCount $group.RowLimit))) {
            insertGroupRows $group
        }
    }
    $script:dirtyGroups.Clear()
    if (!$SkipPaneHeight) {
        updateResultPaneHeight $script:resultItems.Count
    }
}

function insertGroupRows {
    # 開いているファイルの、まだ表に入れていない行を、見出しの下（入れ済みの行の後ろ）に入れる
    param (
        $group
    )

    $index = $script:resultItems.IndexOf($group) + 1 + $group.DisplayedCount
    $end = getGroupDisplayCount $group.ShownRows.Count $group.HitCount $group.RowLimit
    for ($i = $group.DisplayedCount; $i -lt $end; $i++) {
        $script:resultItems.Insert($index, $group.ShownRows[$i])
        $index++
    }
    $group.DisplayedCount = $end
    updateMoreRow $group
    if ($null -ne $group.MoreRow -and !$group.MoreInView) {
        $script:resultItems.Insert($index, $group.MoreRow)
        $group.MoreInView = $true
    }
}

function setResultItems {
    # 表の中身を items で置き換える（1 件ずつ入れずに、まとめて 1 回で入れ替える）。選んでいた項目が残っていれば選び直す。
    #   Marked: 見出しの表の印（InView・DisplayedCount・MoreInView）は、呼ぶ側が items に合わせて直してある（絞り込みの仕事）。ここで見出しの数だけ回さない
    param (
        $items,
        [switch]$Marked
    )

    $selected = $ui.ResultGrid.SelectedItem
    markTrace "result" "setResultItems: 始め（項目の数 $($items.Count)・見出しの数 $($script:groupList.Count)・印 $([int]!$Marked)）"
    if (!$Marked) {
        foreach ($group in $script:groupList) {
            $group.InView = $false
            $group.DisplayedCount = 0
            $group.MoreInView = $false
        }
        foreach ($item in $items) {
            if ($item.IsFileHeader) {
                $item.InView = $true
                if ($item.IsExpanded) {
                    $item.DisplayedCount = getGroupDisplayCount $item.ShownRows.Count $item.HitCount $item.RowLimit
                }
            } elseif ($item -is [MoreRowsItem]) {
                $item.Group.MoreInView = $true
            }
        }
        markTrace "result" "setResultItems: 印を付け終え"
    }
    $script:resultItems = New-Object 'System.Collections.ObjectModel.ObservableCollection[object]' (, [System.Collections.Generic.List[object]]$items)
    markTrace "result" "setResultItems: ObservableCollection を作り終え"
    $ui.ResultGrid.ItemsSource = $script:resultItems
    showSortMark
    markTrace "result" "setResultItems: ItemsSource を入れ終え"
    $scrolled = ($null -ne $selected -and $script:resultItems.Contains($selected))
    if ($scrolled) {
        $ui.ResultGrid.SelectedItem = $selected
        markTrace "result" "setResultItems: ScrollIntoView の前"
        $ui.ResultGrid.ScrollIntoView($selected)
    }
    # 選び直して ScrollIntoView を呼んだか（呼んだときは、直前の「ScrollIntoView の前」からここまでがその時間）
    markTrace "result" "setResultItems: 終わり（ScrollIntoView $([int]$scrolled)）"
}

function showSortMark {
    # 並べ替えの状態（$script:resultSort）に合う列の見出しに、▲▼の印を付ける（ほかの列の印は消す）。
    # 表の ItemsSource を入れ替えると列の印が消えるので、入れ替えたあとに付け直す
    foreach ($column in $ui.ResultGrid.Columns) {
        $column.SortDirection = $null
    }
    if (!(testSortStateActive $script:resultSort)) {
        return
    }
    $marked = $ui.ResultGrid.Columns | Where-Object { $_.SortMemberPath -eq $script:resultSort.Property } | Select-Object -First 1
    if ($marked) {
        $marked.SortDirection = if ($script:resultSort.Descending) { [System.ComponentModel.ListSortDirection]::Descending } else { [System.ComponentModel.ListSortDirection]::Ascending }
    }
}

function rebuildResults {
    # 見出しの開閉・絞り込み・並べ替えのあとに、表の中身を作り直す（開いているファイルの行は、ここで作る。上限を超えた分は「続き」の行にする）
    markTrace "result" "rebuildResults: 始め（見出しの数 $($script:groupList.Count)）"
    foreach ($group in $script:groupList) {
        # 「続き」の行が無く、閉じているか、全部の行が作ってあるファイルは、することが無い（ファイルの数だけ通るので、呼び出しを省く）
        if ($null -eq $group.MoreRow -and (!$group.IsExpanded -or
                ($group.Rows.Count -ge $group.HitCount -and $group.HitCount -le $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })))) {
            continue
        }
        if ($group.IsExpanded) {
            ensureDisplayRows $group
        }
        updateMoreRow $group
    }
    markTrace "result" "rebuildResults: 行と続きの行を作り終え"
    $items = getResultItems $script:groupList
    markTrace "result" "rebuildResults: getResultItems の終わり（項目の数 $($items.Count)）"
    setResultItems $items
    updateResultPaneHeight $script:resultItems.Count
    markTrace "result" "rebuildResults: 終わり"
}

function toggleFileGroup {
    # 見出しの下の行を閉じる・開く（開くときに、そのファイルの行を作る）
    param (
        $group
    )

    waitResultTable
    markTrace "result" "見出しの開閉: 始め（開く $([int]!$group.IsExpanded)・ヒットの数 $($group.HitCount)・表の行の数 $($group.DisplayedCount)・$(getResultTraceCounts)）"
    if ($group.IsExpanded) {
        $group.SetExpanded($false)
        updateMoreRow $group
        if ($group.DisplayedCount -gt ${rebuildThreshold}) {
            rebuildResults
        } else {
            $index = $script:resultItems.IndexOf($group) + 1
            for ($i = 0; $i -lt $group.DisplayedCount; $i++) {
                $script:resultItems.RemoveAt($index)
            }
            $group.DisplayedCount = 0
            updateResultPaneHeight $script:resultItems.Count
        }
    } else {
        $group.SetExpanded($true)
        ensureDisplayRows $group
        $count = getGroupDisplayCount $group.ShownRows.Count $group.HitCount $group.RowLimit
        markTrace "result" "見出しの開閉: 行を作り終え（行の数 $count）"
        if ($count -gt ${rebuildThreshold}) {
            rebuildResults
        } else {
            insertGroupRows $group
            updateResultPaneHeight $script:resultItems.Count
        }
    }
    markTrace "result" "見出しの開閉: 終わり（続きの行 $([int]($null -ne $group.MoreRow))）"
    writeResultTrace
}

function showMoreGroupRows {
    # 「続き」の行を選んだとき、そのファイルの次の分（groupRowLimit 件）の行を作って、見出しの下に足す
    param (
        $group
    )

    waitResultTable
    markTrace "result" "続きの行: 始め（ヒットの数 $($group.HitCount)・表の行の数 $($group.DisplayedCount)・$(getResultTraceCounts)）"
    $group.RowLimit = getNextRowLimit $group.RowLimit
    $first = $group.DisplayedCount
    ensureDisplayRows $group
    markTrace "result" "続きの行: 行を作り終え"
    if ($group.InView -and $group.IsExpanded) {
        $end = getGroupDisplayCount $group.ShownRows.Count $group.HitCount $group.RowLimit
        if ($end - $first -gt ${rebuildThreshold}) {
            rebuildResults
        } else {
            insertGroupRows $group
            updateResultPaneHeight $script:resultItems.Count
        }
        if ($first -lt $end) {
            markTrace "result" "続きの行: ScrollIntoView の前"
            $ui.ResultGrid.ScrollIntoView($group.ShownRows[$first])
        }
    }
    markTrace "result" "続きの行: 終わり（続きの行 $([int]($null -ne $group.MoreRow))）"
    writeResultTrace
}

function activateResultItem {
    # Enter・クリックで、見出しなら開閉、「続き」の行なら次の分を出す。どちらでもなければ $false（行は元のファイルを開く）
    param (
        $item
    )

    if ($item.IsFileHeader) {
        toggleFileGroup $item
        return $true
    }
    if ($item -is [MoreRowsItem]) {
        showMoreGroupRows $item.Group
        return $true
    }
    return $false
}

function setAllFileGroupsExpanded {
    # ［すべて開く］［すべて折りたたむ］。検索中なら、このあと見つかるファイルも同じにする。
    # 開閉の印はすぐ付け、行を作って表を差し替えるのは、画面を止めないよう予算ぶんずつ回す（startResultTableWork）
    param (
        [bool]$expanded
    )

    markTrace "result" "すべて開く・折りたたむ: 始め（開く $([int]$expanded)・$(getResultTraceCounts)）"
    $script:expandNew = $expanded
    if ($expanded) {
        [void](setExpandRowLimits)
    } else {
        $script:expandRowLimit = 0
    }
    foreach ($group in $script:groupList) {
        if (!$expanded -and $group.RowLimit -gt 0 -and $group.RowLimit -lt ${groupRowLimit}) {
            # 折りたたむときは、［すべて開く］で付けた小さい上限を戻す（あとで 1 つずつ開いたときは、既定の groupRowLimit 件）
            $group.RowLimit = 0
        }
        $group.SetExpanded($expanded)
    }
    markTrace "result" "すべて開く・折りたたむ: 上限と開閉を付け終え（1 ファイルの上限 $($script:expandRowLimit)）"
    startResultTableWork -Continue {
        markTrace "result" "すべて開く・折りたたむ: 終わり（$(getResultTraceCounts)・$(getGcTraceCounts)）"
        writeResultTrace
        traceResultDrawn "すべて開く・折りたたむ"
    }
}

function setExpandRowLimits {
    # ［すべて開く］の間（expandNew）、作る行の合計が totalRowLimit に収まるよう、ファイルごとの上限を配る（getExpandRowLimit）。
    # 「続き」で広げた上限（groupRowLimit より大きい）は変えない。ヒットの合計が上限以下なら何もしない。
    # 検索中に［すべて開く］を押したあとに来たファイルにも配るため、［すべて開く］・検索の終わり・並べ替えから呼ぶ。
    # 配った数は expandRowLimit に覚え、このあと検索で見つかるファイルにも付ける（newFileGroup）。上限を変えたら $true
    #   totalHits: 全ファイルのヒットの合計（呼ぶ側が数えてあれば渡す。省略すると数える）
    param (
        [int]$totalHits = -1
    )

    if ($totalHits -lt 0) {
        $totalHits = 0
        foreach ($group in $script:groupList) {
            $totalHits += $group.HitCount
        }
    }
    $limit = getExpandRowLimit $script:groupList.Count $totalHits
    if ($null -eq $limit) {
        return $false
    }
    $script:expandRowLimit = $limit
    $changed = $false
    foreach ($group in $script:groupList) {
        # 0 は既定の groupRowLimit と同じに扱う（同じ数なら付け直さず、表も作り直さない）
        $current = $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })
        if ($current -le ${groupRowLimit} -and $current -ne $limit) {
            $group.RowLimit = $limit
            $changed = $true
        }
    }
    return $changed
}

function applyResultFilter {
    # 絞り込み（$script:filterText。空なら解除）を当てて表を作り直す。絞り込みはファイル名に当てるのでファイルごとに決まり、行は作らない。
    # 見出しの数に比例する仕事なので、startResultTableWork で予算ぶんずつ回し、回し終えたら表を 1 回で差し替えて onDone を呼ぶ
    #   filterText: 使わない（絞り込みは $script:filterText を読む。行を作る ensureRows の testGroupShown と同じ値にするため）
    param (
        [string]$filterText,
        [scriptblock]$onDone = {}
    )

    startResultTableWork $onDone
}

function startResultTableWork {
    # 表の中身を作り直す仕事（名前 resultTable）。見出しごとに、絞り込みを当て（件数・ShownRows・開いているファイルの行と「続き」の行）、
    # そのファイルの表の項目を集める。絞り込み・並べ替え・［すべて開く］［すべて折りたたむ］が使う。
    # 画面のスレッドで一気に回さず、startUiWork で予算ぶんずつ回す（次の操作が来たら、前の分を捨てて最初から）。見出しの表の印もここで直す。
    # 全部回したら、項目が前と同じでなければ表を 1 回で差し替え、仕事の間に溜まった検索のヒットを反映して（flushResults）、onDone を呼ぶ。
    # 仕事の間は、flushResults は表に触らず、表を読む操作は先に回し切る（waitResultTable）
    #   Continue: 回っている仕事があれば、その onDone も残して、この仕事の終わりに呼ぶ（この仕事が、前の仕事のすることを全部含むとき。
    #             絞り込みの要約の文などが抜けないように）。付けなければ、前の onDone は捨てる
    param (
        [scriptblock]$onDone = {},
        [switch]$Continue
    )

    if (!$Continue -or !(testUiWorkRunning "resultTable")) {
        $script:resultTableDone.Clear()
    }
    $script:resultTableDone.Add($onDone)
    $chunks = New-Object 'System.Collections.Generic.List[object]'
    $size = [Math]::Max(1, $script:resultTableChunkSize)
    for ($i = 0; $i -lt $script:groupList.Count; $i += $size) {
        $chunks.Add($script:groupList.GetRange($i, [Math]::Min($size, $script:groupList.Count - $i)))
    }
    $state = @{ Filter = $script:filterText; Items = (New-Object 'System.Collections.Generic.List[object]') }
    startUiWork -Name "resultTable" -Items $chunks.ToArray() -WhenBusy Restart -IntervalMilliseconds $script:resultTableIntervalMilliseconds -State $state -OnItem {
        param ($chunk, $state)
        $filter = $state.Filter
        $items = $state.Items
        $comparison = [System.StringComparison]::CurrentCultureIgnoreCase
        $prepared = $false
        foreach ($group in $chunk) {
            # 見出しの数だけ通るので、判定は関数に分けずに書く（testHitFilter と同じ判定。関数の呼び出しだけで 1 件 20 マイクロ秒ほどかかる）
            $shown = ($filter -eq "" -or ("" + $group.Book).IndexOf($filter, $comparison) -ge 0)
            $group.InView = $false
            $group.DisplayedCount = 0
            $group.MoreInView = $false
            $expanded = ($group.IsExpanded -or $null -ne $group.MoreRow)
            if ($expanded -and !$prepared) {
                # 開いている見出しがあるまとまりだけ、行と「続き」の行をまとめて用意する（閉じた見出しだけなら、余分に回さない）
                prepareExpandedGroups $chunk $filter
                $prepared = $true
            }
            # 閉じていて「続き」の行も無い見出し（検索した直後・［すべて折りたたむ］の大半）は、件数を直し、合えば見出しを 1 つ足すだけ（getGroupResultItems と同じ）。
            # 絞り込みに合うかが前と変わったファイルだけ、作ってある行の一覧も直す
            if ($group.ShownRows.Count -ne $(if ($shown) { $group.Rows.Count } else { 0 })) { resetShownRows $group $shown }
            $group.SetCount($(if ($shown) { $group.HitCount } else { 0 }))
            if ($group.ShownCount -gt 0) {
                $items.Add($group)
                $group.InView = $true
            }
            if (!$expanded -or !$group.IsExpanded -or $group.ShownCount -le 0) { continue }
            # 開いている見出しの行（上限まで）と「続き」の行を足す（getGroupResultItems と同じ）
            $limit = $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })
            $group.DisplayedCount = [Math]::Min($group.ShownRows.Count, $limit)
            if ($group.ShownRows.Count -gt $limit) { $items.AddRange($group.ShownRows.GetRange(0, $limit)) } else { $items.AddRange($group.ShownRows) }
            if ($null -ne $group.MoreRow) {
                $items.Add($group.MoreRow)
                $group.MoreInView = $true
            }
        }
    } -OnDone {
        param ($state)
        if (!(testSameResultItems $state.Items)) {
            setResultItems $state.Items -Marked
            updateResultPaneHeight $script:resultItems.Count
        }
        flushResults
        # 呼んだ先が次の仕事を始めてもよいよう、写してから呼ぶ
        $dones = $script:resultTableDone.ToArray()
        $script:resultTableDone.Clear()
        foreach ($done in $dones) { & $done }
    }
}

function prepareExpandedGroups {
    # 見出しの一覧 groups のうち、開いているものに、表に出す行と「続き」の行を用意する（startResultTableWork の 1 回分）。
    # 関数の呼び出しは行を 1 行作るより重いので、ファイルごとに呼ばず、要るファイルを集めてまとめて 1 回で作る。
    # 絞り込みに合わないファイルの行は作らない（合うようになったときに、この仕事がもう一度回って作る）
    param (
        $groups,
        [string]$filter
    )

    $comparison = [System.StringComparison]::CurrentCultureIgnoreCase
    $needRows = New-Object 'System.Collections.Generic.List[object]'
    $needMore = New-Object 'System.Collections.Generic.List[object]'
    foreach ($group in $groups) {
        if (!$group.IsExpanded -and $null -eq $group.MoreRow) { continue }
        $shown = ($filter -eq "" -or ("" + $group.Book).IndexOf($filter, $comparison) -ge 0)
        # 「続き」の行を無くすときに、これから差し替える表から 1 件ずつ取り除かせない
        $group.MoreInView = $false
        $group.SetCount($(if ($shown) { $group.HitCount } else { 0 }))
        $limit = $(if ($group.RowLimit -gt 0) { $group.RowLimit } else { ${groupRowLimit} })
        if ($shown -and $group.IsExpanded -and $group.Rows.Count -lt [Math]::Min($group.HitCount, $limit)) { $needRows.Add($group) }
        if ($group.HitCount -gt $limit -or $null -ne $group.MoreRow) { $needMore.Add($group) }
    }
    if ($needRows.Count -gt 0) { ensureRows $needRows -Display -shown $true }
    if ($needMore.Count -gt 0) { updateMoreRow $needMore }
}

function testSameResultItems {
    # 表（$script:resultItems）が items と同じ項目を同じ順に持っているか（同じなら、表を差し替えない）
    param (
        $items
    )

    if ($items.Count -ne $script:resultItems.Count) {
        return $false
    }
    for ($i = 0; $i -lt $items.Count; $i++) {
        if (![object]::ReferenceEquals($items[$i], $script:resultItems[$i])) {
            return $false
        }
    }
    return $true
}

function invokeAfterResultTable {
    # 表を作り直す仕事（resultTable）が回っていれば、その終わりに action を呼ぶ。回っていなければ、その場で呼ぶ
    param (
        [scriptblock]$action
    )

    if (testUiWorkRunning "resultTable") {
        $script:resultTableDone.Add($action)
    } else {
        & $action
    }
}

function waitResultTable {
    # 表を作り直す仕事（resultTable）が回っていれば、その場で回し切る（表の状態を読む・変える操作の前に呼ぶ）
    if (testUiWorkRunning "resultTable") {
        completeUiWork "resultTable"
    }
}

function sortResults {
    # 列見出しのクリックでの並べ替え（昇順 → 降順 → 元の順）。ファイルの中の行を並べ替え、ファイルの順もそれに合わせる
    param (
        [System.Windows.Controls.DataGridColumn]$column
    )

    $property = $column.SortMemberPath
    if (!$property) {
        return
    }
    $script:resultSort = getNextSortState $script:resultSort $property
    # 印は押したらすぐ付ける（行の順が前と同じなら表は差し替えず、setResultItems からは付かない）
    showSortMark
    if ($null -eq $script:resultSort) {
        # 元の順（見つかった順）に戻す
        applySort "Order" $false
    } else {
        applySort $script:resultSort.Property $script:resultSort.Descending
    }
}

function getRunKind {
    # まとまり（Runs の 1 つ）の「種別」（セル・図形・本文・ファイル名など。行の Kind と同じ値）
    param (
        $group,
        $run
    )

    $location = [string]$run.Location
    if (testFileNameHit $location $run.LineNumbers[0]) {
        return ${fileNameHitKind}
    }
    return (getPlace $run.Book $location $group.AppKind).Kind
}

function getKindByLocation {
    # ファイルのヒットの場所ごとの「種別」（場所 → 種別）。種別で並べ替えるときに使う
    param (
        $group
    )

    $kinds = newNameTable
    foreach ($run in $group.Runs) {
        $location = [string]$run.Location
        if (!$kinds.ContainsKey($location)) {
            $kinds[$location] = getRunKind $group $run
        }
    }
    return $kinds
}

function prepareSortValues {
    # 並べ替えの前半。ファイルごとに、中のヒットの順（HitOrder か Rows の順）と、ファイルの順を決める値（SortValue）を決める。
    # 表の行（HitRow）は作らない（閉じたままのファイルには要らず、1 行ずつでもファイルの数だけ作ると画面が長く止まるため）。
    # 行が要るのは、開いているファイル（表の作り直しで作る）・行を作ってあるファイル（選んだ行を保つため、その行を並べ替える）・生のヒットでは並べられない列だけ
    param (
        [string]$property,
        [bool]$descending,
        [int]$totalHits
    )

    $byHit = testSortableByHit $property
    $byRows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($group in $script:groupList) {
        if ($byHit -and $group.HitCount -eq 1) {
            # ヒットが 1 件なら並べる物が無い（作ってある行もそのまま使う）。ファイルの数だけ通るので、値は関数に分けずに読む
            $group.HitOrder = $null
            $run = $group.Runs[0]
            $group.SortValue = $(if ($property -eq "Location") { [string]$run.Location }
                elseif ($property -eq "Line") { [string]$run.Lines[0] }
                elseif ($property -eq "LineNumber") { [int]$run.LineNumbers[0] }
                else { getRunKind $group $run })
            continue
        }
        $large = testSortByHitOrder $group.HitCount $totalHits
        if ($group.HitCount -eq 0 -or (!$large -and (!$byHit -or $group.Rows.Count -gt 0))) {
            # 残りの行は、今の順（HitOrder）のまま作ってから並べ替える（先に HitOrder を消すと、作った行と番号がずれる）
            ensureRows $group
            $group.HitOrder = $null
            $byRows.Add($group)
            continue
        }
        setGroupHitOrder $group $property $descending
        if ($large -and ($totalHits -le ${totalRowLimit} -or $group.RowLimit -gt ${groupRowLimit})) {
            # 「続き」で広げた上限は戻す。合計が上限を超えるときに保つのは、［すべて開く］で付けた小さい上限だけ
            $group.RowLimit = 0
        }
    }
    sortGroupRows $byRows $property $descending
    foreach ($group in $byRows) {
        $group.SortValue = $(if ($group.Rows.Count -gt 0) { $group.Rows[0].$property } else { $null })
    }
}

function restoreFoundOrder {
    # prepareSortValues の代わりに、ファイルの中のヒットとファイルの順を、見つかった順（Order）に戻す。
    # 見つかった順はヒットの並びそのものなので、値を比べずに HitOrder を外すだけでよい。行の扱い（作ってある行を並べ直すか、捨てて後で作るか）は prepareSortValues と同じ
    param (
        [int]$totalHits
    )

    $byRows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($group in $script:groupList) {
        $group.SortValue = $group.Order
        if ($null -eq $group.HitOrder -and $group.Rows.Count -eq 0) {
            continue
        }
        if ($group.HitCount -gt 1) {
            $large = testSortByHitOrder $group.HitCount $totalHits
            if (!$large -and $group.Rows.Count -gt 0) {
                # 残りの行は、今の順（HitOrder）のまま作ってから並べ直す
                ensureRows $group
                $byRows.Add($group)
            } else {
                $group.Rows.Clear()
                $group.RowRun = 0
            }
            if ($large -and ($totalHits -le ${totalRowLimit} -or $group.RowLimit -gt ${groupRowLimit})) {
                $group.RowLimit = 0
            }
        }
        $group.HitOrder = $null
    }
    sortGroupRows $byRows "Order" $false
}

function setGroupHitOrder {
    # 1 つのファイルの生のヒットを並べ替えて HitOrder に入れ、先頭のヒットの値を SortValue に入れる。作ってある行は捨てる（あとで HitOrder の順に作る）。
    # 生のヒットでは並べられない列（画面の列には無い）は、見つかった順のまま、先頭の行を 1 件だけ作って値を読む
    param (
        $group,
        [string]$property,
        [bool]$descending
    )

    $kinds = $(if ($property -eq "Kind") { getKindByLocation $group } else { $null })
    $group.HitOrder = getSortedHitOrder $group.Runs $property $descending $kinds
    $group.Rows.Clear()
    $group.RowRun = 0
    if ($null -eq $group.HitOrder) {
        ensureRows $group 1
        $group.SortValue = $group.Rows[0].$property
        return
    }
    $hit = getGroupHit $group.Runs $group.RunStarts $group.HitOrder[0]
    $group.SortValue = $(if ($property -eq "Location") { [string]$hit.Run.Location }
        elseif ($property -eq "Line") { [string]$hit.Run.Lines[$hit.Offset] }
        elseif ($property -eq "LineNumber") { [int]$hit.Run.LineNumbers[$hit.Offset] }
        else { $kinds[[string]$hit.Run.Location] })
}

function applySort {
    # ファイルの中のヒットとファイルの順を並べ替え、絞り込みを当て直して表を作り直す。閉じているファイルの行は作らない（prepareSortValues）。
    # ヒットが groupRowLimit 件を超えるファイルと、全ファイルのヒットの合計が totalRowLimit を超えるときのファイルは、「続き」で広げた上限を戻す。
    # ［すべて開く］の間は、ファイルごとの上限を配り直す（setExpandRowLimits）。
    # property が Order なら、見つかった順（並べ替える前の順）に戻す
    param (
        [string]$property,
        [bool]$descending
    )

    $totalHits = 0
    foreach ($group in $script:groupList) {
        $totalHits += $group.HitCount
    }
    markTrace "result" "並べ替え: 始め（$property・降順 $([int]$descending)・ヒットの数 $totalHits・$(getResultTraceCounts)）"
    if ($property -eq "Order") {
        restoreFoundOrder $totalHits
    } else {
        prepareSortValues $property $descending $totalHits
    }
    if ($script:expandNew) {
        [void](setExpandRowLimits $totalHits)
    }
    markTrace "result" "並べ替え: 鍵と行を作り終え"
    $sorted = sortGroupOrder $script:groupList $descending
    markTrace "result" "並べ替え: sortGroupOrder の終わり"
    $script:groupList.Clear()
    $script:groupList.AddRange($sorted)
    foreach ($group in $script:groupList) {
        # 行を作っていないファイルには、作り直す物が無い（resetShownRows と同じ判定。ファイルの数だけ通るので、ここで見て呼び出しを省く）
        if ($group.Rows.Count -gt 0 -or $group.ShownRows.Count -gt 0) {
            resetShownRows $group
        }
    }
    markTrace "result" "並べ替え: resetShownRows の終わり"
    # 絞り込みなどの仕事が回っていれば、この仕事が引き継ぐ（絞り込みも当てる。前の仕事が、始めたときの順の表で上書きすることは無い）
    startResultTableWork -Continue {
        markTrace "result" "並べ替え: 終わり（$(getResultTraceCounts)）"
        writeResultTrace
    }
}

function finishResults {
    # 検索の終わりに、表の順を整える。検索中に並べ替えていたら、あとから来た行も含めて並べ直す。
    # 表を作り直す仕事が回っていれば待たずに引き継ぎ、終わりの処理は仕事の終わりに回す（待つと、残り全部が 1 回の止まりになる）
    markTrace "result" "検索の終わり: 始め（$(getResultTraceCounts)）"
    flushResults -SkipPaneHeight
    markTrace "result" "検索の終わり: flushResults の終わり"
    if (testSortStateActive $script:resultSort) {
        applySort $script:resultSort.Property $script:resultSort.Descending
    } elseif ($script:expandNew -and (setExpandRowLimits)) {
        # 検索中に［すべて開く］を押したあとに来たファイルも、合計の上限に収める
        startResultTableWork -Continue
    }
    invokeAfterResultTable {
        updateResultPaneHeight $script:resultItems.Count
        markTrace "result" "検索の終わり: 終わり（$(getResultTraceCounts)・$(getGcTraceCounts)）"
        writeResultTrace
        traceResultDrawn "検索の終わり"
    }
}

function getCurrentHitRow {
    # 選んでいる行。見出しを選んでいるときは、そのファイルの先頭の行（プレビュー・元のファイルを開く・パスのコピーに使う）。
    # 「続き」の行を選んでいるときは、行が無い
    waitResultTable
    $item = $ui.ResultGrid.SelectedItem
    if ($item -is [MoreRowsItem]) {
        return $null
    }
    if ($item.IsFileHeader) {
        ensureRows $item 1
        if ($item.ShownRows.Count -gt 0) {
            return $item.ShownRows[0]
        }
        return $null
    }
    return $item
}

function getViewRows {
    # 表示中（絞り込み・並べ替え後）の行。閉じているファイルの行も含む（出力からは使わない。テストで、出力の準備 getExportHits の順と比べるのに使う）
    waitResultTable
    ensureAllRows
    return , (getShownHitRows $script:groupList).ToArray()
}

function getExportHits {
    # 結果をファイルに出力するときの、表に出ている分。ファイルごとに、まとまりのまま @{ Runs; Order } を並べて返す
    # （1 件ずつの値に広げるのは、書き出す司令のスレッド。search_export.ps1 の writeSearchExportShown が expandHitRuns で。画面のスレッドでは作らない）。
    #   並べ替えていて上限を超えていない: 表の順（ファイルの順 → ファイルの中は Order の番号の順。getExportHitOrder）。行の部品（HitRow）は新しく作らない
    #   それ以外: 検索の順（ファイルの見つかった順 → ファイルの中の見つかった順。Order は $null）。
    #            上限を超えているときは溢れの続きとして書くので並べ替えは当てない。絞り込みはファイル名で、ファイルごとに決まる
    param (
        [bool]$truncated,
        [string]$filterText,
        [bool]$sorted = $false
    )

    waitResultTable
    markTrace "result" "出力の準備: 始め（表の順 $([int]($sorted -and !$truncated))・$(getResultTraceCounts)）"
    $parts = New-Object 'System.Collections.Generic.List[object]'
    $byTable = ($sorted -and !$truncated)
    $groups = $script:groupList
    if (!$byTable) {
        # Order は見つかった順の番号（0 から続く。newFileGroup）なので、その位置に置けば並ぶ（Sort-Object はファイルが多いと 0.5 秒を超える）
        $groups = New-Object 'object[]' $script:groupList.Count
        foreach ($group in $script:groupList) { $groups[$group.Order] = $group }
    }
    $all = ($filterText -eq "")
    foreach ($group in $groups) {
        if ($all -or (testHitFilter $group.Book $filterText)) {
            $order = $null
            if ($byTable) {
                $order = getExportHitOrder $group.HitCount $group.HitOrder $group.Rows
            }
            # 書き出しは司令のスレッドで後から読むので、まとまりの一覧は写しを渡す
            $parts.Add(@{ Runs = $group.Runs.ToArray(); Order = $order })
        }
    }
    markTrace "result" "出力の準備: 終わり（ファイルの数 $($parts.Count)）"
    return , $parts.ToArray()
}

function getSelectedRows {
    # 選んでいる行を表の順に返す。見出しを選んでいるときは、そのファイルの行（絞り込みに合うもの）をすべて含める
    waitResultTable
    $selected = New-Object 'System.Collections.Generic.HashSet[object]'
    foreach ($item in $ui.ResultGrid.SelectedItems) {
        [void]$selected.Add($item)
    }
    markTrace "result" "選んだ行を集める: 始め（選んだ項目の数 $($selected.Count)・$(getResultTraceCounts)）"
    $rows = New-Object 'System.Collections.Generic.List[object]'
    foreach ($group in $script:groupList) {
        $whole = $selected.Contains($group)
        if ($whole) {
            ensureRows $group
        }
        foreach ($row in $group.ShownRows) {
            if ($whole -or $selected.Contains($row)) {
                $rows.Add($row)
            }
        }
    }
    markTrace "result" "選んだ行を集める: 終わり（行の数 $($rows.Count)）"
    return , $rows.ToArray()
}

function getShownHitCount {
    # 絞り込みに合う行の数
    $count = 0
    foreach ($group in $script:groupList) {
        $count += $group.ShownCount
    }
    return $count
}
# ---- イベント ----

# 表示用（強調セグメント・DisplayLine・セル番地・「場所」の列の表記）は、行が画面に出るときだけ作る（件数が多くても軽い）。
# HitRow.Prepare は1回だけ実行し、作った値は PropertyChanged で反映する
$ui.ResultGrid.Add_LoadingRow({
    param ($s, $e)
    if ($e.Row.Item -is [HitRow]) { prepareHitRow $e.Row.Item }
})

# 並べ替えは表（DataGrid）に任せず、ファイルごとに行う（任せると見出しと行が混ざって並ぶ）
$ui.ResultGrid.Add_Sorting({
    param ($sender, $e)
    $e.Handled = $true
    safe { sortResults $e.Column }
})

# 見出しの行をクリックすると閉じる・開く（Shift・Ctrl を押しながらのクリックは、複数を選ぶための操作なので切り替えない）。
# MouseLeftButtonUp は押された要素にしか届かない（外側の DataGrid では受け取れない）ため、外側から順に届く
# PreviewMouseUp で受ける。行を選ぶ処理が済んでから表の中身を入れ替えるよう、開閉は画面の処理のあとに行う
$ui.ResultGrid.AddHandler([System.Windows.UIElement]::PreviewMouseUpEvent, [System.Windows.Input.MouseButtonEventHandler] {
    param ($sender, $e)
    # 修飾キーは列挙型の値で比べる（文字列 "None" と比べると、押していなくても真になる）
    if ($e.ChangedButton -ne [System.Windows.Input.MouseButton]::Left -or
            [System.Windows.Input.Keyboard]::Modifiers -ne [System.Windows.Input.ModifierKeys]::None) {
        return
    }
    $element = $e.OriginalSource
    while ($element -and !($element -is [System.Windows.Controls.DataGridRow])) {
        $element = [System.Windows.Media.VisualTreeHelper]::GetParent($element)
    }
    if ($element -and ($element.Item.IsFileHeader -or $element.Item -is [MoreRowsItem])) {
        $script:clickedItem = $element.Item
        [void]$ui.ResultGrid.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Input, [Action]{
            safe { [void](activateResultItem $script:clickedItem) }
        })
    }
}, $true)

$ui.ExpandAllButton.Add_Click({ safe { setAllFileGroupsExpanded $true } })
$ui.CollapseAllButton.Add_Click({ safe { setAllFileGroupsExpanded $false } })
