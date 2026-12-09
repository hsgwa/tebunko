# 検索結果の組み立てと、インデックスの有無・件数（検索そのものは content_index_search.ps1）。

function toResultLine {
    # 検索結果1件を "ファイル名<TAB>場所<TAB>種別<TAB>行番号<TAB>該当行" に整形する。場所・種別は場所ごとの表記（describePlace。画面の見出しの要約と同じ）。
    # Excelに貼り付けたとき、該当行の各セルが元の列の順（5列目 = A列）に並ぶようにする
    param (
        [string]$book,
        [string]$location,
        [int]$lineNumber,
        [string]$line
    )

    if ((getContentIndexFileKind $book) -eq "Excel") {
        # セル内改行を戻す（改行を含むセルは " で囲まれているため、貼り付けても1セルのまま）
        $line = $line.Replace(${cellNewLine}, "`n")
    } else {
        # Word・PowerPointの行（段落、または表の1行をタブ区切りにしたもの）は " で囲まれていない。
        # Excelは " で始まるセルを囲みの " と解釈して後続がずれるため、そのセルだけ " で囲む
        $line = @($line.Split("`t") | ForEach-Object {
            if ($_.StartsWith('"')) { '"' + $_.Replace('"', '""') + '"' } else { $_ }
        }) -join "`t"
    }
    # ファイル名検索のヒットは、場所と行番号を空、種別を「ファイル名」にする
    if (testFileNameHit $location $lineNumber) {
        return "${book}`t`t${fileNameHitKind}`t`t${line}"
    }
    # 場所（シート名）にタブ・改行が入っていると、列・行が分かれてしまうためスペースにする
    # （Excelのシート名はタブ・改行を含められる）
    $described = describePlace $book $location
    $place = [regex]::Replace($described.Place, '[\x00-\x1F]', " ")
    return "${book}`t${place}`t$($described.Kind)`t${lineNumber}`t${line}"
}

function toResultHeader {
    # 検索結果の見出し行 "ファイル名<TAB>場所<TAB>種別<TAB>行<TAB>A<TAB>B…" を返す（列名は columnCount 列分）
    param (
        [int]$columnCount
    )

    $names = New-Object System.Collections.Generic.List[string]
    $names.AddRange([string[]]@("ファイル名", "場所", "種別", "行"))
    for ($i = 1; $i -le $columnCount; $i++) {
        $names.Add((toColumnName $i))
    }
    return ($names -join "`t")
}


# 検索で読んだ本文インデックスのファイルの内容を残しておく量の上限（文字数。1 文字 2 バイトのため約 128MB）
${searchCacheMaxChars} = 64000000

function newTsvTextCache {
    # 検索で読んだ本文インデックスのファイルの内容を、次の検索で使い回すための入れ物を作る（画面が 1 つ持ち、検索のたびに searchContentIndex に渡す）。
    # 2 回目以降の検索ではファイルを開かない。更新日時・サイズが列挙したときと違う本文インデックスのファイル（書き直した等）は読み直す。
    # 並列検索の各スレッドから使うため、中身は ConcurrentDictionary。
    #   Texts: 本文インデックスのファイルの \\?\ 付きのパス → @(更新日時（UTC の Ticks）, サイズ, 内容, 場所の一覧, 最後に使った世代) / Chars: 残している文字数 / MaxChars: 上限
    #   Generation: 今の世代（検索 1 回ごとに trimTsvTextCache が 1 つ進める）
    param (
        [long]$maxChars = ${searchCacheMaxChars}
    )

    return @{
        Texts      = New-Object 'System.Collections.Concurrent.ConcurrentDictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        Chars      = [long[]]::new(1)
        MaxChars   = $maxChars
        Generation = [long[]]::new(1)
    }
}

# 検索の後、キャッシュがこの割合を超えていたら、空きを作る（次の検索で新しく読んだものが入るように）
${searchCacheKeepRatio} = 0.9

function trimTsvTextCache {
    # 検索 1 回の後に呼ぶ（検索の司令のスレッド）。上限の keepRatio を超えていたら、今の世代で使わなかったものを、
    # 古い世代から追い出す（消した本文インデックスのファイル・検索しなくなったフォルダの分）。今の世代で使ったものは残す
    # （毎回同じ本文インデックスのファイルを順に読むため、使った順だけで追い出すと、上限より大きいインデックスでは何も残らない）。
    # 最後に世代を 1 つ進める。追い出した数を返す
    param (
        $cache,
        [double]$keepRatio = ${searchCacheKeepRatio}
    )

    $removed = 0
    [System.Threading.Monitor]::Enter($cache)
    try {
        $current = $cache.Generation[0]
        $limit = [long]($cache.MaxChars * $keepRatio)
        if ($cache.Chars[0] -gt $limit) {
            $old = @($cache.Texts.GetEnumerator() | Where-Object { $_.Value[4] -lt $current } | Sort-Object { $_.Value[4] })
            foreach ($item in $old) {
                if ($cache.Chars[0] -le $limit) {
                    break
                }
                $entry = $null
                if ($cache.Texts.TryRemove($item.Key, [ref]$entry)) {
                    $cache.Chars[0] -= $entry[2].Length
                    $removed++
                }
            }
        }
        $cache.Generation[0] = $current + 1
    } finally {
        [System.Threading.Monitor]::Exit($cache)
    }
    return $removed
}

# 検索の要求の番号（画面を開いている間、要求ごとに増える）
$script:searchRequestNumber = 0

function newSearchRequest {
    # 検索の要求 1 つを作る（画面が作り、検索の司令のスレッド（SearchService）が invokeSearchRequest で実行する）。
    # 画面と司令のスレッドの両方から読み書きするため、Synchronized の hashtable にする。
    #   画面が書く: 検索条件・Stop（取り消し）
    #   司令が書く: Narrowed（前の検索のヒットだけを照合し直して答えたか）・NarrowReason（絞るかの判定の符号。前の検索の記録を渡さないときは $null）・Queue（ヒット）・Done / Total / IndexTotal / Scanned（進み具合）・Folders・GramUsed（gram 索引で絞ったか）・GramRecords（gram 索引を行まで引いた区画の候補の記録の数の合計。行まで引かなかったときは $null。計測が読む）・GramStale（gram 索引の目録が無いインデックスを照合した。画面が裏で索引を作る）・Truncated（上限を超えた。数えている途中でも立つ）/ HitTotal（上限を超えた分も含む件数。数えている途中は今までの件数。中止・総数の時間切れは -1）/ CountTimeout / ContentIndexFiles（照合した本文インデックスのファイルの一覧。出力で上限を超えた分を照合し直すのに使う）/ FileNames・FileNamesStamp（IncludeFileNames のとき、照合したファイル名の対象と取り込み一覧の印。searchRequestFileNames）/ Cancelled / Error・Skipped（飛ばした本文インデックスのファイルのパス）・Finished
    #   workDir: gram 索引を探すワークスペース（司令のスレッドは lib.ps1 を読み込んだときのワークスペースを覚えているため、画面から渡す）
    param (
        [string]$word,
        [bool]$simpleMatch,
        $folders,
        [int]$limit,
        [hashtable]$option = @{},
        [string]$workDir = $workspace.Dir
    )

    $script:searchRequestNumber++
    return [hashtable]::Synchronized(@{
        Number = $script:searchRequestNumber
        Word = $word; SimpleMatch = $simpleMatch; Folders = $folders; Limit = $limit; WorkDir = $workDir
        CaseSensitive = [bool]$option.CaseSensitive; FileFilter = (newFileKindFilter $option.FileKinds)
        IncludeShapes = ($option.IncludeShapes -ne $false); IncludeComments = ($option.IncludeComments -ne $false)
        IncludeFileNames = [bool]$option.IncludeFileNames; IncludeFolderNames = [bool]$option.IncludeFolderNames; FileNames = $null; FileNamesStamp = ""
        GramUsed = $false; GramRecords = $null; GramStale = $false; Narrowed = $false; NarrowReason = $null
        Queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        Stop = $false; Finished = $false; Done = 0; Total = -1; IndexTotal = -1; Scanned = 0
        Truncated = $false; HitTotal = 0; CountTimeout = $false; ContentIndexFiles = $null; Cancelled = $false; Error = $null; Skipped = @()
    })
}

function initSearchOverflow {
    # 前の検索のあとに残った一時ファイル（出力の本文の一時ファイルなど。search_overflow\<PID>）を消す。上限を超えた分は書き溜めない
    param (
        $own
    )

    [void](removeSearchOverflow (getSearchOverflowPidDir $own.TmpRoot) $own.TmpRoot)
}

function invokeSearchRequest {
    # 検索の要求を実行する（invokeSearchRequestBody）。処理の記録（shared/core/trace.ps1）の search の、司令のスレッドの分の始めと終わりを控える。
    # 終わりの名前には抜けた理由（error・cancelled・narrow〈前の検索のヒットだけを照合し直した〉・done）を付ける。
    # 書くのは、画面が見る Finished が立ったあと（画面を待たせない）
    param (
        [hashtable]$request,
        $pool = $null,
        $cache = $null,
        $narrowState = $null,
        $segmentCache = $null
    )

    markTrace "search" "司令: 受け取り"
    invokeSearchRequestBody $request $pool $cache $narrowState $segmentCache
    $reason = if ($request.Error) { "error" } elseif ($request.Cancelled) { "cancelled" } elseif ($request.Narrowed) { "narrow" } else { "done" }
    markTrace "search" "司令: 終わり ($reason)"
    if (testTrace "search") {
        writeTrace "search" ([Workspace]::new($request.WorkDir).TraceDir)
    }
}

function setSearchResult {
    # searchContentIndex の結果（総数・打ち切り・件数・時間切れ・取り消し・飛ばしたファイル）を要求に入れる
    param (
        [hashtable]$request,
        $result
    )

    $request.Total = $result.Total
    $request.Truncated = $result.Truncated
    $request.HitTotal = $result.HitTotal
    $request.CountTimeout = $result.CountTimeout
    $request.Cancelled = $result.Cancelled
    $request.Skipped = @($result.Skipped)
}

function getSearchedFiles {
    # 列挙したすべての本文インデックスのファイル（gram 索引で絞る前）を返し、要求の GramStale（目録の無いインデックスを照合したか）を決める。
    # GramStale は、gram 索引で 1 つも絞れなかった検索でだけ見る（testGramTocMissing。絞れた検索で目録を見て遅くしないため）
    param (
        [hashtable]$request,
        $index,
        $own   # 要求の WorkDir の Workspace
    )

    $allFiles = @(if ($index.All) { $index.All } else { $index.ContentIndexFiles })
    $request.GramStale = (!$request.GramUsed -and (testGramTocMissing $allFiles $own.IndexDir $own.GramDir))
    return , $allFiles
}

# ファイル名検索で読んだ取り込み一覧の「済」「失敗」の相対パスと失敗の理由（検索の司令のスレッドが持つ。取り込み一覧の場所と更新日時・大きさが同じあいだ使い回す）
$script:searchFileNameCache = @{ Path = ""; Stamp = ""; RelPaths = $null; Errors = $null }

function getFileNameStamp {
    # ファイル名検索が読んだ取り込み一覧が変わったかを比べる印（"更新日時の Ticks|大きさ"）。無い・読めないときは空
    param (
        [string]$path
    )

    try {
        $info = [System.IO.FileInfo]::new($path)
        if (!$info.Exists) { return "" }
        return "{0}|{1}" -f $info.LastWriteTimeUtc.Ticks, $info.Length
    } catch {
        return ""
    }
}

function testFileNameStampChanged {
    # ワークスペース workDir の取り込み一覧が、印 stamp（getFileNameStamp）を取った時から変わったか（出力の照合し直し・前の結果の使い回しで使う）
    param (
        [string]$workDir,
        [string]$stamp
    )

    return !([string]::Equals((getFileNameStamp ([Workspace]::new($workDir).StatusFile)), $stamp, [System.StringComparison]::Ordinal))
}

function readIngestedRelPaths {
    # 取り込み一覧（readStatusFile）の、状態が「済」と「失敗」の行の相対パスを返す。@{ RelPaths; Errors; Stamp } を返す。
    # Errors は「失敗」の行の相対パス → 取り込み一覧の「エラー」の列（大文字・小文字を区別しない）。
    # 取り込み一覧が無い・読めないときは RelPaths が空（ファイル名の照合だけを飛ばし、本文の検索は続ける）
    param (
        [string]$path
    )

    $stamp = getFileNameStamp $path
    $cache = $script:searchFileNameCache
    if ($stamp -ne "" -and [string]::Equals($cache.Stamp, $stamp, [System.StringComparison]::Ordinal) -and
        [string]::Equals($cache.Path, $path, [System.StringComparison]::OrdinalIgnoreCase)) {
        return @{ RelPaths = $cache.RelPaths; Errors = $cache.Errors; Stamp = $stamp }
    }
    $relPaths = New-Object System.Collections.Generic.List[string]
    $errors = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    try {
        foreach ($row in (readStatusFile $path).Rows.Values) {
            if ($row.状態 -eq ${stateDone}) {
                $relPaths.Add($row.相対パス)
            } elseif ($row.状態 -eq ${stateFailed}) {
                $relPaths.Add($row.相対パス)
                $errors[$row.相対パス] = [string]$row.エラー
            }
        }
    } catch {
        return @{ RelPaths = [string[]]@(); Errors = $errors; Stamp = "" }
    }
    $script:searchFileNameCache = @{ Path = $path; Stamp = $stamp; RelPaths = $relPaths.ToArray(); Errors = $errors }
    return @{ RelPaths = $script:searchFileNameCache.RelPaths; Errors = $errors; Stamp = $stamp }
}

function searchRequestFileNames {
    # 要求の IncludeFileNames がオンなら、取り込み一覧のファイル名を照合し（searchFileNames）、表に入る分のヒットを要求の Queue（と collected）に入れる。
    # 照合した対象と取り込み一覧の印を要求の FileNames・FileNamesStamp に入れる（出力で上限を超えた分を照合し直す・前の検索の結果を使い回すときに使う）。
    # ヒットの数（上限を超えた分を含む）を返す。オフのとき・中止したときは 0
    param (
        [hashtable]$request,
        $folders,
        $own,   # 要求の WorkDir の Workspace
        $collected
    )

    if (!$request.IncludeFileNames) { return 0 }
    $root = resolveContentIndexRoot $own.IndexDir
    if ($null -eq $root) { return 0 }
    $ingested = readIngestedRelPaths $own.StatusFile
    $request.FileNames = selectFileNameTargets $ingested.RelPaths $folders $own.IndexDir $ingested.Errors
    $request.FileNamesStamp = $ingested.Stamp
    $found = searchFileNames $request.FileNames $request.Word $request.SimpleMatch $request.CaseSensitive $request.FileFilter $root $request.Limit $request `
        -folderNames ([bool]$request.IncludeFolderNames)
    if ($found.Cancelled) { return 0 }
    foreach ($hit in $found.Hits) {
        $request.Queue.Enqueue($hit)
        if ($null -ne $collected) { $collected.Add($hit) }
    }
    $request.HitTotal = $found.Count
    if ($request.Limit -gt 0 -and $found.Count -gt $request.Limit) { $request.Truncated = $true }
    return $found.Count
}

function invokeSearchRequestBody {
    # 検索の要求（newSearchRequest）を実行し、ヒットと進み具合を要求に少しずつ入れる。最後に Finished を立てる。
    # 例外は投げずに Error に入れる。始める前に取り消されていたら（次の要求が来た等）、何もせずに Cancelled にする。    #   pool : 照合のプール（newContentIndexWorkerPool）。$null なら searchContentIndex が必要なときだけ作る
    #   cache: 読んだ本文インデックスのファイルの内容の入れ物（newTsvTextCache）
    #   narrowState: 前の検索の結果の入れ物（@{ Record = $null }。search_narrow.ps1。$null なら使い回さない）・segmentCache: gram 索引の区画の入れ物（newGramSegmentCache。$null 可）
    param (
        [hashtable]$request,
        $pool = $null,
        $cache = $null,
        $narrowState = $null,
        $segmentCache = $null
    )

    try {
        if ($request.Stop) {
            $request.Cancelled = $true
            return
        }
        $word = $request.Word
        $folders = $request.Folders
        $own = [Workspace]::new($request.WorkDir)
        initSearchOverflow $own
        # 語が前の語を含む形で長くなったときは、前のヒットの行だけを照合し直す（本文インデックスのファイルは読まない）
        if ($null -ne $narrowState -and (tryNarrowSearch $request $narrowState)) {
            return
        }
        # gram 索引で、検索語のすべての 2-gram を含むファイルだけに絞る（使えなければ $null。そのとき中で列挙した結果 enumerated を使い回す）
        $enumerated = @{ Index = $null }
        $index = getGramContentIndexFiles $word $request.SimpleMatch $folders -indexRoot $own.IndexDir -gramRoot $own.GramDir `
            -onProgress { param ($count) $request.Scanned = $count } -stopSignal $request -segmentCache $segmentCache -enumerated $enumerated
        $request.GramUsed = ($null -ne $index); $request.GramRecords = $(if ($null -ne $index) { $index.Gram.Records })
        markTrace "search" "司令: gram 索引で絞り終え"
        # gram 索引の絞り込みの途中で止められたとき、$null を受けて全部の列挙に進まない
        if ($request.Stop) {
            $request.Cancelled = $true
            return
        }
        if ($null -eq $index) { $index = $enumerated.Index }
        if ($null -eq $index) {
            # 途中の件数を画面に伝える（止まって見えないように）
            $index = getContentIndexFiles $folders { param ($count) $request.Scanned = $count } -stopSignal $request
        }
        markTrace "search" "司令: ファイルの列挙の終わり"
        # 列挙の途中で止められたとき、照合に進まない
        if ($request.Stop) {
            $request.Cancelled = $true
            return
        }
        $allFiles = getSearchedFiles $request $index $own
        $collected = if ($null -ne $narrowState -and $request.Limit -gt 0) { New-Object System.Collections.Generic.List[object] } else { $null }
        $request.Folders = $index.Folders
        $request.Total = $index.ContentIndexFiles.Count
        $request.IndexTotal = $index.ContentIndexFiles.Count
        $request.ContentIndexFiles = $index.ContentIndexFiles
        $result = searchContentIndex $word $index.ContentIndexFiles $request.SimpleMatch $request.Limit -headCount (searchRequestFileNames $request $folders $own $collected) `
            -caseSensitive $request.CaseSensitive -fileFilter $request.FileFilter -cache $cache -includeShapes $request.IncludeShapes -includeComments $request.IncludeComments -pool $pool `
            -onProgress {
            param ($done, $total, $newHits, $hitTotal)
            foreach ($hit in $newHits) {
                $request.Queue.Enqueue($hit)
                if ($null -ne $collected) { $collected.Add($hit) }
            }
            $request.Total = $total
            $request.Done = $done
            # 数えている途中でも、上限を超えたことと今までの件数を画面に伝える
            $request.HitTotal = $hitTotal
            if ($request.Limit -gt 0 -and $hitTotal -gt $request.Limit) { $request.Truncated = $true }
        } -stopSignal $request
        markTrace "search" "司令: searchContentIndex の終わり"
        setSearchResult $request $result
        if ($null -ne $narrowState -and !$request.Cancelled) {
            updateSearchRecord $request $narrowState $folders $allFiles $collected
        }
    } catch {
        $request.Error = $_.Exception.Message
    } finally {
        $request.Finished = $true
    }
}

# 検索の用意（invokeSearchPrewarm）で探す語。私用領域の文字なので、本文インデックスに入っていることはまず無い（入っていても本文は読まない）
${searchPrewarmWord} = [string][char]0xE000 + [char]0xE001 + [char]0xE002

function invokeSearchPrewarm {
    # 検索の司令のスレッドを始めたときに 1 回だけ、本文を読まない空の検索を通しておく（画面を開いてから利用者が語を打つ間に済ませる）。
    # 1 回目の検索の時間の多くは、関数を初めて動かす分と、ディレクトリと gram 索引の区画を初めて開く分のため、それを先に済ませる:
    # 本文インデックスのファイルの列挙・gram 索引の目録と区画を開く（segmentCache に読んだ中身を残す）・照合の用意（正規表現と絞り込みの条件を作る）・
    # 照合の関数を司令のスレッドと照合のプールの全部のスレッドで 1 回ずつ動かす（invokeSearchMatchPrewarm。メモリの中の小さな本文だけを照合する。
    # C# の部品があれば、メモリの中の小さな区画で、行まで引く道と候補の行だけを読む照合の道も通す。invokeSearchNativePrewarm）。
    # 何も書かない（溢れの置き場も消さない・処理の記録も書かない・設定も読み書きしない）。本文インデックスのファイルは読まない（照合には空の一覧を渡す）。
    #   own         : 探すワークスペース（Workspace）。検索対象は、インデックスの置き場の直下のインデックス名ごと（画面の本物の検索と同じ形・同じ切れ目）
    #   pool        : 照合のプール（$null 可）
    #   segmentCache: newGramSegmentCache（本当の検索と同じものを渡す）
    #   stopSignal  : Stop を持つもの。立ったら、インデックス名 1 つの列挙・区画を開く切れ目で止める（本当の検索の要求が来たとき・閉じるとき）
    # 失敗しても例外を投げない（本当の検索はそのまま行う）。最後まで通したら $true、止められた・失敗したら $false
    param (
        $own,
        $pool = $null,
        $segmentCache = $null,
        $stopSignal = $null
    )

    try {
        $folders = @(getSearchPrewarmTargets $own)
        $enumerated = @{ Index = $null }
        $index = getGramContentIndexFiles ${searchPrewarmWord} $true $folders -indexRoot $own.IndexDir -gramRoot $own.GramDir -stopSignal $stopSignal -segmentCache $segmentCache -enumerated $enumerated
        if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
        if ($null -eq $index -and $null -eq $enumerated.Index) {
            # gram 索引を使えない（置き場が無い等）ときも、列挙だけは通しておく
            [void](getContentIndexFiles $folders -stopSignal $stopSignal)
            if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
        }
        [void](searchContentIndex ${searchPrewarmWord} ([hashtable[]]@()) $true 1 -pool $pool -stopSignal $stopSignal)
        if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
        # 照合の用意が $false でも、止められたのでなければ（C# の部品の用意だけを通せなかった）、下の片付けは行う
        $matched = invokeSearchMatchPrewarm $pool $stopSignal
        if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
        # 用意で作った一時のもの（関数を初めて動かしたときのもの・照合の用意の中身）を、利用者が語を打つ前に片付ける
        # （残すと、1 回目と 2 回目以降の検索の途中でガベージコレクションが起き、その分だけ遅くなる）。
        # 全部のスレッドを止める回収にしない（blocking を $false にし、できれば裏で回収する）。語を打ち始めた後に用意が終わっても、画面を止めないため
        [System.GC]::Collect(2, [System.GCCollectionMode]::Forced, $false)
        return [bool]$matched
    } catch {
        return $false
    }
}

# 照合の用意で照合する、メモリの中だけの本文インデックスのファイルのパス（開かない。この用意だけの読んだ内容の入れ物に中身を入れて渡す）
${searchPrewarmMatchPath} = "\\?\tebunko-search-prewarm\content_index.xlsx.001.tsv"

function newSearchPrewarmMatchInput {
    # 照合の用意（invokeSearchMatchPrewarm）で照合するものを作る: @{ Files（本文インデックスのファイル 1 つの要素の並び）; Cache（その中身だけを入れた読んだ内容の入れ物）; Search（newSearchRegex） }。
    # 中身は、用意の語（searchPrewarmWord）を含む行と含まない行を持つ、正しい形の小さな本文インデックス（照合が行を作る道まで通る）。
    # 要素の更新日時と大きさを入れ物の中身と同じにするので、照合はファイルを開かずに入れ物の中身を使う
    $text = convertToContentIndexText @(@{ Name = "prewarm.xlsx"; Places = @(@{ Place = "S"; Text = "a`t${searchPrewarmWord}`nb`tc" }) })
    $item = @{ Path = ${searchPrewarmMatchPath}; Root = "\\?\tebunko-search-prewarm"; RelPath = "content_index.xlsx.001.tsv"; RelDir = ""; Ticks = 0L; Size = 0L }
    $cache = newTsvTextCache
    addContentIndexCacheEntry $cache $item $text $null
    return @{ Files = [hashtable[]]@($item); Cache = $cache; Search = (newSearchRegex ${searchPrewarmWord} $true $false) }
}

function newSearchPrewarmGramInput {
    # C# の部品の用意（invokeSearchNativePrewarm）で行まで引く、メモリの中だけの 記録まで の区画を作る:
    # @{ Stream（MemoryStream）; Layout（queryNativeGramSegment に渡す部分の場所）; Clauses（節ごとの 2-gram） }。
    # 文書 1 つ（記録 3 つ。記録 1・2 が場所 1 つの中身）・2-gram 2 つ（2-gram 1 は記録 1・2、2-gram 2 は記録 2 に出る。記録の一覧の塊は Deflate）・
    # 記録の表・場所の表を持つ。C# は記録の一覧を戻して積（記録 2）を取り、記録の表と場所の表から道しるべ（RecordRange）を作る道まで通る。
    # 形は docs/design/index-data/gram-index.md の「記録の一覧（RECL）」「記録の表（REC2）」「場所の表（PLA2）」。C# が読む部分だけを並べる（見出しは無い）
    $stream = New-Object System.IO.MemoryStream
    $writer = New-Object System.IO.BinaryWriter($stream)
    $layout = @{ FileCount = 1; GramCount = 2 }
    # 文書の記録の数・辞書（2-gram の値の昇順）・文書の一覧の始まり・文書の一覧
    $layout.RecordsPos = $stream.Position; $writer.Write([int]3)
    $layout.GramsPos = $stream.Position; $writer.Write([uint32]1); $writer.Write([uint32]2)
    $layout.OffsetsPos = $stream.Position; foreach ($start in @(0, 1, 2)) { $writer.Write([int]$start) }
    $layout.PostingsPos = $stream.Position; $writer.Write([int]0); $writer.Write([int]0)
    # 記録の一覧: 千分率・よく出る 2-gram の数・塊の始まり・塊（項目 = バイトの数・前との差から 1 を引いた値の並び）
    $blocks = @((newSearchPrewarmRecordBlock ([byte[]]@(2, 1, 0))), (newSearchPrewarmRecordBlock ([byte[]]@(1, 2))))
    $layout.RecordListPos = $stream.Position
    $writer.Write([int]${gramFrequentPermille}); $writer.Write([int]0)
    $writer.Write([long]0); $writer.Write([long]$blocks[0].Length); $writer.Write([long]($blocks[0].Length + $blocks[1].Length))
    foreach ($block in $blocks) { $writer.Write($block) }
    $layout.RecordListLength = $stream.Position - $layout.RecordListPos
    # 記録の表: 点の間隔・文書ごとの点の始まり・点の文字の位置
    $layout.RecordTablePos = $stream.Position
    foreach ($value in @(${gramRecordPointInterval}, 0, 1, 0)) { $writer.Write([int]$value) }
    $layout.RecordTableLength = $stream.Position - $layout.RecordTablePos
    # 場所の表: 文書ごとの場所の始まり・場所（始まりの記録・終わりの記録・文字の始まり・文字の長さ）・文字の並び
    $text = [System.Text.Encoding]::UTF8.GetBytes("ファイル名=prewarm.xlsx`nシート=S")
    $layout.PlaceTablePos = $stream.Position
    foreach ($value in @(0, 1, 1, 3, 0, $text.Length)) { $writer.Write([int]$value) }
    $writer.Write($text)
    $layout.PlaceTableLength = $stream.Position - $layout.PlaceTablePos
    $writer.Flush()
    return @{ Stream = $stream; Layout = $layout; Clauses = [object[]]@(, [uint32[]]@(1, 2)) }
}

function newSearchPrewarmRecordBlock {
    # 記録の一覧の Deflate の塊（頭の 01・可変長の符号で中身の長さ・生の Deflate）を作る。中身は 128 バイト未満（長さの符号が 1 バイト）
    param (
        [byte[]]$content
    )

    $compressed = New-Object System.IO.MemoryStream
    try {
        $deflate = New-Object System.IO.Compression.DeflateStream($compressed, [System.IO.Compression.CompressionMode]::Compress, $true)
        try { $deflate.Write($content, 0, $content.Length) } finally { $deflate.Dispose() }
        return , [byte[]](@([byte]1, [byte]$content.Length) + $compressed.ToArray())
    } finally {
        $compressed.Dispose()
    }
}

# C# の部品の用意で、候補の行だけを読む照合に渡すパス。searchPrewarmMatchPath と同じ \\?\ の仮のパスで、ありえない場所なので開けない
# （照合は開けずに読めなかった道で返る。ファイルは読まない）
${searchPrewarmRangePath} = "\\?\tebunko-search-prewarm-range\content_index.xlsx.001.tsv"

function invokeSearchNativePrewarm {
    # 照合の用意（invokeSearchMatchPrewarm）の続き。C# の部品（native。getNativeCore の結果）で、gram 索引を行まで引く道（記録の一覧を Deflate から戻す・
    # 記録の表と場所の表を読む）と、候補の行だけを途中から読む照合の道（MatchRequest.Range）を 1 回ずつ通し、関数を初めて動かす分と Deflate を初めて使う分を
    # 利用者が語を打つ間に済ませる（空の検索の語はどの区画にも無く、照合のファイルにも道しるべが無いので、この 2 つの道は通らない）。
    # 引くのはメモリの中の小さな区画（newSearchPrewarmGramInput）。照合には、引いた道しるべを、ありえないパス（searchPrewarmRangePath）に付けて渡し、
    # 開けずに読めなかった道（RangeFailed）で返す。ファイルは読まない・書かない。結果は捨てる。
    # 最後まで通したら $true。行まで引けなかった・例外は $false（用意の続きはそのまま行う）。native が $null（DLL なし）なら何もせず $true
    param (
        $native,
        $search
    )

    if ($null -eq $native) { return $true }
    try {
        $gram = newSearchPrewarmGramInput
        try { $answer = queryNativeGramSegment $native $gram.Stream $gram.Layout $gram.Clauses $true } finally { $gram.Stream.Dispose() }
        $range = $null
        if (!$answer.Done -or !(getGramRecordRanges $answer).TryGetValue(0, [ref]$range)) { return $false }
        $item = @{ Path = ${searchPrewarmRangePath}; Root = "\\?\tebunko-search-prewarm-range"; RelPath = "content_index.xlsx.001.tsv"; RelDir = ""; Ticks = 0L; Size = 0L; Range = $range }
        $request = newNativeMatchRequest $native $search.Regex $search.TextRegex $search.ScanMode $null $null $null -1 $null 0 64
        [void](matchNativeContentIndexRange $native $request $item $null 0 $false 0 0)
        return $true
    } catch {
        return $false
    }
}

# 照合の用意で、照合のプールの各スレッドが動かすスクリプト。全部の仕事が始まるまで待ってから照合する
# （1 つのスレッドが続けて 2 つの仕事を受けず、プールの全部のスレッドが作られて照合の関数を動かすように。待つのは止める合図が立つか 2 秒まで。
# 2 秒で全部がそろわなければ、そろわないまま照合する。全部のスレッドが作られるのは最善努力で、保証しない）
${searchPrewarmWorkerScript} = {
    param ($files, $regex, $textRegex, $scanMode, $cache, $native, $arrived, $stopSignal)
    [void]$arrived.Signal()
    $waited = [System.Diagnostics.Stopwatch]::StartNew()
    while (!$arrived.Wait(20)) {
        if (($null -ne $stopSignal -and $stopSignal.Stop) -or $waited.ElapsedMilliseconds -ge 2000) { break }
    }
    [void](searchContentIndexFiles $files 0 $files.Count $regex -1 $textRegex $scanMode $cache $null $null $null $stopSignal $null 0 64 $native)
}

function invokeSearchMatchPrewarm {
    # 用意の空の検索（invokeSearchPrewarm）の続き。照合の関数（PowerShell の道と C# の部品）を、司令のスレッドと照合のプール（pool。$null 可）の
    # 全部のスレッドで 1 回ずつ動かす。1 回目の検索で、プールのスレッドを作る・関数を初めて動かす・C# の部品を初めて呼ぶ分を、利用者が語を打つ間に済ませる。
    # 照合するのはメモリの中の小さな本文インデックス（newSearchPrewarmMatchInput）だけで、ファイルは開かない・読まない・書かない。結果は捨てる。
    # 司令のスレッドでは、続けて C# の部品の用意（invokeSearchNativePrewarm）も通す（通せなくてもプールの用意は行い、最後に $false を返す）。
    # stopSignal（Stop を持つもの。$null 可）が立ったら、切れ目で止めて $false。最後まで通したら $true。プールの仕事が失敗したら例外（呼ぶ側が $false にする）
    param (
        $pool = $null,
        $stopSignal = $null
    )

    $prewarmInput = newSearchPrewarmMatchInput
    $search = $prewarmInput.Search
    $native = getNativeCore
    [void](searchContentIndexFiles $prewarmInput.Files 0 $prewarmInput.Files.Count $search.Regex -1 $search.TextRegex $search.ScanMode $prewarmInput.Cache $null $null $null $stopSignal $null 0 64 $native)
    if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
    # 行まで引く道と候補の行だけを読む照合の道（C# の部品があるときだけ）。通せなくても、プールの用意は続ける
    $nativeDone = invokeSearchNativePrewarm $native $search
    if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
    if ($null -eq $pool) { return $nativeDone }
    $arrived = [System.Threading.CountdownEvent]::new($pool.Size)
    $jobs = New-Object System.Collections.Generic.Queue[hashtable]
    try {
        for ($i = 0; $i -lt $pool.Size; $i++) {
            $jobs.Enqueue($pool.Submit(${searchPrewarmWorkerScript}.ToString(), @($prewarmInput.Files, $search.Regex, $search.TextRegex, $search.ScanMode, $prewarmInput.Cache, $native, $arrived, $stopSignal)))
        }
        while ($jobs.Count -gt 0) {
            # 終わるのを待つ間も止める合図を見る（まだ始まっていない仕事のスレッドを作るのを待たずに、要求を先にする。残りは下で止めて捨てる）
            $handle = $jobs.Peek().Handle
            while (!$handle.IsCompleted) {
                if ($null -ne $stopSignal -and $stopSignal.Stop) { return $false }
                [void]$handle.AsyncWaitHandle.WaitOne(20)
            }
            [void]$pool.Receive($jobs.Dequeue())
        }
    } finally {
        # 受け取っていない仕事（止められたときの残り・失敗した仕事の後ろ）は止めて捨てる（失敗した仕事は Receive が捨てる）
        foreach ($job in $jobs) { $pool.Cancel($job) }
        $arrived.Dispose()
    }
    return $nativeDone -and !($null -ne $stopSignal -and $stopSignal.Stop)
}

function getSearchPrewarmTargets {
    # 空の検索の検索対象: インデックスの置き場（own.IndexDir）の直下のインデックス名ごとの @{ Root; RelPath = <名前>; Recurse = $true }（名前の順）。
    # 置き場が無ければ空。呼び出し側は @() で受ける
    param (
        $own
    )

    $longDir = toLongPath $own.IndexDir
    if (![System.IO.Directory]::Exists($longDir)) {
        return
    }
    $names = [string[]]@([System.IO.Directory]::GetDirectories($longDir) | ForEach-Object { [System.IO.Path]::GetFileName($_) })
    [System.Array]::Sort($names, [System.StringComparer]::CurrentCultureIgnoreCase)
    foreach ($name in $names) {
        @{ Root = $own.IndexDir; RelPath = $name; Recurse = $true }
    }
}

function testIndexExists {
    # 検索対象インデックスに本文インデックスのファイルが1件でもあるか（最初の1件が見つかった時点で打ち切る）
    param (
        [string[]]$folders = @($workspace.IndexDir)
    )

    foreach ($dir in $folders) {
        if (!(Test-Path -LiteralPath $dir -PathType Container)) {
            continue
        }
        try {
            # 1 件見つけたらやめる。列挙子を閉じずに戻ると content_index の下のフォルダを掴んだまま残り、
            # 続くインポートの上書きで移動できなくなるため testAnyEntry を通す
            if (testAnyEntry ([System.IO.Directory]::EnumerateFiles((toLongPath (Resolve-Path -LiteralPath $dir).ProviderPath), ${contentIndexFilePattern}, [System.IO.SearchOption]::AllDirectories))) {
                return $true
            }
        } catch {
            # アクセスできないフォルダがある場合は、件数を数える方で判定する
            if (@(Get-ChildItem -LiteralPath $dir -Filter ${contentIndexFilePattern} -File -Recurse -ErrorAction SilentlyContinue).Count -gt 0) {
                return $true
            }
        }
    }
    return $false
}

function getIndexSummary {
    # 検索対象インデックスの本文インデックスのファイルの件数と最新の更新日時を返す: @{ Count; LastWrite（無ければ $null）; Missing（存在しないフォルダ） }
    param (
        [string[]]$folders = @($workspace.IndexDir)
    )

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $summary = @{ Count = 0; LastWrite = $null; Missing = @() }
    foreach ($dir in $folders) {
        if (!(Test-Path -LiteralPath $dir -PathType Container)) {
            $summary.Missing += $dir
            continue
        }
        $longDir = toLongPath (Resolve-Path -LiteralPath $dir).ProviderPath
        # アクセスできないフォルダがあると .NET の列挙は途中で止まるため、そのときは Get-ChildItem で数える（読めるものだけ）
        try {
            $found = [System.IO.DirectoryInfo]::new($longDir).GetFiles(${contentIndexFilePattern}, [System.IO.SearchOption]::AllDirectories)
        } catch {
            $found = @(Get-ChildItem -LiteralPath $longDir -Filter ${contentIndexFilePattern} -File -Recurse -ErrorAction SilentlyContinue)
        }
        foreach ($file in $found) {
            if (!$seen.Add($file.FullName)) {
                continue
            }
            $summary.Count++
            if ($null -eq $summary.LastWrite -or $file.LastWriteTime -gt $summary.LastWrite) {
                $summary.LastWrite = $file.LastWriteTime
            }
        }
    }
    return $summary
}

function getSearchResultLine {
    # 検索結果の 1 行（TSV）。ファイル名の前に、クロール対象フォルダからの相対フォルダを付ける（toSearchResultLines・画面のファイル出力で共通）
    param (
        [string]$relDir,
        [string]$book,
        [string]$location,
        [int]$lineNumber,
        [string]$line
    )

    $text = toResultLine $book $location $lineNumber $line
    if ($relDir) {
        return "${relDir}\${text}"
    }
    return $text
}

function getSearchResultColumnCount {
    # 結果の 1 行の、見出しに要る列の数（ファイル名・場所・種別・行番号の 4 列を除いたセルの数）
    param (
        [string]$line
    )

    return (countTsvFields $line) - 4
}

function toSearchResultLines {
    # 検索結果を検索結果ファイルの形式にし、@{ Header（見出し行）; Lines } を返す（画面のファイル出力・コピーで共通）。
    # Excelに貼り付けたときに元のセル位置が分かるよう、行番号（TSVの行番号 = Excelの行番号）を付け、
    # 見出しには該当行の最大セル数分の列名（A, B, C…）を付ける
    param (
        [object[]]$hits
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $columnCount = 0
    foreach ($hit in $hits) {
        $line = getSearchResultLine $hit.RelDir $hit.Book $hit.Location $hit.LineNumber $hit.Line
        $lines.Add($line)
        $columnCount = [math]::Max($columnCount, (getSearchResultColumnCount $line))
    }
    return @{ Header = (toResultHeader $columnCount); Lines = $lines }
}

# toResultCells・toResultCsvLine の「場所の表記・種別・Excel か」の入れ物（元のファイル名と場所の組ごと）。出力は同じ組が何度も出る（1 つのファイルの 1 つの場所に多くのヒット）ので、
# 1 件ごとに describePlace などを呼び直さない。入れすぎないよう、一定数を超えたら空にする。複数のスレッドから呼ばれても壊れないよう ConcurrentDictionary にする
${resultCellsPlaceCache} = New-Object 'System.Collections.Concurrent.ConcurrentDictionary[string,object]' ([System.StringComparer]::Ordinal)
${resultCellsPlaceCacheMax} = 20000

# セルの直し（U+2028 を LF に、CR を LF に）が要る行かを 1 回の走査で調べる文字
${resultCsvOddChars} = [char[]]@([char]0x2028, [char]13)

function getResultCellsPlaceInfo {
    # 相対フォルダ・元のファイル名・場所から、@{ Name（ファイル名の列。制御文字をスペースにし、相対フォルダを前に付けたもの）; Place（制御文字をスペースにした場所の表記）; Kind; IsExcel } を返す（組ごとに 1 回だけ求める）
    #   fileName: ファイル名検索のヒット（testFileNameHit）なら、場所は空・種別は「ファイル名」
    param (
        [string]$relDir,
        [string]$rawBook,
        [string]$location,
        [bool]$fileName = $false
    )

    # 入れ物のキーは、ここと toResultCsvLine で作る。区切りの NUL は、相対フォルダ・元のファイル名・場所に NUL は入らない前提（ファイル名・フォルダ名・シート名などで、NUL は使えない）。
    # 入っていれば、別の組が同じキーになりうる。ファイル名のヒットは、本文の組と分けるため末尾に NUL を足す
    $key = "${relDir}`0${rawBook}`0${location}"
    if ($fileName) { $key += "`0" }
    $info = $null
    if (${resultCellsPlaceCache}.TryGetValue($key, [ref]$info)) {
        return $info
    }
    $controls = '[\x00-\x1F]'
    $book = [regex]::Replace($rawBook, $controls, " ")
    $name = $book
    if ($relDir) {
        $name = [regex]::Replace($relDir, $controls, " ") + "\" + $name
    }
    $described = if ($fileName) { @{ Place = ""; Kind = ${fileNameHitKind} } } else { describePlace $book $location }
    $info = @{
        Name = $name
        Place = [regex]::Replace($described.Place, $controls, " ")
        Kind = $described.Kind
        IsExcel = ((getContentIndexFileKind $book) -eq "Excel")
    }
    if (${resultCellsPlaceCache}.Count -ge ${resultCellsPlaceCacheMax}) {
        ${resultCellsPlaceCache}.Clear()
    }
    ${resultCellsPlaceCache}[$key] = $info
    return $info
}

function toResultCells {
    # 検索結果 1 件を、ファイルに出力するときの列（string[]）にする。結果は引数だけで決まる（形式ごとの列の分け方はここで決める）。元のファイル名・場所の組ごとの表記は、共有の入れ物（resultCellsPlaceCache）に持つ
    #   xlsx: ファイル名・場所・種別・行・該当行の 5 列（該当行のセルは画面の表と同じ " │ " でつないで 1 セル）
    #   csv・tsv: ファイル名・場所・種別・行・該当行のセル…（セルごとに 1 列。2 つは区切りだけが違い、列は同じ）
    # ファイル名（相対フォルダ付き）・場所の制御文字はスペースにし、セルの中の CR は LF にそろえる
    # csv・tsv の全件の出力は、1 件ごとの組み立てが遅いので toResultCsvLine（同じ列を CSV・TSV の 1 行にする）を使う
    param (
        [string]$relDir,
        [string]$book,
        [string]$location,
        [int]$lineNumber,
        [string]$line,
        [string]$format
    )

    $fileName = testFileNameHit $location $lineNumber
    $info = getResultCellsPlaceInfo $relDir $book $location $fileName
    $cells = [System.Collections.Generic.List[string]]::new()
    $cells.Add($info.Name)
    $cells.Add($info.Place)
    $cells.Add($info.Kind)
    # ファイル名検索のヒットは行番号を空にする
    $cells.Add($(if ($fileName) { "" } else { [string]$lineNumber }))

    if ($info.IsExcel) {
        # 囲みの " を外し、セル内改行（U+2028）を LF に戻す
        $hitCells = splitTsvCells $line
        $newLine = ${cellNewLine}
        for ($i = 0; $i -lt $hitCells.Length; $i++) {
            $hitCells[$i] = $hitCells[$i].Replace($newLine, "`n").Replace("`r`n", "`n").Replace("`r", "`n")
        }
    } else {
        $hitCells = $line.Split("`t")
        for ($i = 0; $i -lt $hitCells.Length; $i++) {
            $hitCells[$i] = $hitCells[$i].Replace("`r`n", "`n").Replace("`r", "`n")
        }
    }

    if ($format -eq "xlsx") {
        $cells.Add(($hitCells -join " │ "))
    } else {
        $cells.AddRange([string[]]$hitCells)
    }
    return , $cells.ToArray()
}

function toResultCsvLine {
    # toResultCells（csv・tsv）の列を、toCsvLine と同じ決まりで区切り文字（delimiter）でつないだ 1 行（行末の改行は付けない）にする。
    # 結果は toCsvLine (toResultCells ... "csv") と同じ（tests/tebunko/search/search_run.Tests.ps1 で突き合わせる）。
    # 全件の出力は 1 件ごとにここを通る（190 万件なら 190 万回）ので、配列・パイプライン・関数の呼び出しを 1 件あたり最小にしてある。
    #   hitCellCount: 該当行のセルの数を書く（ファイル名・場所・種別・行の 4 列を除く。見出しの列の数を決めるため）
    param (
        [string]$relDir,
        [string]$book,
        [string]$location,
        [int]$lineNumber,
        [string]$line,
        [string]$delimiter,
        [ref]$hitCellCount
    )

    # 入れ物の引き当てだけは、1 件ごとの関数の呼び出しを避けるため、ここに直に書く（キーの形は getResultCellsPlaceInfo と同じ。変えるときは両方。
    # 同じ組の 2 回目以降で describePlace を呼び直さないことを、tests/tebunko/search/search_run.Tests.ps1 で確かめている）
    # ファイル名検索のヒットか（testFileNameHit と同じ判定）。キーの末尾に NUL を足して本文の組と分け、行番号を空にする
    $fileName = ($lineNumber -eq 0 -and $location -eq "")
    $info = $null
    $key = if ($fileName) { "${relDir}`0${book}`0`0" } else { "${relDir}`0${book}`0${location}" }
    if (!${resultCellsPlaceCache}.TryGetValue($key, [ref]$info)) {
        $info = getResultCellsPlaceInfo $relDir $book $location $fileName
    }
    if ($info.IsExcel) {
        # 囲みを外して分け（splitTsvCells）、セル内改行（U+2028）は LF に、セルの中の CR は LF にそろえる（toResultCells と同じ順。CR・U+2028 が無い行は直さない）
        if ($line.IndexOf([char]34) -lt 0) {
            $hitCells = $line.Split([char]9)
        } elseif ($line.IndexOf([char]10) -ge 0) {
            # 行の中に LF があるのは、本文インデックスの TSV では起こらない（セル内改行は U+2028）。閉じた " の後ろの LF の扱いは splitTsvCells に任せる
            $hitCells = splitTsvCells $line
        } else {
            # LF が無い行は、splitTsvCells と同じ分け方を、関数の呼び出しを 1 件ごとに増やさないよう、ここに書く（tests/tebunko/search/search_run.Tests.ps1 で突き合わせる）
            $found = ${tsvCellRegex}.Matches("`t${line}")
            $hitCells = [string[]]::new($found.Count)
            for ($i = 0; $i -lt $hitCells.Length; $i++) {
                $match = $found[$i]
                $inner = $match.Groups["inner"]
                if ($inner.Success) {
                    $hitCells[$i] = $inner.Value.Replace('""', '"') + $match.Groups["rest"].Value
                } else {
                    $hitCells[$i] = $match.Groups["plain"].Value
                }
            }
        }
        if ($line.IndexOfAny(${resultCsvOddChars}) -ge 0) {
            $newLine = ${cellNewLine}
            for ($i = 0; $i -lt $hitCells.Length; $i++) {
                $hitCells[$i] = $hitCells[$i].Replace($newLine, "`n").Replace("`r`n", "`n").Replace("`r", "`n")
            }
        }
    } else {
        if ($line.IndexOf([char]13) -ge 0) { $line = $line.Replace("`r`n", "`n").Replace("`r", "`n") }
        $hitCells = $line.Split([char]9)
    }
    $count = $hitCells.Length
    $hitCellCount.Value = $count
    $parts = [string[]]::new(4 + $count)
    $parts[0] = $info.Name
    $parts[1] = $info.Place
    $parts[2] = $info.Kind
    $parts[3] = if ($fileName) { "" } else { [string]$lineNumber }
    for ($i = 0; $i -lt $count; $i++) { $parts[4 + $i] = $hitCells[$i] }
    $quoteChars = ${csvQuoteChars}
    for ($i = 0; $i -lt $parts.Length; $i++) {
        $cell = $parts[$i]
        if ($cell.IndexOfAny($quoteChars) -ge 0 -or $cell.Contains($delimiter)) {
            $parts[$i] = '"' + $cell.Replace('"', '""') + '"'
        }
    }
    return [string]::Join($delimiter, $parts)
}
