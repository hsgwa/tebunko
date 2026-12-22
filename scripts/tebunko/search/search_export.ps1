# 検索結果をファイル（.xlsx・.csv・.tsv）に出力する書き手（状態層）。画面のスレッドでは書かず、検索の司令のスレッド（search_service.ps1）が、
# 書き出しの要求（newExportRequest）を invokeSearchExport で実行する。
#
# 書き出す中身: 表に出ている分（要求の ShownHits。画面が表の順に渡す。ファイルごとのまとまりは、ここで 1 件ずつに広げる。expandHitRuns）→ 件数の上限を超えて表に入らなかった分（溢れ）の順。
#   溢れは検索の間には書き溜めない。出力するときに、元の検索の条件と本文インデックスのファイルの一覧（Source.ContentIndexFiles）で、上限なしに照合し直して書く
#   （先頭から Source.Limit 件は表の分なので飛ばす。表は作業の順で先頭から Limit 件なので、照合し直した結果の先頭と一致する）。
#   溢れを含めるのは、元の検索が上限を超えていて（Truncated）、総数の時間切れ・検索の中止のどちらでもないときだけ。
#   それ以外は表の分だけ（「先頭だけ」）。溢れの行は元の検索の順のまま、絞り込み（FilterText）に合うものだけを書く。
# 1 件ずつ列（toResultCells。形式ごとに決まる）にして書き手に渡す。全部をメモリに読まない（照合し直すヒットは、作業ごとに受け取って書き、溜めない）。
#   .xlsx … 見出しは 5 列に決まっているので、<出力先>.new に直接ストリームで書く（xlsx_writer.ps1）。
#   .csv・.tsv … 見出しの列の数は全件を見ないと決まらないので、本文を一時ファイル（溢れの置き場所の export\）に書きながら最大のセルの数を数え、
#                終わってから見出し・本文を <出力先>.new に書く（csv_writer.ps1）。
#   照合し直す間に正規表現の照合が時間切れになったら、そこまでに書いた分は捨てて表の分だけで書き直す（理由 ExportTimeout）。
# どちらも最後に出力先と置き換える。中止・失敗のときは一時ファイルと .new を消し、出力先は前のままにする。

# 溢れの置き場所（根\<PID>）の下の、書き出しの一時ファイルのフォルダ。次の検索の始めと画面を閉じるときに、溢れごと消える
${searchExportDirName} = "export"

# 何行ごとに、書いた件数（Written）を更新するか（中止（Stop）は、PowerShell の道は 1 行ごと、C# の道は 1,000 件ごとに見る）
${searchExportCheckLines} = 1000

# .xlsx の見出し（ヒットした行は 1 セルに入れるので 5 列）
${searchExportXlsxHeaders} = @("ファイル名", "場所", "種別", "行", "該当行")

function newExportRequest {
    # 書き出しの要求を作る（画面が作り、SearchService.Export で渡す）。検索の要求と同じく Synchronized の hashtable。
    #   画面が書く: Source（出力する元の検索の要求）・OutputPath（出力先）・ShownHits（表に出ている分を表の順に。1 件ずつの素の値〈RelDir・Book・Location・LineNumber・Line〉か、
    #              ファイルごとのまとまり @{ Runs〈場所ごとのまとまりの一覧〉; Order〈書く順の番号。$null は見つかった順〉}。getExportHits）・
    #              FilterText（絞り込み）・Word（検索ワード。状態の文言用）・Format（xlsx / csv / tsv）・
    #              TmpRoot（出力先の置き場 open_copy を持つ作業フォルダの tmp。空でなければ、置き場がリンクでないことを書く前に確かめる）・Stop（中止）
    #   司令が書く: Written（書いた件数。途中も増える）・Outcome（Done / Cancelled / Locked / Denied / Failed）・Scope（All / Overflow / HeadOnly）・
    #              HeadOnlyReason（先頭だけになった理由 CountTimeout / Cancelled / ExportTimeout）・IndexChanged（照合し直した本文インデックスのファイルが、検索のあとに変わっていた）・TruncatedCells（.xlsx で切ったセルの数）・
    #              DroppedRows（.xlsx の行の上限で書かなかった件数）・Error・Finished
    param (
        $source,
        [string]$outputPath,
        $shownHits,
        [string]$filterText,
        [string]$word,
        [string]$format = "xlsx",
        [string]$tmpRoot = ""
    )

    return [hashtable]::Synchronized(@{
        Kind = "Export"; Number = 0; WorkDir = $source.WorkDir; Word = $word
        Source = $source; OutputPath = $outputPath; ShownHits = $shownHits; FilterText = $filterText
        Format = $format; TmpRoot = $tmpRoot
        Stop = $false; Finished = $false; Written = 0; Outcome = ""; Scope = ""; HeadOnlyReason = ""; IndexChanged = $false; TruncatedCells = 0; DroppedRows = 0; Error = $null
    })
}

function getSearchExportScope {
    # 元の検索 source から、何を書き出すかを決める: @{ Scope; Reason }
    #   All     … 上限を超えていない（表がすべて）
    #   Overflow … 上限を超えていて、照合し直して溢れも書ける
    #   HeadOnly … 上限を超えているが溢れは書けない。Reason は CountTimeout（総数の時間切れ）/ Cancelled（検索を止めた）。
    #              照合し直す間の時間切れ（ExportTimeout）は、書いている途中で決まる（invokeSearchExport）
    param (
        $source
    )

    if (!$source.Truncated) {
        return @{ Scope = "All"; Reason = "" }
    }
    foreach ($reason in @("CountTimeout", "Cancelled")) {
        if ($source.$reason) {
            return @{ Scope = "HeadOnly"; Reason = $reason }
        }
    }
    return @{ Scope = "Overflow"; Reason = "" }
}

function getSearchExportIoOutcome {
    # IOException の種類を分ける。ほかのアプリが開いている（共有違反・ロック違反）なら Locked、それ以外（フォルダが無い・届かない共有・ディスクの空きなど）は Failed
    param (
        $exception
    )

    $code = $exception.GetBaseException().HResult -band 0xFFFF
    if ($code -eq 32 -or $code -eq 33) {
        return "Locked"
    }
    return "Failed"
}

function testSearchExportTarget {
    # 出力先に書けるかを、書き始める前に調べる。出力先のフォルダを作り、ファイルがあれば共有なしで開いて閉じる。
    # 返すもの: 空文字（書ける）/ Locked（ほかのアプリが開いている）/ Denied（読み取り専用・権限が無い。アプリを閉じても直らない）/ Failed（フォルダを作れない・届かないなど）
    param (
        [string]$path
    )

    try {
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        if ([System.IO.File]::Exists($path)) {
            [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None).Dispose()
        }
        return ""
    } catch [System.UnauthorizedAccessException] {
        return "Denied"
    } catch [System.IO.IOException] {
        return getSearchExportIoOutcome $_.Exception
    }
}

function getSearchExportDelimiter {
    # 形式ごとの区切り（csv はコンマ、tsv はタブ）
    param (
        [string]$format
    )

    if ($format -eq "tsv") {
        return "`t"
    }
    return ","
}

function newSearchExportSink {
    # 書き手を開く。返すもの: 書いた件数・最大のセルの数・書き手を持つ state
    #   xlsx … newPath に直接書く手を開く（見出しは 5 列）。開かれていれば IOException、読み取り専用なら UnauthorizedAccessException を投げる
    #   csv・tsv … bodyPath に本文を書く手を開く
    param (
        [string]$format,
        [string]$bodyPath,
        [string]$newPath
    )

    $state = @{ Format = $format; Count = 0; Columns = 0; Seen = 0; Delimiter = ""; Xlsx = $null; Body = $null; TimedOut = $false; Native = $null }
    if ($format -eq "xlsx") {
        $state.Xlsx = newXlsxWriter $newPath ${searchExportXlsxHeaders}
    } else {
        $state.Delimiter = getSearchExportDelimiter $format
        $stream = [System.IO.FileStream]::new((toLongPath $bodyPath), [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read)
        $state.Body = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false), 65536)
        $state.Body.NewLine = "`r`n"
    }
    $state.Native = newSearchExportNative $state
    return $state
}

function newSearchExportNative {
    # 行の組み立てと書き込みを C# の部品（ExportWriter）で行うための書き手（ExportSink）と頼みを、state の書き手（開いた本文・シート）に合わせて作る。
    # C# の部品が使えなければ $null（PowerShell の道で書く。結果は同じ）。@{ Core（getNativeCore の結果）; Sink; Request（書く頼み。書くたびにヒットと番号を入れ直す）; HitArray（ヒットの配列の型） }
    param (
        [hashtable]$state
    )

    $core = getNativeCore
    if ($null -eq $core) {
        return $null
    }
    $sink = $core.ExportSink::new()
    if ($null -ne $state.Xlsx) {
        $sink.Sheet = $state.Xlsx.Sheet
        $sink.ColumnNames = [string[]]$state.Xlsx.Columns
        $sink.HeaderCount = $state.Xlsx.Headers.Count
        $sink.MaxRows = $state.Xlsx.MaxRows
    } else {
        $sink.Body = $state.Body
        $sink.Delimiter = $state.Delimiter
    }
    $request = $core.ExportWriteRequest::new()
    $request.Contract = $core.Contract
    $request.Format = $state.Format
    $request.Rules = newNativeContentRules $core
    $request.ObjectPlacePattern = ${objectPlacePattern}
    $request.CellNewLine = ${cellNewLine}
    $request.FileNameKind = ${fileNameHitKind}
    $request.CheckLines = ${searchExportCheckLines}
    $request.Sink = $sink
    return @{ Core = $core; Sink = $sink; Request = $request; HitArray = $core.Hit.MakeArrayType() }
}

function writeSearchExportNativeHits {
    # C# の部品で、ヒット（Hit の配列）の start から後ろを書く（絞り込みは filter。空は絞らない）。中止されたら $false。
    # 件数は書く前に state から書き手（ExportSink）へ渡し、書いた後に state へ戻す（PowerShell の道と混ざっても数え方が同じになるように）。
    # 中止（Stop）は、C# が 1 回に書く分（見た件数が searchExportCheckLines の倍数になる所まで）ごとに見て、書いた件数（Written）も同じ所で出す
    # （PowerShell の道は 1 件ごとに中止を見る。C# の 1 回分は数ミリ秒で、止まるまでの時間は変わらない）
    param (
        [hashtable]$request,
        [hashtable]$state,
        $hits,
        [int]$start,
        [string]$filter
    )

    $native = $state.Native
    $sink = $native.Sink
    $write = $native.Request
    $xlsx = $state.Xlsx
    $sink.Count = $state.Count
    $sink.Columns = $state.Columns
    $sink.Seen = $state.Seen
    if ($null -ne $xlsx) {
        $sink.RowCount = $xlsx.RowCount
        $sink.TruncatedCells = $xlsx.TruncatedCells
        $sink.DroppedRows = $xlsx.DroppedRows
    }
    $write.Hits = $hits
    $write.FilterText = $filter
    $stopped = $false
    try {
        $k = $start
        while ($k -lt $hits.Length) {
            if ($request.Stop) {
                $stopped = $true
                break
            }
            $write.Start = $k
            $done = $native.Core.ExportWriter::Write($write)
            $k = $done.Next
            if ($done.WrittenMark -ge 0) {
                $request.Written = $done.WrittenMark
            }
        }
    } finally {
        $write.Hits = $null
        $state.Count = $sink.Count
        $state.Columns = $sink.Columns
        $state.Seen = $sink.Seen
        if ($null -ne $xlsx) {
            $xlsx.RowCount = $sink.RowCount
            $xlsx.TruncatedCells = $sink.TruncatedCells
            $xlsx.DroppedRows = $sink.DroppedRows
        }
    }
    return !$stopped
}

function expandSearchExportRunsNative {
    # 表に出ている分のまとまり（Runs）を、C# の部品で 1 件ずつのヒット（Hit の配列）に広げる（expandHitRuns と同じ順）。まとまりはまとまりごとに 1 回だけ写す
    param (
        $native,
        $runs,
        $order
    )

    # List[object] を @() に渡すと 5.1 で落ちるので、一覧ならそのまま番号で読む（$() に入れると、1 つだけの一覧が中身に開かれるので使わない）
    if ($runs -is [System.Collections.IList]) {
        $list = $runs
    } else {
        $list = @($runs)
    }
    $array = [System.Array]::CreateInstance($native.Core.ExportRun, $list.Count)
    for ($r = 0; $r -lt $list.Count; $r++) {
        $run = $list[$r]
        $copy = $native.Core.ExportRun::new()
        $copy.RelDir = [string]$run.RelDir
        $copy.Book = [string]$run.Book
        $copy.Location = [string]$run.Location
        $copy.LineNumbers = [int[]]$run.LineNumbers
        $copy.Lines = [string[]]$run.Lines
        $array[$r] = $copy
    }
    $expand = $native.Core.ExportExpandRequest::new()
    $expand.Contract = $native.Core.Contract
    $expand.Runs = $array
    $expand.Order = $(if ($null -eq $order) { $null } else { [int[]]$order })
    return , $native.Core.ExportWriter::Expand($expand).Hits
}

function addSearchExportRow {
    # 1 件（列の配列）を書き手に渡し、件数と、見出しに要る最大のセルの数（ファイル名・場所・種別・行番号の 4 列を除く）を state に反映する
    param (
        [hashtable]$state,
        [string[]]$cells
    )

    if ($state.Format -eq "xlsx") {
        if (addXlsxRow $state.Xlsx $cells) {
            $state.Count++
        }
        return
    }
    $state.Body.WriteLine((toCsvLine $cells $state.Delimiter))
    $state.Count++
    $columns = $cells.Count - 4
    if ($columns -gt $state.Columns) {
        $state.Columns = $columns
    }
}

function addSearchExportHit {
    # 検索結果 1 件（RelDir・Book・Location・LineNumber・Line を持つもの）を、形式に合わせて書き手に渡す。
    # csv・tsv は、列の配列を作らずに 1 行にして書く（toResultCsvLine。全件の出力は 1 件ごとにここを通るため）。xlsx は列の配列（toResultCells）を渡す
    param (
        [hashtable]$state,
        $hit
    )

    if ($state.Format -eq "xlsx") {
        addSearchExportRow $state (toResultCells $hit.RelDir $hit.Book $hit.Location ([int]$hit.LineNumber) $hit.Line $state.Format)
        return
    }
    $hitCells = 0
    $state.Body.WriteLine((toResultCsvLine $hit.RelDir $hit.Book $hit.Location ([int]$hit.LineNumber) $hit.Line $state.Delimiter ([ref]$hitCells)))
    $state.Count++
    if ($hitCells -gt $state.Columns) {
        $state.Columns = $hitCells
    }
}

function stepSearchExport {
    # 1 行（読んだ行・表の行）進むたびに呼ぶ。中止（Stop）は 1 行ごとに見る（1 行の組み立ては遅く、数百行ごとでは中止から止まるまで数秒かかるため）。
    # 書いた件数（Written）は一定の行ごとに要求に出す。中止されていたら $true
    param (
        [hashtable]$request,
        [hashtable]$state
    )

    if ($request.Stop) {
        return $true
    }
    $state.Seen++
    if (($state.Seen % ${searchExportCheckLines}) -eq 0) {
        $request.Written = $state.Count
    }
    return $false
}

function writeSearchExportShown {
    # 表に出ている分を書く（ファイルごとのまとまりは、ここで 1 件ずつに広げる）。中止されたら $false
    param (
        [hashtable]$request,
        [hashtable]$state
    )

    $native = $state.Native
    if ($null -ne $native -and $null -ne $request.ShownHits) {
        # 1 件ずつのヒットが C# の部品のヒット（Hit）だけなら、まとめて C# で書く
        $typed = $request.ShownHits -as $native.HitArray
        if ($null -ne $typed) {
            return (writeSearchExportNativeHits $request $state $typed 0 "")
        }
    }
    foreach ($item in $request.ShownHits) {
        if ($null -ne $native -and $item -is [hashtable] -and $null -ne $item.Runs) {
            if (!(writeSearchExportNativeHits $request $state (expandSearchExportRunsNative $native $item.Runs $item.Order) 0 "")) {
                return $false
            }
            continue
        }
        $hits = $(if ($item -is [hashtable] -and $null -ne $item.Runs) { expandHitRuns $item.Runs $item.Order } else { , $item })
        foreach ($hit in $hits) {
            if (stepSearchExport $request $state) {
                return $false
            }
            addSearchExportHit $state $hit
        }
    }
    return $true
}

function testSearchExportIndexChanged {
    # 元の検索で照合した本文インデックスのファイルの一覧（Path・Ticks・Size）が、今のファイルと違うか（無くなった・更新日時や大きさが違う）
    param (
        $contentIndexFiles
    )

    foreach ($file in $contentIndexFiles) {
        try {
            $info = [System.IO.FileInfo]::new((toLongPath $file.Path))
            if (!$info.Exists -or $info.LastWriteTimeUtc.Ticks -ne $file.Ticks -or $info.Length -ne $file.Size) {
                return $true
            }
        } catch {
            return $true
        }
    }
    return $false
}

function writeSearchExportHitList {
    # 照合し直して受け取った 1 作業ぶんのヒットを書く（先頭の ctx.Skip 件は表の分なので飛ばす）。中止されたら $false。
    # 全件の出力は 1 件ごとにここを通る（190 万件なら 190 万回）。PowerShell の関数の呼び出しは 1 回が重く、1 件ごとに数回呼ぶだけで全体が何倍も遅くなるので、
    # 1 件ごとの中止・件数・絞り込み・書き込みは stepSearchExport・testHitFilter・addSearchExportHit と同じ中身をここに直に書き、1 件ごとの呼び出しは toResultCsvLine（csv・tsv）だけにしてある
    param (
        [hashtable]$request,
        [hashtable]$state,
        [hashtable]$ctx,
        $hits,
        $nativeHits = $null
    )

    $count = $hits.Count
    $first = 0
    if ($ctx.Skip -gt 0) {
        $first = [Math]::Min([int]$ctx.Skip, $count)
        $ctx.Skip -= $first
    }
    $filter = [string]$request.FilterText
    if ($null -ne $state.Native) {
        # 照合が C# の部品のヒット（Hit）を返していれば、C# で書く（PowerShell の道のヒットなら、下の 1 件ずつの書き方）。
        # 照合が包まずに渡した一覧（nativeHits。同じヒットが同じ順）があればそれを配列にし、無ければ -as で変える（1 件ずつ包みを外すので、100 万件で約 2 秒かかる）
        if ($null -ne $nativeHits -and $nativeHits.Count -eq $count) {
            $typed = $nativeHits.ToArray()
        } else {
            $typed = $hits -as $state.Native.HitArray
        }
        if ($null -ne $typed) {
            return (writeSearchExportNativeHits $request $state $typed $first $filter)
        }
    }
    $isXlsx = ($state.Format -eq "xlsx")
    $checkLines = ${searchExportCheckLines}
    $delimiter = $state.Delimiter
    $body = $state.Body
    $hitCells = 0
    for ($k = $first; $k -lt $count; $k++) {
        if ($request.Stop) {
            return $false
        }
        $state.Seen++
        if (($state.Seen % $checkLines) -eq 0) {
            $request.Written = $state.Count
        }
        $hit = $hits[$k]
        # 絞り込み（testHitFilter と同じ判定）
        if ($filter -ne "" -and ("" + $hit.Book).IndexOf($filter, [System.StringComparison]::CurrentCultureIgnoreCase) -lt 0) {
            continue
        }
        if ($isXlsx) {
            addSearchExportHit $state $hit
            continue
        }
        $body.WriteLine((toResultCsvLine $hit.RelDir $hit.Book $hit.Location ([int]$hit.LineNumber) $hit.Line $delimiter ([ref]$hitCells)))
        $state.Count++
        if ($hitCells -gt $state.Columns) {
            $state.Columns = $hitCells
        }
    }
    return $true
}

function writeSearchExportOverflow {
    # 上限を超えて表に入らなかった分を、上限なしに照合し直して書く（表の分は、照合し直した結果の先頭から Source.Limit 件なので飛ばす）。
    # 作業ごとにヒットを受け取って書き、溜めない。中止されたら $false。照合の時間切れは state.TimedOut を立てて $true（呼ぶ側が表の分だけで書き直す）
    param (
        [hashtable]$request,
        [hashtable]$state
    )

    $source = $request.Source
    $request.IndexChanged = (testSearchExportIndexChanged $source.ContentIndexFiles) -or
        ($source.IncludeFileNames -and (testFileNameStampChanged $source.WorkDir $source.FileNamesStamp))
    $exportRequest = $request
    $exportState = $state
    $exportCtx = @{ Skip = [int]$source.Limit; Cancelled = $false }
    try {
        # ファイル名のヒットは本文のヒットより前（検索と同じ順）。照合した対象（FileNames）をそのまま照合し直す
        if ($source.IncludeFileNames -and $null -ne $source.FileNames) {
            $names = searchFileNames $source.FileNames $source.Word ([bool]$source.SimpleMatch) ([bool]$source.CaseSensitive) ([string]$source.FileFilter) `
                (resolveContentIndexRoot ([Workspace]::new($source.WorkDir).IndexDir)) 0 $request -folderNames ([bool]$source.IncludeFolderNames)
            if ($names.Cancelled -or !(writeSearchExportHitList $request $state $exportCtx $names.Hits)) { return $false }
        }
        $result = searchContentIndex $source.Word $source.ContentIndexFiles ([bool]$source.SimpleMatch) 0 -caseSensitive ([bool]$source.CaseSensitive) `
            -fileFilter ([string]$source.FileFilter) -includeShapes ([bool]$source.IncludeShapes) -includeComments ([bool]$source.IncludeComments) `
            -keepHits $false -stopSignal $request -onProgress {
            param ($done, $total, $newHits, $hitTotal, $nativeHits)
            if (!(writeSearchExportHitList $exportRequest $exportState $exportCtx $newHits $nativeHits)) {
                $exportCtx.Cancelled = $true
            }
        }
    } catch {
        if ($_.Exception.Message -eq ${contentIndexTimeoutMessage}) {
            $state.TimedOut = $true
            return $true
        }
        throw
    }
    return !($exportCtx.Cancelled -or $request.Stop -or $result.Cancelled)
}

function writeSearchExportBody {
    # 本文（表の分 → 溢れ）を state の書き手に書く。中止されたら $false
    param (
        [hashtable]$request,
        [hashtable]$scope,
        [hashtable]$state
    )

    if (!(writeSearchExportShown $request $state)) {
        return $false
    }
    markTrace "export" "司令: 表の分を書き終え（件数 $($state.Count)・範囲 $($scope.Scope)）"
    if ($scope.Scope -eq "Overflow") {
        return (writeSearchExportOverflow $request $state)
    }
    return $true
}

function getSearchExportBodyPath {
    # csv・tsv の本文の一時ファイルの場所。溢れの置き場所が使えれば根\<PID>\export\ の下（後始末・リンクの確かめが溢れと同じに効く）、使えなければ出力先の横
    param (
        [hashtable]$request
    )

    $own = [Workspace]::new($request.WorkDir)
    if (testSearchOverflowRoot (getSearchOverflowRoot $own.TmpRoot) $own.TmpRoot) {
        $dir = Join-Path (getSearchOverflowPidDir $own.TmpRoot) ${searchExportDirName}
        if (newDirectoryUnder $dir (getSearchOverflowRoot $own.TmpRoot)) {
            return Join-Path $dir "body.tmp"
        }
    }
    return "$($request.OutputPath).part"
}

function closeSearchExportSink {
    # 書き手を閉じる。xlsx は完成させて @{ TruncatedCells; DroppedRows } を返す。csv・tsv は本文を閉じて、見出し・本文を newPath に書く
    param (
        [hashtable]$state,
        [string]$bodyPath,
        [string]$newPath
    )

    if ($state.Format -eq "xlsx") {
        $done = closeXlsxWriter $state.Xlsx
        $state.Xlsx = $null
        return @{ TruncatedCells = $done.TruncatedCells; DroppedRows = $done.DroppedRows }
    }
    $state.Body.Dispose()
    $state.Body = $null
    $headers = (toResultHeader $state.Columns).Split("`t")
    writeCsvFile $bodyPath $newPath $headers $state.Delimiter
    return @{ TruncatedCells = 0; DroppedRows = 0 }
}

function abortSearchExportSink {
    # 完成させずに書き手を閉じる（中止・失敗。閉じる途中の例外は握りつぶす）。ファイルを消すのは呼ぶ側
    param (
        $state
    )

    if ($null -eq $state) {
        return
    }
    if ($null -ne $state.Xlsx) {
        abortXlsxWriter $state.Xlsx
    }
    if ($null -ne $state.Body) {
        try {
            $state.Body.Dispose()
        } catch {
            Write-Verbose "本文の一時ファイルを閉じられませんでした"
        }
    }
}

function removeSearchExportTemp {
    # 書き出しの一時ファイル・.new を消す（無くてもよい。消せなくても例外は投げない。残りは次の書き出しの始め・次の検索で消える）
    param (
        [string[]]$paths
    )

    foreach ($path in $paths) {
        if (!$path) { continue }
        try {
            [System.IO.File]::Delete((toLongPath $path))
        } catch {
            Write-Verbose "一時ファイルを消せませんでした: $path"
        }
    }
}

function restartSearchExportHeadOnly {
    # 照合し直す間に時間が切れたとき、そこまでに書いた分は捨て、表の分だけで書き直す（理由 ExportTimeout）。新しい書き手の state を返す。中止されたら $null
    param (
        [hashtable]$request,
        [hashtable]$state,
        [string]$bodyPath,
        [string]$newPath
    )

    abortSearchExportSink $state
    removeSearchExportTemp @($bodyPath, $newPath)
    $request.Scope = "HeadOnly"
    $request.HeadOnlyReason = "ExportTimeout"
    $fresh = newSearchExportSink $request.Format $bodyPath $newPath
    if (!(writeSearchExportShown $request $fresh)) {
        abortSearchExportSink $fresh
        return $null
    }
    return $fresh
}

function invokeSearchExportTraced {
    # 書き出しの要求を実行する（invokeSearchExport）。処理の記録（shared/core/trace.ps1）の区分 export の、始めと終わりを控える（司令のスレッド）。
    # 終わりの名前には結果（Outcome）と書いた件数を付ける。書くのは、画面が見る Finished が立ったあと（画面を待たせない。invokeSearchRequest と同じ）
    param (
        [hashtable]$request
    )

    markTrace "export" "司令: 受け取り（形式 $($request.Format)）"
    invokeSearchExport $request
    markTrace "export" "司令: 終わり（$($request.Outcome)・件数 $($request.Written)）"
    if (testTrace "export") {
        writeTrace "export" ([Workspace]::new($request.WorkDir).TraceDir)
    }
}

function invokeSearchExport {
    # 書き出しの要求（newExportRequest）を実行する。結果は要求の Outcome・Written・Scope・HeadOnlyReason・TruncatedCells・DroppedRows に入れ、最後に Finished を立てる。
    # 中止・失敗のときは、一時ファイルと .new を消し、出力先は前のままにする
    param (
        [hashtable]$request
    )

    $target = toLongPath $request.OutputPath
    $newPath = "${target}.new"
    $partPath = "${target}.part"
    $bodyPath = ""
    $state = $null
    try {
        if ($request.Stop) {
            $request.Outcome = "Cancelled"
            return
        }
        # 画面のスレッドでは確かめない（届かない場所でも画面が止まらないように）。出力先の置き場（open_copy）が、ワークスペースの tmp の中の本物のフォルダで、
        # リンク（ジャンクション）で外につながっていないことを、書く前に確かめる（［新規で開く］のコピーと同じ確かめ。出力先は <open_copy>\<12 桁>\<名前>）
        if ($request.TmpRoot) {
            $copyDir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetDirectoryName($request.OutputPath))
            if (!(testOpenCopyDir $copyDir $request.TmpRoot)) {
                $request.Outcome = "Failed"
                $request.Error = "出力先の置き場が使えません（作業フォルダの tmp の中の open_copy ではないか、リンクになっています）"
                return
            }
        }
        $blocked = testSearchExportTarget $target
        if ($blocked) {
            $request.Outcome = $blocked
            if ($blocked -eq "Failed") {
                $request.Error = "出力先のフォルダを作れないか、届きません"
            }
            return
        }
        # 強制終了などで残った .new・.part（溢れの置き場所が使えないときの本文の一時ファイル）は、置き換える前なので、ここで消してよい
        removeSearchExportTemp @($newPath, $partPath)
        $scope = getSearchExportScope $request.Source
        $request.Scope = $scope.Scope
        $request.HeadOnlyReason = $scope.Reason
        if ($request.Format -ne "xlsx") {
            $bodyPath = getSearchExportBodyPath $request
        }
        $state = newSearchExportSink $request.Format $bodyPath $newPath
        if (!(writeSearchExportBody $request $scope $state)) { $request.Outcome = "Cancelled"; return }
        if ($state.TimedOut) {
            $state = restartSearchExportHeadOnly $request $state $bodyPath $newPath
            if ($null -eq $state) { $request.Outcome = "Cancelled"; return }
        }
        $closed = closeSearchExportSink $state $bodyPath $newPath
        if ([System.IO.File]::Exists($target)) {
            [System.IO.File]::Replace($newPath, $target, [NullString]::Value)
        } else {
            [System.IO.File]::Move($newPath, $target)
        }
        $request.Written = $state.Count
        $request.TruncatedCells = $closed.TruncatedCells
        $request.DroppedRows = $closed.DroppedRows
        $request.Outcome = "Done"
    } catch [System.UnauthorizedAccessException] {
        $request.Outcome = "Denied"
    } catch [System.IO.IOException] {
        $request.Outcome = getSearchExportIoOutcome $_.Exception
        if ($request.Outcome -eq "Failed") {
            $request.Error = $_.Exception.Message
        }
    } catch {
        $request.Error = $_.Exception.Message
        $request.Outcome = "Failed"
    } finally {
        abortSearchExportSink $state
        removeSearchExportTemp @($bodyPath, $newPath)
        $request.Finished = $true
    }
}
