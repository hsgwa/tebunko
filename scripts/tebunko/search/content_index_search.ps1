# 検索用の本文インデックスのファイル（content_index_format.ps1）を検索する。
# 本文インデックスのファイルの全文に 1 回照合し、一致しないファイルは飛ばす。一致したら、位置から場所と行を求める。
# 照合のしかた（lines・filter・scan。search_query.ps1 の getRegexScanMode）で、全文への照合と 1 行ずつの照合の結果を同じにする。
# Excel の図形・コメントの行は「セル番地 + タブ + 文字」の形のため、区切りのタブより後から始まる一致だけをヒットにする（セル番地だけの一致を除く）。

function testCellPrefixedHit {
    # セル番地 + 区切りのタブ + 文字 の行で、区切りのタブ（最初のタブ）より後から始まる一致があるか。文字の中のタブは文字として扱う。
    # 開始位置つきの照合なので、後読みは前の文字（区切りのタブ）も見える。区切りのタブが無い行は一致なし
    param (
        [regex]$regex,
        [string]$line
    )

    $tab = $line.IndexOf([char]9)
    return ($tab -ge 0) -and $regex.IsMatch($line, $tab + 1)
}


function testContentIndexCountable {
    # lines の照合で、本文インデックスのファイル 1 件の件数を、行を 1 件ずつ見ずに .NET の中で数えてよいか。
    # 場所ごとに数え方が変わるもの（元のファイル名の条件・除く場所・セル番地の行）と、場所の一覧に無いメタ情報でない行があるもの
    # （最初の場所より前・場所の間・最後の場所より後ろ。開いてよい名前でない元のファイルの中など。数えない行）は、1 件ずつ数える
    param (
        $places,
        [string]$text,
        [regex]$include,
        [regex]$exclude,
        [regex]$excludePlace
    )

    if ($include -or $exclude -or $excludePlace -or $places.Count -eq 0) { return $false }
    foreach ($place in $places) {
        if ($place.CellPrefixed) { return $false }
    }
    # 場所の外（from から to の前まで）の行が、すべてメタ情報の行か（ふつうの本文インデックスでは、場所の外はメタ情報の行だけ）
    $mark = [char]0x1E
    $from = 0
    for ($i = 0; $i -le $places.Count; $i++) {
        # 場所の名前の行が改行なしで末尾にあると、Start は文字列の長さより 1 大きい（抑えないと IndexOf が範囲外で投げる）
        $to = if ($i -lt $places.Count) { [Math]::Min($places[$i].Start, $text.Length) } else { $text.Length }
        $pos = $from
        while ($pos -lt $to) {
            if ($text[$pos] -ne $mark) { return $false }
            $pos = $text.IndexOf([char]10, $pos, $to - $pos) + 1
            if ($pos -le 0) { break }
        }
        if ($i -lt $places.Count) { $from = $places[$i].End }
    }
    return $true
}


function newContentIndexCountRegex {
    # textRegex（lines の照合に使える正規表現）に一致する行を、1 行 1 件で数える正規表現を返す。
    # 一致のあと、その行の残りと改行までを食べるので、同じ行の 2 つ目の一致は数えない（今の数え方と同じ）
    param (
        [regex]$textRegex
    )

    return New-Object System.Text.RegularExpressions.Regex("(?:$($textRegex.ToString()))[^\n]*\n?", $textRegex.Options, $textRegex.MatchTimeout)
}


function countContentIndexLineHits {
    # text の startAt（行の先頭）から後ろで、textRegex に一致する行の数を返す（1 行に複数一致しても 1 件。メタ情報の行は数えない）。
    # countRegex は newContentIndexCountRegex。ヒット 1 件ごとに PowerShell で繰り返さず、一致の数を .NET の中で数える。
    # 照合が時間切れなら RegexMatchTimeoutException をそのまま伝える
    param (
        [string]$text,
        [int]$startAt,
        [regex]$textRegex,
        [regex]$countRegex
    )

    $length = $text.Length
    if ($startAt -ge $length) { return 0 }
    $lf = [char]10
    $mark = [char]0x1E
    # .NET の照合が時間切れで投げる例外は、関数の中では文を止めるだけで先に進んでしまうため、try で受けて投げ直し、呼び出し元の try まで伝える
    try {
        # Count を property で読むと、時間切れの例外が握りつぶされて $null になるため、get_Count() で呼ぶ
        $count = $countRegex.Matches($text, $startAt).get_Count()
        # 文字列の終わりの位置での空の一致は、今の数え方では数えない
        if ($countRegex.Match($text, $length).Success) { $count-- }
        # メタ情報の行（ファイル名・場所の名前）の中の一致は捨てる
        $pos = $text.IndexOf($mark, $startAt)
        while ($pos -ge 0) {
            $lineEnd = $text.IndexOf($lf, $pos)
            if ($lineEnd -lt 0) { $lineEnd = $length }
            if (($pos -eq 0 -or $text[$pos - 1] -eq $lf) -and $textRegex.Match($text, $pos, $lineEnd - $pos).Success) { $count-- }
            if ($lineEnd -ge $length) { break }
            $pos = $text.IndexOf($mark, $lineEnd + 1)
        }
    } catch {
        throw
    }
    return $count
}


function newNativeMatchRequest {
    # C# の部品（getNativeCore の結果）で照合するときの頼み（本文インデックスのファイル 1 つ分。ファイルごとに中身と件数を入れ直して使い回す）を作る。
    # 照合の条件は、PowerShell の道と同じ正規表現（パターン・オプション・時間切れ）と照合のしかたを渡す（条件を決めるのは判断層の newSearchRegex・newFileFilter・newPlaceExclude）。
    # 本文インデックスの形と名前の規則の定数も、ここで PowerShell の値を渡す（正本は PowerShell）
    param (
        $core,
        [regex]$regex,
        [regex]$textRegex,
        [string]$mode,
        [regex]$include,
        [regex]$exclude,
        [regex]$excludePlace,
        [int]$max,
        $gate,
        [int]$slot,
        [int]$checkEvery
    )

    $spec = $core.MatchSpec::new()
    $spec.Method = "regex"
    $spec.Pattern = $regex.ToString()
    $spec.Options = [int]$regex.Options
    $spec.TimeoutTicks = $regex.MatchTimeout.Ticks
    # 全文用の正規表現が無いときは 1 行ずつ照合する（mode は scan）。行用のものを入れておく
    $text = if ($null -eq $textRegex) { $regex } else { $textRegex }
    $spec.TextPattern = $text.ToString()
    $spec.TextOptions = [int]$text.Options
    $spec.TextTimeoutTicks = $text.MatchTimeout.Ticks
    $spec.ScanMode = $mode
    if ($include) { $spec.IncludePattern = $include.ToString(); $spec.IncludeOptions = [int]$include.Options }
    if ($exclude) { $spec.ExcludePattern = $exclude.ToString(); $spec.ExcludeOptions = [int]$exclude.Options }
    if ($excludePlace) { $spec.ExcludePlacePattern = $excludePlace.ToString(); $spec.ExcludePlaceOptions = [int]$excludePlace.Options }

    $request = $core.MatchRequest::new()
    $request.Contract = $core.Contract
    $request.Spec = $spec
    $request.Rules = newNativeContentRules $core
    $request.Max = $max
    # 合図は同じ配列を渡す（写しにすると、ほかの作業のスレッドの書き込みが見えない）
    $request.Gate = $gate
    $request.Slot = $slot
    $request.CheckEvery = $checkEvery
    return $request
}


function newNativeContentRules {
    # C# の部品に渡す、本文インデックスの形と名前の規則の定数（ContentRules）を作る。値は PowerShell のものをそのまま渡す（正本は PowerShell）。
    # 照合（newNativeMatchRequest）と出力（search_export.ps1 の newSearchExportNative）が使う
    param (
        $core
    )

    $rules = $core.ContentRules::new()
    $rules.Mark = [string]${contentIndexMark}
    $rules.Versions = [string[]]@([string]${contentIndexVersion}, [string]${contentIndexSplitVersion})
    $rules.PlaceKeys = [string[]]@(${contentIndexPlaceKeys})
    $rules.OfficeExtensions = [string[]]@(${officeFileKinds}.Keys)
    $rules.OfficeKinds = [string[]]@(${officeFileKinds}.Values)
    $rules.TextExtensions = [string[]]@(${textExtensions})
    $rules.PdfExtensions = [string[]]@(${pdfExtensions})
    $rules.DisplayControlChars = ${displayControlChars}
    $rules.ShapeKind = ${placeKindShape}
    $rules.CommentKind = ${placeKindComment}
    $rules.HeaderFooterKind = ${placeKindHeaderFooter}
    $rules.EmbedKind = ${placeKindEmbed}
    $rules.HitLineMaxChars = ${hitLineMaxChars}
    $rules.HitLineBeforeMatchChars = ${hitLineBeforeMatchChars}
    return $rules
}


function addContentIndexCacheEntry {
    # 読んだ本文インデックスのファイルの内容と場所の一覧を、キャッシュ（newTsvTextCache）に入れる（上限を超えるなら入れない）。
    # places は PowerShell の一覧か、C# の部品が返した同じ項目の一覧（ContentPlace[]）。$null なら、使う側が読み直す
    param (
        $cache,
        $contentIndexFile,
        [string]$text,
        $places
    )

    [System.Threading.Monitor]::Enter($cache)
    try {
        $old = $null
        if ($cache.Texts.TryRemove($contentIndexFile.Path, [ref]$old)) {
            $cache.Chars[0] -= $old[2].Length
        }
        if ($cache.Chars[0] + $text.Length -le $cache.MaxChars) {
            $cache.Texts[$contentIndexFile.Path] = [object[]]@($contentIndexFile.Ticks, $contentIndexFile.Size, $text, $places, $cache.Generation[0])
            $cache.Chars[0] += $text.Length
        }
    } finally {
        [System.Threading.Monitor]::Exit($cache)
    }
}


function readContentIndexSearchText {
    # 照合する本文インデックスのファイル 1 件の中身を @{ Text; Places（キャッシュにあった場所の一覧。無ければ $null）; Cached（キャッシュから取ったか）; Entry（キャッシュの 1 件。無ければ $null） } で返す。
    # cache（newTsvTextCache）に更新日時・大きさが同じものがあれば使い、無ければ読む。contentIndexSearchMaxBytes より大きいファイルは読まずに例外にする
    param (
        $contentIndexFile,
        $cache
    )

    if ($null -ne $cache) {
        $entry = $null
        if ($cache.Texts.TryGetValue($contentIndexFile.Path, [ref]$entry) -and $entry[0] -eq $contentIndexFile.Ticks -and $entry[1] -eq $contentIndexFile.Size) {
            # この検索で使ったことを残す（trimTsvTextCache は、使われていない古いものから追い出す）
            $entry[4] = $cache.Generation[0]
            return @{ Text = $entry[2]; Places = $entry[3]; Cached = $true; Entry = $entry }
        }
    }
    if ($contentIndexFile.Size -gt ${contentIndexSearchMaxBytes}) {
        # 全量を読んでメモリを使い切らないよう、大きすぎるファイルは読まずに飛ばす
        throw "インデックスのファイルが大きすぎます"
    }
    $share = [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete
    $stream = [System.IO.FileStream]::new($contentIndexFile.Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, $share)
    $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::Unicode, $true)
    try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
    return @{ Text = $text; Places = $null; Cached = $false; Entry = $null }
}


function matchNativeContentIndexFile {
    # C# の部品で、本文インデックスのファイル 1 件の中を照合し、答え（MatchResult）を返す（全文への照合・場所の一覧・行ごとの照合と、件数の合図。
    # searchContentIndexFiles の PowerShell の道と同じ結果）。request は newNativeMatchRequest（ファイルごとに中身と件数を入れ直す）。
    # キャッシュに入れるときは、一致しなくても場所の一覧を読んで形を確かめる（崩れていれば例外。呼ぶ側がこのファイルを飛ばす）。
    # キャッシュには、C# が読んだ場所の一覧（同じ項目の C# のクラス）も入れる（PowerShell の道・前後の行の読みが同じ項目の名前で使い回す）
    param (
        $native,
        $request,
        $contentIndexFile,
        [string]$text,
        [int]$hitsBefore,
        [bool]$counting,
        [int]$total,
        [int]$lineTick,
        $cache,
        [bool]$cached
    )

    $request.Text = $text
    $request.Root = $contentIndexFile.Root
    $request.RelPath = $contentIndexFile.RelPath
    $request.RelDir = $contentIndexFile.RelDir
    $request.CheckFormat = ($null -ne $cache -and !$cached)
    $request.HitsBefore = $hitsBefore
    $request.Counting = $counting
    $request.Total = $total
    $request.LineTick = $lineTick
    try {
        $found = $native.Matcher::Run($request)
    } catch {
        # 形の崩れ（InvalidDataException）は、PowerShell の道と同じく呼ぶ側がこのファイルを飛ばす。
        # それ以外（C# の部品の誤り。内側の例外が無い PowerShell の側の失敗（メソッドが無い・型が合わない）も）は、
        # ファイルを飛ばして隠さず、検索の失敗として伝える（testNativeMatchFailure で見分ける）
        $inner = $_.Exception.InnerException
        if ($null -eq $inner) { $_.Exception.Data[${nativeMatchFailureKey}] = $true }
        elseif ($inner -isnot [System.IO.InvalidDataException]) { $inner.Data[${nativeMatchFailureKey}] = $true }
        throw
    } finally {
        $request.Text = $null
    }
    if ($null -ne $cache -and !$cached) {
        addContentIndexCacheEntry $cache $contentIndexFile $text $found.Places
    }
    return $found
}


function matchNativeContentIndexRange {
    # C# の部品で、本文インデックスのファイル 1 件の候補の行だけを本文の途中から読んで照合し、答え（MatchResult）を返す
    # （gram 索引を行まで引いた道しるべ。getGramContentIndexFiles が要素に足した Range）。全体を照合したときと同じ結果になる。
    # 道しるべが無い・全体が読んだ内容の使い回し（cache）にある・読む大きさの上限を超える・C# が途中から読めなかった（読む間に置き換わった・
    # BOM が UTF-16LE でない・1 行目が読める版の行でないなど。MatchResult の RangeFailed）ときは $null（呼ぶ側が全体を読んで照合する。
    # 大きすぎる・読めない・形が崩れたファイルを飛ばすのも、そちらの道に任せる）。途中から読んだ中身は、使い回しに入れない（全体ではないため）
    param (
        $native,
        $request,
        $contentIndexFile,
        $cache,
        [int]$hitsBefore,
        [bool]$counting,
        [int]$total,
        [int]$lineTick
    )

    $range = $contentIndexFile.Range
    if ($null -eq $range -or $contentIndexFile.Size -gt ${contentIndexSearchMaxBytes}) {
        return $null
    }
    $entry = $null
    if ($null -ne $cache -and $cache.Texts.TryGetValue($contentIndexFile.Path, [ref]$entry) -and $entry[0] -eq $contentIndexFile.Ticks -and $entry[1] -eq $contentIndexFile.Size) {
        return $null
    }
    $request.Range = $range
    $request.Path = $contentIndexFile.Path
    $request.Ticks = $contentIndexFile.Ticks
    $request.Size = $contentIndexFile.Size
    $request.Root = $contentIndexFile.Root
    $request.RelPath = $contentIndexFile.RelPath
    $request.RelDir = $contentIndexFile.RelDir
    $request.CheckFormat = $false
    $request.HitsBefore = $hitsBefore
    $request.Counting = $counting
    $request.Total = $total
    $request.LineTick = $lineTick
    try {
        $found = $native.Matcher::Run($request)
    } catch {
        # C# の部品の誤りは、ファイルを飛ばして隠さず、検索の失敗として伝える（matchNativeContentIndexFile と同じ）
        $inner = $_.Exception.InnerException
        if ($null -eq $inner) { $_.Exception.Data[${nativeMatchFailureKey}] = $true } else { $inner.Data[${nativeMatchFailureKey}] = $true }
        throw
    } finally {
        $request.Range = $null
        $request.Path = $null
    }
    if ($found.RangeFailed) {
        return $null
    }
    return $found
}


# C# の部品の誤りで照合が失敗したことの印（例外の Data のキー）
${nativeMatchFailureKey} = "TebunkoNativeMatchFailure"

function testNativeMatchFailure {
    # 例外（とその内側）に、C# の部品の誤りの印（matchNativeContentIndexFile が付ける）があるか
    param (
        [System.Exception]$exception
    )

    while ($null -ne $exception) {
        if ($exception.Data.Contains(${nativeMatchFailureKey})) { return $true }
        $exception = $exception.InnerException
    }
    return $false
}


function searchContentIndexFiles {
    # contentIndexFiles の start から count 件の本文インデックスのファイルを読み、regex に一致する行を @{ Hits; Skipped; Count; Timeout } で返す。
    # Hits は List[psobject]（1 行に複数一致しても 1 件。PowerShell の道は PSCustomObject、C# の部品の道は同じ項目の C# のクラス）。max 以上（max+1 件目）が見つかった時点で、gate が無ければ打ち切る（負は上限なし）。
    #   native: C# の部品（getNativeCore の結果。$null は PowerShell の道）。ファイル 1 つの中の照合だけを C# で行う（matchNativeContentIndexFile）
    #   wrapHits: $false なら、C# の部品の道で Hits を PSObject に包まず、NativeHits と同じ C# の型の一覧にする（出力のために照合し直すとき。PowerShell の道では使わない）
    # 読めない・形が崩れている・contentIndexSearchMaxBytes より大きいファイルは、そのファイルだけ飛ばし、パスを Skipped に入れる（キャッシュには入れない）。
    #   include / exclude: 元のファイル名の条件（$null は条件なし） / excludePlace: 除く場所（図形・コメント）
    #   stopSignal: Stop を持つもの（検索の要求。$null は止めない）。Stop が立ったら、次のファイルから読まずに、ここまでのヒットを返す
    #   cache: newTsvTextCache。更新日時・大きさが同じなら、前に読んだ内容と場所の一覧を使う
    #   gate: 照合の合図（searchContentIndex が作る [int[]]。$null は今までどおり）。型は付けない（写しにすると、ほかのスレッドの書き込みが見えない）。
    #     [0]=止める印・[1]=件数の上限・[2..]=作業ごとの件数の欄・その後ろ=作業ごとの時間切れの欄。欄は書く側が 1 つで、値は増えるだけ（小さい値は書かない）。自分の欄には、本文インデックスのファイル 1 件が最後まで成功してから、その件数までを書く（途中の件数は書かない。飛ばしたファイルの件数が欄に残って、後の作業が早く数えるだけに切り替わり、表の行が足りなくなるのを防ぐ）
    #     gate があるとき、max+1 件目を作った時点か、自分より前の作業の欄の和 + 自分の件数が上限を超えた時点で、行を作らずに件数だけを数える（戻らない）。
    #     照合の時間切れは、投げずに Timeout で返す（それまでに作った行を返す）
    #   slot: gate の自分の番号 / checkEvery: gate を見る間隔（ヒットの数）
    # 数えるだけの間（上限を超えた後）は、行を作らず件数だけを数える。lines の照合では、本文インデックスのファイル 1 件の残りを .NET の中で数える（countContentIndexLineHits）
    # 照合が時間切れ（RegexMatchTimeoutException）で、gate が無ければ、そのまま呼び出し元へ伝える
    param (
        $contentIndexFiles,
        [int]$start,
        [int]$count,
        [regex]$regex,
        [int]$max,
        [regex]$textRegex = $null,
        [string]$scanMode = "scan",
        $cache = $null,
        [regex]$include = $null,
        [regex]$exclude = $null,
        [regex]$excludePlace = $null,
        $stopSignal = $null,
        $gate = $null,
        [int]$slot = 0,
        [int]$checkEvery = 64,
        $native = $null,
        [bool]$wrapHits = $true
    )

    # 並列検索の別スレッドでも動くよう、コマンドレットは使わない
    $hits = [System.Collections.Generic.List[psobject]]::new()
    # C# の部品の道では、同じヒットを包まずに C# の型の一覧にも入れる（全件の出力が、1 件ごとに型を変えずに C# の書き手へ渡すため。search_export.ps1）
    # （$() に入れると空の一覧が開かれて $null になるので、if の文で入れる）
    $nativeHits = $null
    if ($null -ne $native) { $nativeHits = [System.Activator]::CreateInstance([System.Collections.Generic.List`1].MakeGenericType($native.Hit)) }
    # 包まないときは、Hits も同じ一覧にする（1 件ずつ PSObject に包む手間を省く）
    $wrap = $null -eq $native -or $wrapHits; if (!$wrap) { $hits = $nativeHits }
    $skipped = [System.Collections.Generic.List[string]]::new()
    $end = [Math]::Min($contentIndexFiles.Count, $start + $count)
    $lf = [char]10
    $mark = [char]0x1E
    $mode = if ($null -eq $textRegex) { "scan" } else { $scanMode }
    $gated = $null -ne $gate
    $slotIndex = 2 + $slot
    $limit = if ($gated) { $gate[1] } else { 0 }
    $timeoutIndex = if ($gated) { 2 + ($gate.Length - 2) / 2 + $slot } else { 0 }
    $counting = $false        # 数えるだけの照合に切り替えたか（戻らない）
    $total = 0                # 作った行と数えた件数の合計
    $written = 0              # 自分の欄に書いた最大の値
    $sinceCheck = 0
    $lineTick = 0
    $halt = $false
    $timedOut = $false
    $countRegex = $null       # 数えるだけの照合に使う、1 行 1 件で数える正規表現（lines のとき、要るときに作る）
    # C# の部品で照合するときの頼み（ファイルごとに中身と件数を入れ直す）
    $nativeRequest = if ($null -ne $native) { newNativeMatchRequest $native $regex $textRegex $mode $include $exclude $excludePlace $max $gate $slot $checkEvery } else { $null }
    for ($i = $start; $i -lt $end; $i++) {
        # 本文インデックスのファイル 1 件ごとに中止を見る（行ごとには見ない）。ここまでのヒットを返す
        if ($halt -or ($null -ne $stopSignal -and $stopSignal.Stop)) { break }
        if ($gated) {
            if ($gate[0] -ne 0) { break }
            if (!$counting) {
                $prior = 0
                for ($g = 2; $g -lt $slotIndex; $g++) { $prior += $gate[$g] }
                if ($prior + $total -gt $limit) { $counting = $true }
            }
            if ($total -gt $written) { $written = $total; $gate[$slotIndex] = $total }
            $sinceCheck = 0
        }
        $contentIndexFile = $contentIndexFiles[$i]
        $hitsBefore = $hits.Count
        $fileTotal = $total
        $fileCounting = $counting
        try {
            # 候補の行が分かっているファイルは、C# の部品で候補の行だけを途中から読む（読めなければ $null で、全体を読んで照合する）
            $found = if ($null -ne $nativeRequest) { matchNativeContentIndexRange $native $nativeRequest $contentIndexFile $cache $hits.Count $counting $total $lineTick }
            $read = if ($null -eq $found) { readContentIndexSearchText $contentIndexFile $cache } else { @{} }
            $text = $read.Text
            $places = $read.Places
            $cached = $read.Cached
            if ($null -ne $nativeRequest) {
                $found = if ($null -ne $found) { $found } else { matchNativeContentIndexFile $native $nativeRequest $contentIndexFile $text $hits.Count $counting $total $lineTick $cache $cached }
                if (!$found.Matched) { continue }
                # PowerShell の道と同じ List[psobject] に入れる（List[object] は @() に渡すと 5.1 で落ちるため。C# のヒットは PSObject に包まれる）。包まないときは Hits が NativeHits と同じ一覧
                if ($wrap) { $hits.AddRange([psobject[]]$found.Hits) }
                $nativeHits.AddRange($found.Hits)
                $total = $found.Total; $counting = $found.Counting; $lineTick = $found.LineTick; $halt = $found.Stopped
                if ($found.LimitReached) { return @{ Hits = $hits; NativeHits = $nativeHits; Skipped = $skipped; Count = $total; Timeout = $false } }
                # 1 行ずつの照合の時間切れは、作った行を残したまま、PowerShell の道と同じ例外にする（下の catch が扱う）
                if ($found.TimedOut) { throw [System.Text.RegularExpressions.RegexMatchTimeoutException]::new() }
                continue
            }
            # 一致しなければ、場所の一覧も作らずに次へ（場所の一覧は、一致したときか、キャッシュに入れるときだけ作る）。
            # 全文への照合が時間切れなら、このファイルは 1 行ずつ照合する
            $contentIndexMode = $mode
            $matched = $true
            if ($contentIndexMode -ne "scan") {
                try {
                    $matched = $textRegex.IsMatch($text)
                } catch [System.Text.RegularExpressions.RegexMatchTimeoutException] {
                    $contentIndexMode = "scan"
                }
            }
            if ($null -eq $places -and ($matched -or ($null -ne $cache -and !$cached))) {
                $places = readContentIndexPlaces $text
                # キャッシュの中身に場所の一覧が無ければ（C# の部品の道が入れたもの）、作った一覧を入れて次から使い回す
                if ($cached) { $read.Entry[3] = $places }
            }
            if ($null -ne $cache -and !$cached) {
                addContentIndexCacheEntry $cache $contentIndexFile $text $places
            }
            if (!$matched) { continue }

            $before = $hits.Count
            $lineMode = $contentIndexMode -eq "lines"
            if ($lineMode) {
                try {
                    $length = $text.Length
                    $p = 0            # 今の場所（places の番号）
                    $number = 0       # 今の場所で、pos までに数えた行の数
                    $pos = -1         # 行を数え終えた位置（-1 は場所が変わったので数え直し）
                    $lastP = -1       # 直前に判定した場所の番号（isTextBook を場所が変わったときだけ判定し直す）
                    $isTextBook = $false
                    # 数えるだけの間は、本文インデックスのファイル 1 件を .NET の中で数える（ヒット 1 件ごとの繰り返しをしない）
                    if ($counting -and (testContentIndexCountable $places $text $include $exclude $excludePlace)) {
                        if ($null -eq $countRegex) { $countRegex = newContentIndexCountRegex $textRegex }
                        $total += countContentIndexLineHits $text 0 $textRegex $countRegex
                        continue
                    }
                    $countable = $null
                    $m = $textRegex.Match($text)
                    while ($m.Success) {
                        $index = $m.Index
                        if ($index -ge $length) { break }
                        $lineStart = if ($index -eq 0) { 0 } else { $text.LastIndexOf($lf, $index - 1) + 1 }
                        $lineEnd = $text.IndexOf($lf, $index)
                        if ($lineEnd -lt 0) { $lineEnd = $length }
                        if ($lineStart -lt $length -and $text[$lineStart] -eq $mark) {
                            # メタ情報の行（ファイル名・場所の名前）の中の一致は捨てる
                            if ($lineEnd -ge $length) { break }
                            $m = $textRegex.Match($text, $lineEnd + 1)
                            continue
                        }
                        while ($p -lt $places.Count -and $places[$p].End -le $lineStart) { $p++; $pos = -1 }
                        if ($p -ge $places.Count) { break }
                        $place = $places[$p]
                        if ($p -ne $lastP) {
                            $isTextBook = ((getContentIndexFileKind $place.Book) -eq "テキスト")
                            $lastP = $p
                        }
                        # 場所の一覧に無い行（場所より前。開いてよい名前でない元のファイルの中など）は、場所の先頭から照合し直す。除く場所は、場所の終わりから
                        $skipTo = if ($lineStart -lt $place.Start) { $place.Start } elseif (($include -and !$include.IsMatch($place.Book)) -or ($exclude -and $exclude.IsMatch($place.Book)) -or ($excludePlace -and $excludePlace.IsMatch($place.Location))) { $place.End } else { -1 }
                        if ($skipTo -ge 0) {
                            if ($skipTo -ge $length) { break }
                            $m = $textRegex.Match($text, $skipTo)
                            continue
                        }
                        # 行番号と行の文字列は、行を作るときだけ作る（数えるだけなら、セル番地の判定に要るときの行だけ）
                        $needLine = !$counting
                        $line = $null
                        if ($needLine) {
                            if ($pos -lt 0) { $pos = $place.Start; $number = $place.FirstLine }
                            # 前に数えた位置から行の先頭までの改行を数える（Substring を作らない）
                            while ($pos -lt $lineStart) {
                                $n = $text.IndexOf($lf, $pos, $lineStart - $pos)
                                if ($n -lt 0) { break }
                                $number++
                                $pos = $n + 1
                            }
                            $pos = $lineStart
                        }
                        if ($needLine -or $place.CellPrefixed) {
                            $line = $text.Substring($lineStart, $lineEnd - $lineStart)
                        }
                        if ($place.CellPrefixed -and !(testCellPrefixedHit $regex $line)) {
                            # セル番地だけに一致した行はヒットにしない（行番号の数え方は崩さない）
                            if ($lineEnd -ge $length) { break }
                            $m = $textRegex.Match($text, $lineEnd + 1)
                            continue
                        }
                        if ($counting) {
                            $total++
                        } else {
                            if ($isTextBook) {
                                $line = truncateHitLine $line ($index - $lineStart)
                            }
                            $hits.Add([pscustomobject]@{
                                Root = $contentIndexFile.Root; RelPath = $contentIndexFile.RelPath; RelDir = $contentIndexFile.RelDir; FileName = $place.Book
                                Book = $place.Book; Location = $place.Location; LineNumber = $number; Line = $line
                            })
                            $total++
                            if ($max -ge 0 -and $hits.Count -gt $max) {
                                if (!$gated) { return @{ Hits = $hits; Skipped = $skipped; Count = $total; Timeout = $false } }
                                $counting = $true
                            }
                        }
                        if ($gated) {
                            $sinceCheck++
                            if ($sinceCheck -ge $checkEvery) {
                                $sinceCheck = 0
                                if ($gate[0] -ne 0 -or ($null -ne $stopSignal -and $stopSignal.Stop)) {
                                    $halt = $true
                                } elseif (!$counting) {
                                    $prior = 0
                                    for ($g = 2; $g -lt $slotIndex; $g++) { $prior += $gate[$g] }
                                    if ($prior + $total -gt $limit) { $counting = $true }
                                }
                                if ($halt) { break }
                            }
                        }
                        if ($lineEnd -ge $length) { break }
                        # 数えるだけに切り替わったら、このファイルの残りは .NET の中で数える
                        if ($counting) {
                            if ($null -eq $countable) { $countable = testContentIndexCountable $places $text $include $exclude $excludePlace }
                            if ($countable) {
                                if ($null -eq $countRegex) { $countRegex = newContentIndexCountRegex $textRegex }
                                $total += countContentIndexLineHits $text ($lineEnd + 1) $textRegex $countRegex
                                break
                            }
                        }
                        $m = $textRegex.Match($text, $lineEnd + 1)
                    }
                    continue
                } catch [System.Text.RegularExpressions.RegexMatchTimeoutException] {
                    # 全文への照合が時間切れなら、1 行ずつ照合し直す（このファイルで足した行・数えた件数は元に戻す）
                    if ($hits.Count -gt $before) { $hits.RemoveRange($before, $hits.Count - $before) }
                    $total = $fileTotal
                    $counting = $fileCounting
                }
            }
            # filter・scan（と lines の時間切れ）: 場所ごとに 1 行ずつ照合する
            foreach ($place in $places) {
                if ($include -and !$include.IsMatch($place.Book)) { continue }
                if ($exclude -and $exclude.IsMatch($place.Book)) { continue }
                if ($excludePlace -and $excludePlace.IsMatch($place.Location)) { continue }
                $isTextBook = ((getContentIndexFileKind $place.Book) -eq "テキスト")
                $number = $place.FirstLine - 1
                $pos = $place.Start
                while ($pos -lt $place.End) {
                    $n = $text.IndexOf($lf, $pos, $place.End - $pos)
                    if ($n -lt 0) { $n = $place.End }
                    $number++
                    $line = $text.Substring($pos, $n - $pos)
                    $pos = $n + 1
                    if ($counting) {
                        # 数えるだけの間は、1,024 行ごとにも止める印を見る
                        $lineTick++
                        if ($lineTick -ge 1024) {
                            $lineTick = 0
                            if (($null -ne $stopSignal -and $stopSignal.Stop) -or $gate[0] -ne 0) { $halt = $true; break }
                        }
                    }
                    $lineMatch = $regex.Match($line)
                    if (!$lineMatch.Success) { continue }
                    if ($place.CellPrefixed -and !(testCellPrefixedHit $regex $line)) { continue }
                    if ($counting) {
                        $total++
                    } else {
                        if ($isTextBook) {
                            $line = truncateHitLine $line $lineMatch.Index
                        }
                        $hits.Add([pscustomobject]@{
                            Root = $contentIndexFile.Root; RelPath = $contentIndexFile.RelPath; RelDir = $contentIndexFile.RelDir; FileName = $place.Book
                            Book = $place.Book; Location = $place.Location; LineNumber = $number; Line = $line
                        })
                        $total++
                        if ($max -ge 0 -and $hits.Count -gt $max) {
                            if (!$gated) { return @{ Hits = $hits; Skipped = $skipped; Count = $total; Timeout = $false } }
                            $counting = $true
                        }
                    }
                    if ($gated) {
                        $sinceCheck++
                        if ($sinceCheck -ge $checkEvery) {
                            $sinceCheck = 0
                            if ($gate[0] -ne 0 -or ($null -ne $stopSignal -and $stopSignal.Stop)) {
                                $halt = $true
                            } elseif (!$counting) {
                                $prior = 0
                                for ($g = 2; $g -lt $slotIndex; $g++) { $prior += $gate[$g] }
                                if ($prior + $total -gt $limit) { $counting = $true }
                            }
                            if ($halt) { break }
                        }
                    }
                }
                if ($halt) { break }
            }
        } catch {
            # 照合の時間切れは検索語の問題。合図が無ければ全体を中止する（そのまま伝える）。合図があれば、それまでに作った行を返して時間切れの欄に 1 を書き、
            # 中止にするか総数だけ数えられないことにするかは、受け取る側（searchContentIndex）が決める。
            # それ以外（読めない・形が崩れている・大きすぎる）は、そのファイルだけ飛ばして知らせる（C# の部品の誤りは飛ばさずに伝える）
            if ($_.Exception -is [System.Text.RegularExpressions.RegexMatchTimeoutException] -or $_.Exception.InnerException -is [System.Text.RegularExpressions.RegexMatchTimeoutException]) {
                if (!$gated) { throw }
                $timedOut = $true
                $gate[$timeoutIndex] = 1
                break
            }
            if (testNativeMatchFailure $_.Exception) { throw }
            if ($hits.Count -gt $hitsBefore) { $hits.RemoveRange($hitsBefore, $hits.Count - $hitsBefore) }
            if ($null -ne $nativeHits -and $nativeHits.Count -gt $hitsBefore) { $nativeHits.RemoveRange($hitsBefore, $nativeHits.Count - $hitsBefore) }
            $total = $fileTotal
            $counting = $fileCounting
            $skipped.Add($contentIndexFile.Path)
        }
    }
    if ($gated -and $total -gt $written) { $gate[$slotIndex] = $total }
    return @{ Hits = $hits; NativeHits = $nativeHits; Skipped = $skipped; Count = $total; Timeout = $timedOut }
}


# 正規表現の照合が時間切れになったときに、検索（searchContentIndex）が投げるメッセージ（出力の照合し直しも、これで時間切れを見分ける）
${contentIndexTimeoutMessage} = "正規表現の照合に時間がかかりすぎるため、検索を中止しました。正規表現を見直してください。"

# 本文インデックスのファイルの検索で、1 つのスレッドにまとめて渡す大きさの目安（バイト）
${contentIndexTaskBytes} = 16MB

# 本文インデックスのファイルの検索の各スレッドで動かすスクリプト。@{ Hits; Timeout; Skipped; Count } を返す
# gate が無いときの照合の時間切れは、Hits = $null・Timeout = $true で返す（gate があるときは、それまでの Hits を付けて Timeout = $true で返る）
${contentIndexWorkerScript} = {
    param ($contentIndexFiles, $start, $count, $regex, $max, $textRegex, $scanMode, $cache, $include, $exclude, $excludePlace, $stopSignal, $gate = $null, $slot = 0, $checkEvery = 64, $native = $null, $wrapHits = $true)
    try {
        $found = searchContentIndexFiles $contentIndexFiles $start $count $regex $max $textRegex $scanMode $cache $include $exclude $excludePlace $stopSignal $gate $slot $checkEvery $native ([bool]$wrapHits)
        @{ Hits = $found.Hits; NativeHits = $found.NativeHits; Timeout = $found.Timeout; Skipped = $found.Skipped; Count = $found.Count }
    } catch {
        if ($_.Exception -is [System.Text.RegularExpressions.RegexMatchTimeoutException] -or
            $_.Exception.InnerException -is [System.Text.RegularExpressions.RegexMatchTimeoutException]) {
            @{ Hits = $null; Timeout = $true; Skipped = $null; Count = 0 }
        } else {
            throw
        }
    }
}


function getHitRunCount {
    # まとまり（searchContentIndexFiles の Runs の要素）の一覧の、行の数の合計
    param (
        $runs
    )

    $count = 0
    foreach ($run in $runs) { $count += $run.Lines.Count }
    return $count
}


function getHitRunIndex {
    # まとまりの一覧の、ヒットの番号（見つかった順の 0 始まり）→ まとまりの番号（RunOf）・まとまりの中の位置（OffsetOf）の表。
    # 多くのヒットを番号の順に読むとき（expandHitRuns・並べ替えた順で多くの行を作る ensureRows）に 1 回だけ作る
    param (
        $runs
    )

    $count = getHitRunCount $runs
    $runOf = New-Object 'int[]' $count
    $offsetOf = New-Object 'int[]' $count
    $index = 0
    for ($r = 0; $r -lt $runs.Count; $r++) {
        for ($i = 0; $i -lt $runs[$r].Lines.Count; $i++) {
            $runOf[$index] = $r
            $offsetOf[$index] = $i
            $index++
        }
    }
    return @{ RunOf = $runOf; OffsetOf = $offsetOf }
}


function expandHitRuns {
    # まとまりの一覧を、1 行ずつの PSCustomObject（Root; RelPath; RelDir; FileName; Book; Location; LineNumber; Line）の一覧にする。
    # order（見つかった順の 0 始まりの番号の並び）があればその順、無ければ見つかった順。番号 → まとまりと位置の表を 1 回作ってから並べる（番号ごとに探さない）。
    # 出力（search_export.ps1 の writeSearchExportShown。書き出す司令のスレッド）・計測・テストなど、1 件ずつの形が要るときだけ使う（検索の途中では作らない）。
    # 配列で返す（List[object] を @() に渡すと型が合わずに落ちるため）
    param (
        $runs,
        $order = $null
    )

    $table = getHitRunIndex $runs
    $runOf = $table.RunOf
    $offsetOf = $table.OffsetOf
    $total = $(if ($null -eq $order) { $runOf.Length } else { $order.Count })
    $rows = New-Object 'System.Collections.Generic.List[object]' $total
    for ($k = 0; $k -lt $total; $k++) {
        $number = $(if ($null -eq $order) { $k } else { $order[$k] })
        $run = $runs[$runOf[$number]]
        $i = $offsetOf[$number]
        $rows.Add([pscustomobject]@{
            Root = $run.Root; RelPath = $run.RelPath; RelDir = $run.RelDir; FileName = $run.FileName
            Book = $run.Book; Location = $run.Location; LineNumber = $run.LineNumbers[$i]; Line = $run.Lines[$i]
        })
    }
    return , $rows.ToArray()
}


function newContentIndexWorkerPool {
    # 本文インデックスのファイルの照合のプール（WorkerPool）を作る。各スレッドには照合に要る関数と値だけを読み込む。
    # 利用者が結果を待つ処理のため、優先度は下げない（docs/design/structure/threads.md「スレッドの一覧」）
    param (
        [int]$workers = (getWorkerCount)
    )

    $state = newWorkerState @("searchContentIndexFiles", "testCellPrefixedHit", "readContentIndexPlaces", "addContentIndexPlace", "getIndexRebuildMessage", "testContentIndexCellPrefixed", "testCellPrefixedPlace", "convertContentIndexMetaToPlace", "decodeContentIndexValue", "getContentIndexFileKind", "getOfficeFileKind", "testTextExtension", "testPdfExtension", "truncateHitLine", "testSourceBookName", "testContentIndexCountable", "newContentIndexCountRegex", "countContentIndexLineHits", "newNativeMatchRequest", "newNativeContentRules", "addContentIndexCacheEntry", "readContentIndexSearchText", "matchNativeContentIndexFile", "matchNativeContentIndexRange", "testNativeMatchFailure") `
        @("contentIndexMark", "contentIndexVersion", "contentIndexSplitVersion", "indexRebuildMessage", "officeFileKinds", "contentIndexPlaceKeys", "placeKindShape", "placeKindComment", "placeKindHeaderFooter", "placeKindEmbed", "textExtensions", "pdfExtensions", "officeExtensions", "displayControlChars", "hitLineMaxChars", "hitLineBeforeMatchChars", "contentIndexSearchMaxBytes", "nativeMatchFailureKey")
    return [WorkerPool]::new($workers, $state, $Host, "Normal")
}


function splitContentIndexTasks {
    # 本文インデックスのファイルの並びを、1 つのスレッドに渡す単位（@{ Start; Count }）に分ける（合計がおよそ contentIndexTaskBytes になるまでまとめる）
    param (
        $contentIndexFiles,
        [long]$taskBytes = ${contentIndexTaskBytes},
        [long]$headBytes = 0
    )

    # headBytes（0 は使わない）: 先頭の作業の大きさ。作業ごとに 2 倍にして taskBytes まで大きくする。
    # 上限を超えて数えるとき、表に入る先頭の分を早く返すため（先頭の作業が大きいと、その全体を照合し終えるまで表が埋まらない）
    $tasks = New-Object System.Collections.Generic.List[hashtable]
    $start = 0
    $bytes = 0L
    $target = if ($headBytes -gt 0 -and $headBytes -lt $taskBytes) { $headBytes } else { $taskBytes }
    for ($i = 0; $i -lt $contentIndexFiles.Count; $i++) {
        $bytes += [long]$contentIndexFiles[$i].Size
        if ($bytes -ge $target -or $i -eq $contentIndexFiles.Count - 1) {
            $tasks.Add(@{ Start = $start; Count = $i - $start + 1 })
            $start = $i + 1
            $bytes = 0L
            $target = [Math]::Min($taskBytes, $target * 2)
        }
    }
    return , $tasks
}


function getNativeProgressHits {
    # searchContentIndex の onProgress の 5 つ目に渡す、newHits と同じヒットを包まずに入れた C# の型の一覧（作業の NativeHits）。
    # C# の部品の道で、表に入れずに捨てた行が無い（件数が newHits と同じ）ときだけ。ほかは $null
    param (
        $nativeHits,
        [int]$count
    )

    if ($null -eq $nativeHits -or $nativeHits.Count -ne $count) {
        return $null
    }
    return , $nativeHits
}


function searchContentIndex {
    # 本文インデックスのファイルをワードで検索し、ヒットした行を返す（画面の検索処理）。
    #   contentIndexFiles        : findContentIndexFiles・getContentIndexFiles の結果
    #   simpleMatch  : $true なら文字どおりに検索する。$false なら正規表現として検索し、正規表現として不正なら文字どおりに検索する
    #   limit        : 件数の上限（0 は上限なし）。表（Hits）には上限までを入れ、超えた分は止めずに数え続けて HitTotal に入れる。headCount は先に照合したファイル名のヒットの数（matchFileNames。上限と HitTotal に含める）
    #   stopSignal   : Stop を持つもの（検索の要求。$null は止めない）。Stop が立ったら、本文インデックスのファイル 1 件ごとに止める（作業スレッドにも同じものを渡す）
    #   caseSensitive: 英字の大文字・小文字を区別する（newSearchRegex）
    #   fileFilter   : 対象ファイル（newFileFilter）。元のファイル名が一致しないものは検索しない
    #   workerCount  : 並列に検索するスレッドの数（0 は CPU のコア数から決める。最大 4）
    #   cache        : 読んだ本文インデックスのファイルの内容を次の検索で使い回す入れ物（newTsvTextCache。$null は使い回さない）
    #   includeShapes / includeComments: 図形・コメントの場所（"<シート名>[図形]" 等）も検索する（newPlaceExclude）
    #   taskBytes    : 1 つのスレッドにまとめて渡す大きさの目安（バイト）
    #   onProgress   : 1 つの作業を照合するたびに呼ぶ { param($done, $total, $newHits, $hitTotal, $nativeHits) }（done・total は本文インデックスのファイルの数。hitTotal は今までの件数。nativeHits は getNativeProgressHits）
    #   pool         : 照合に使うプール（newContentIndexWorkerPool。検索の司令が使い回す）。$null なら、並列にするときだけ作って最後に閉じる
    #   checkEvery   : 作業が照合の合図（件数・止める印）を見る間隔（ヒットの数）
    #   keepHits     : $false なら Hits に溜めない（出力のために上限なしで照合し直すとき。ヒットは onProgress だけで受け取る。C# の部品の道では newHits を包まない＝wrapHits）
    # @{ Hits; SimpleMatch（実際に文字どおり検索したか）; Total（本文インデックスのファイルの数）; Truncated（上限を超えた）; HitTotal（上限を超えた分も含む件数。中止・総数の時間切れは -1）;
    #    CountTimeout（上限を超えた後の照合が時間切れで、総数が数えられなかった）; Cancelled; Skipped（飛ばしたファイルのパスの一覧） } を返す。
    # 中止（Cancelled）のとき、途中で止めたジョブのヒット・Skipped は結果にも画面にも入れない（止める前に終えたジョブの分だけを返す）。
    # Hits の各要素は PSCustomObject（Root; RelPath（本文インデックスのファイル）; RelDir; FileName; Book; Location; LineNumber; Line）。C# の部品で照合したときは同じ項目の C# のクラス（使うかは getNativeCore だけが決め、使えないときは PowerShell の道。作業のスレッドへは決めた結果を渡す）
    param (
        [string]$word,
        $contentIndexFiles,
        [bool]$simpleMatch = $false,
        [int]$limit = 0,
        $stopSignal = $null,
        [bool]$caseSensitive = $false,
        [string]$fileFilter = "",
        [int]$workerCount = 0,
        $cache = $null,
        [bool]$includeShapes = $true,
        [bool]$includeComments = $true,
        [long]$taskBytes = ${contentIndexTaskBytes},
        [scriptblock]$onProgress = $null,
        $pool = $null,
        [int]$checkEvery = 64,
        [bool]$keepHits = $true, [int]$headCount = 0
    )

    $search = newSearchRegex $word $simpleMatch $caseSensitive
    $filter = newFileFilter $fileFilter
    $excludePlace = newPlaceExclude $includeShapes $includeComments
    $native = getNativeCore
    $hits = New-Object System.Collections.Generic.List[psobject]
    $skipped = New-Object System.Collections.Generic.List[string]
    $result = @{ Hits = $hits; SimpleMatch = $search.SimpleMatch; Total = $contentIndexFiles.Count; Truncated = ($limit -gt 0 -and $headCount -gt $limit); HitTotal = $headCount; CountTimeout = $false; Cancelled = $false; Skipped = $skipped }
    $timeoutMessage = ${contentIndexTimeoutMessage}
    $tasks = splitContentIndexTasks $contentIndexFiles $taskBytes $(if ($limit -gt 0) { [long]($taskBytes / 64) } else { 0 })
    $workers = if ($pool) { $pool.Size } elseif ($workerCount -gt 0) { $workerCount } else { getWorkerCount }
    if ($tasks.Count -lt 2) { $workers = 1 }
    # 照合の合図（件数の上限を超えたら、表に入らない分を行を作らずに数えるため）。[0]=止める印・[1]=上限・[2..]=作業ごとの件数・その後ろ=作業ごとの時間切れ
    $gate = $null
    if ($limit -gt 0) {
        $gate = [int[]]::new(2 + 2 * $tasks.Count)
        $gate[1] = [Math]::Max(0, $limit - $headCount)
    }
    $ownPool = $null
    $pending = New-Object System.Collections.Generic.Queue[hashtable]
    $drain = $false   # 中止したとき、残った作業を受け取って捨てる（プールを使い回せる）。時間切れ・打ち切り・例外のときは Cancel で捨てる
    try {
        if ($workers -le 1) {
            $pool = $null
        } elseif ($null -eq $pool) {
            $ownPool = newContentIndexWorkerPool $workers
            $pool = $ownPool
        }
        $next = 0
        while ($next -lt $tasks.Count -or $pending.Count -gt 0) {
            if ($null -ne $stopSignal -and $stopSignal.Stop) {
                $result.Cancelled = $true
                $drain = $true
                break
            }
            if ($pool) {
                while ($pending.Count -lt $workers * 2 -and $next -lt $tasks.Count) {
                    $max = if ($limit -gt 0) { [Math]::Max(0, $limit - $headCount - $hits.Count) } else { -1 }
                    $task = $tasks[$next]
                    $job = $pool.Submit(${contentIndexWorkerScript}.ToString(), @($contentIndexFiles, $task.Start, $task.Count, $search.Regex, $max, $search.TextRegex,
                            $search.ScanMode, $cache, $filter.Include, $filter.Exclude, $excludePlace, $stopSignal, $gate, $next, $checkEvery, $native, $keepHits))
                    $job.Done = $task.Start + $task.Count
                    $job.Slot = $next
                    $pending.Enqueue($job)
                    $next++
                }
                $received = $pending.Dequeue()
                $output = $pool.Receive($received)
                if ($output[0].Timeout -and $null -eq $output[0].Hits) { $result.HitTotal = -1; throw $timeoutMessage }
                $found = $output[0]
                $slot = $received.Slot
                $done = $received.Done
            } else {
                $task = $tasks[$next]
                $slot = $next
                $next++
                $done = $task.Start + $task.Count
                $max = if ($limit -gt 0) { [Math]::Max(0, $limit - $headCount - $hits.Count) } else { -1 }
                try {
                    $found = searchContentIndexFiles $contentIndexFiles $task.Start $task.Count $search.Regex $max $search.TextRegex $search.ScanMode $cache $filter.Include $filter.Exclude $excludePlace $stopSignal $gate $slot $checkEvery $native $keepHits
                } catch [System.Text.RegularExpressions.RegexMatchTimeoutException] {
                    $result.HitTotal = -1
                    throw $timeoutMessage
                }
            }
            $newHits = $found.Hits
            $newSkipped = $found.Skipped
            # 作業の途中で止められたときは、その作業のヒットを結果にも進み具合にも入れない（途中までの作業のため）
            if ($null -ne $stopSignal -and $stopSignal.Stop) {
                $result.Cancelled = $true
                $drain = $true
                break
            }
            $skipped.AddRange([string[]]@($newSkipped))
            $result.HitTotal += $found.Count
            # 表に入りきらない行は捨てる（総数は数えてある。全件が要る出力は、照合し直して書く）
            $max = if ($limit -gt 0) { [Math]::Max(0, $limit - $headCount - $hits.Count) } else { -1 }
            if ($max -ge 0 -and $newHits.Count -gt $max) {
                $newHits.RemoveRange($max, $newHits.Count - $max)
            }
            if ($limit -gt 0 -and $result.HitTotal -gt $limit) { $result.Truncated = $true }
            if ($keepHits) { $hits.AddRange($newHits) }
            if ($onProgress) {
                & $onProgress $done $contentIndexFiles.Count $newHits $result.HitTotal (getNativeProgressHits $found.NativeHits $newHits.Count)
            }
            if ($found.Timeout) {
                # 上限を超えた後の照合の時間切れ: 表は埋まっているので、総数だけが数えられない。表に入る分の途中で切れたなら、これまでどおり中止にする
                if (!$result.Truncated) { $result.HitTotal = -1; throw $timeoutMessage }
                $result.CountTimeout = $true
                break
            }
        }
    } finally {
        if ($null -ne $gate) { $gate[0] = 1 }
        foreach ($job in $pending) {
            if ($drain) {
                # 各作業はファイル 1 件ごとに Stop を見て早く終わる。受け取って捨てれば、プールを次の検索で使い回せる
                try { [void]$pool.Receive($job) } catch { }
            } else {
                $pool.Cancel($job)
            }
        }
        if ($ownPool) { $ownPool.Close() }
    }
    if ($result.Cancelled -or $result.CountTimeout) { $result.HitTotal = -1 }
    return $result
}


function searchFileNames {
    # ファイル名検索の対象（selectFileNameTargets）を検索条件で照合する（matchFileNames）。検索の条件は searchContentIndex と同じ形で受け取る。
    # 照合の時間切れは、本文の照合と同じ文言の例外にする。@{ Hits; Count; Cancelled } を返す
    param (
        $targets,
        [string]$word,
        [bool]$simpleMatch,
        [bool]$caseSensitive,
        [string]$fileFilter,
        [string]$root,
        [int]$limit = 0,
        $stopSignal = $null,
        [bool]$folderNames = $false   # フォルダ名も照合する（matchFileNames）
    )

    $search = newSearchRegex $word $simpleMatch $caseSensitive
    try {
        return (matchFileNames $targets $search (newFileFilter $fileFilter) $root $limit $stopSignal $folderNames)
    } catch [System.Text.RegularExpressions.RegexMatchTimeoutException] {
        throw ${contentIndexTimeoutMessage}
    }
}

function getContentIndexFiles {
    # 検索対象の本文インデックスのファイルを集め、@{ Folders; ContentIndexFiles } を返す。
    #   folders: 検索対象インデックスのフォルダ（文字列。フォルダ以下すべて）、または
    #            @{ Root（インデックスのフォルダ）; RelPath（その中のフォルダ。空は Root 自身）; Recurse（$false は直下のファイルだけ） }
    #   Folders: フォルダごとの @{ Path; Root（フルパス）; Exists; Count }
    #   ContentIndexFiles  : findContentIndexFiles の結果をつないだもの（入れ子のフォルダを選んでも重複しない）
    #   onProgress: 数えた件数を知らせる { param($count) }
    #   stopSignal: Stop を持つもの（検索の要求。$null は止めない）。Stop が立ったら、検索対象のフォルダ 1 つごとに止め、ここまでの結果を返す
    #   listing   : 列挙の使い回しの入れ物（newContentIndexListing。$null は使い回さない）。置き場が変わっていないと確かめられる間は、
    #               同じ検索対象を前に列挙した結果を使う（findListedContentIndexFiles。結果は列挙し直したときと同じ）
    param (
        [object[]]$folders = @($workspace.IndexDir),
        [scriptblock]$onProgress = $null,
        $stopSignal = $null,
        $listing = $null
    )

    $folderInfo = New-Object System.Collections.Generic.List[object]
    $contentIndexFiles = New-Object System.Collections.Generic.List[hashtable]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($target in $folders) {
        if ($null -ne $stopSignal -and $stopSignal.Stop) { break }
        if ($target -is [string]) {
            $target = @{ Root = $target; RelPath = ""; Recurse = $true }
        }
        $relPath = ([string]$target.RelPath).Trim("\")
        $dir = if ($relPath) { "$(([string]$target.Root).TrimEnd('\'))\${relPath}" } else { [string]$target.Root }
        $root = resolveContentIndexRoot ([string]$target.Root)
        if ($null -eq $root -or ![System.IO.Directory]::Exists((toLongPath $dir))) {
            $folderInfo.Add(@{ Path = $dir; Root = ""; Exists = $false; Count = 0 })
            continue
        }
        $found = findListedContentIndexFiles $listing $root $relPath ([bool]$target.Recurse)
        $folderInfo.Add(@{ Path = $dir; Root = $root; Exists = $true; Count = $found.Count })
        foreach ($contentIndexFile in $found) {
            if ($seen.Add($contentIndexFile.Path)) { $contentIndexFiles.Add($contentIndexFile) }
        }
        if ($onProgress) { & $onProgress $contentIndexFiles.Count }
    }
    # フォルダの順、フォルダの中は名前の順（findContentIndexFiles と同じ）。検索対象を複数選んだときも順が崩れないよう並べ直す。
    # 検索対象が 1 つなら、findContentIndexFiles が並べた順のまま
    # （if の式で受けると、1 件の配列が要素に開かれるので、文で分ける）
    $sorted = $contentIndexFiles.ToArray()
    if ($folderInfo.Count -gt 1) {
        $sorted = sortContentIndexEntries $contentIndexFiles
    }
    return @{ Folders = $folderInfo.ToArray(); ContentIndexFiles = $sorted }
}

function newContentIndexListing {
    # 本文インデックスのファイルの列挙の結果を、置き場が変わっていないと確かめられる間だけ使い回す入れ物を作る（getContentIndexFiles の listing）。
    # 検索の司令が、用意の空の検索の前に作り、用意で列挙した結果を 1 回目の検索で使い回す（使い終えたら closeContentIndexListing で閉じる）。
    # 置き場 indexDir の下の変化（ファイル・フォルダの作成・削除・改名・書き込み・大きさ・作成日時）を FileSystemWatcher で見張り、
    # 知らせが 1 つでも来たら（見張りの失敗・知らせの溢れを含む）、それからは使い回さない。
    # 知らせは見張りのスレッドから、PowerShell を動かさずに Changes（ConcurrentDictionary の set_Item）に入れる
    # （スクリプトブロックを渡すと、ランスペースの無いスレッドで動かせず、プロセスが落ちるため）。
    # 見張りは置き場のフォルダを開いたままにし、その上のフォルダ（ワークスペース）を移せなくするので、使い終えたらすぐ閉じる。
    # 置き場が無い・見張りを始められないときは $null（使い回さない）。
    # 返す: Synchronized の @{ Root（置き場。resolveContentIndexRoot の形）; Watcher; Changes; Closed; Found（検索対象のキー → findContentIndexFiles の結果） }
    param (
        [string]$indexDir
    )

    $root = resolveContentIndexRoot $indexDir
    if ($null -eq $root) {
        return $null
    }
    $watcher = $null
    try {
        $watcher = New-Object System.IO.FileSystemWatcher
        $watcher.Path = $root
        $watcher.IncludeSubdirectories = $true
        $watcher.NotifyFilter = [System.IO.NotifyFilters]"FileName, DirectoryName, LastWrite, Size, CreationTime"
        $changes = New-Object 'System.Collections.Concurrent.ConcurrentDictionary[object,object]'
        # set_Item(object, object) は、どの知らせの型（送り手, 中身）にも結べる。送り手（見張り）を鍵にするので、入るのは 1 件だけ
        $setItem = $changes.GetType().GetMethod("set_Item")
        $onChange = [System.Delegate]::CreateDelegate([System.IO.FileSystemEventHandler], $changes, $setItem)
        $watcher.add_Changed($onChange)
        $watcher.add_Created($onChange)
        $watcher.add_Deleted($onChange)
        $watcher.add_Renamed([System.Delegate]::CreateDelegate([System.IO.RenamedEventHandler], $changes, $setItem))
        $watcher.add_Error([System.Delegate]::CreateDelegate([System.IO.ErrorEventHandler], $changes, $setItem))
        $watcher.EnableRaisingEvents = $true
    } catch {
        if ($null -ne $watcher) { $watcher.Dispose() }
        return $null
    }
    return [hashtable]::Synchronized(@{
            Root = $root; Watcher = $watcher; Changes = $changes; Closed = $false
            Found = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::Ordinal)
        })
}

function closeContentIndexListing {
    # 列挙の使い回しの入れ物（newContentIndexListing）の見張りを止め、それからは使い回さない。$null でもよく、何度呼んでもよい（どのスレッドからでもよい）
    param (
        $listing
    )

    if ($null -eq $listing) {
        return
    }
    $listing.Closed = $true
    $listing.Watcher.Dispose()
}

function testContentIndexListingFresh {
    # 入れ物（newContentIndexListing）の列挙の結果を、検索対象（root の下の relPath）に使ってよいか:
    # 閉じていない・見張りを始めてから置き場の下に変化の知らせが無い・検索対象が見張っている置き場の下（.. を含まない）
    param (
        $listing,
        [string]$root,
        [string]$relPath
    )

    if ($null -eq $listing -or $listing.Closed -or !$listing.Changes.IsEmpty -or $relPath.Contains("..")) {
        return $false
    }
    return (testSameName $root $listing.Root) -or $root.StartsWith($listing.Root + "\", [System.StringComparison]::OrdinalIgnoreCase)
}

function findListedContentIndexFiles {
    # findContentIndexFiles と同じ結果を返す。入れ物 listing（newContentIndexListing。$null 可）を使ってよければ（testContentIndexListingFresh）、
    # 同じ検索対象（root・relPath・recurse が文字どおり同じ）を前に列挙した結果を、列挙せずに返す。無ければ列挙し、結果を入れ物に残す
    # （列挙の間に置き場が変われば知らせが来るので、残した結果はそれからは使われない）
    param (
        $listing,
        [string]$root,
        [string]$relPath,
        [bool]$recurse
    )

    $usable = testContentIndexListingFresh $listing $root $relPath
    $key = "$root`t$relPath`t$recurse"
    $found = $null
    if ($usable -and $listing.Found.TryGetValue($key, [ref]$found)) {
        return , $found
    }
    $found = findContentIndexFiles $root $relPath $recurse
    if ($usable) {
        $listing.Found[$key] = $found
    }
    return , $found
}

function resolveContentIndexRoot {
    # 検索対象のインデックスのフォルダ root を、末尾の \ を除いた絶対パスにする。フォルダが無ければ $null。
    # 絶対パス（\\?\ 付きでない）は .NET で確かめる（Test-Path・Resolve-Path はプロバイダーを通るので、初めて動かすときと 1 回ごとに遅い）。
    # 相対パス・PowerShell のドライブなどは、今までどおり Test-Path・Resolve-Path で確かめる
    param (
        [string]$root
    )

    if (($root -match '^[A-Za-z]:\\' -or $root -match '^\\\\[^?.]') -and !$root.StartsWith("\\?\")) {
        try {
            if (![System.IO.Directory]::Exists((toLongPath $root))) { return $null }
            return [System.IO.Path]::GetFullPath($root).TrimEnd("\")
        } catch {
            return $null
        }
    }
    if (!(Test-Path -LiteralPath $root -PathType Container)) { return $null }
    return (Resolve-Path -LiteralPath $root).ProviderPath.TrimEnd("\")
}