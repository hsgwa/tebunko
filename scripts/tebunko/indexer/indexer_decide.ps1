# 1 ファイルを取り込み直すかどうかの判断（差分取り込みの要）。
# ファイルにも画面にも触らないため、そのままテストできる（tests\tebunko\indexer\indexer_decide.Tests.ps1）。

# 読み取る内容（抽出版）。読み取る場所を増やしたら、その形式の版を上げる。
# 前の版で取り込んだファイルは、更新が無くても取り込み直す（取り込み一覧の「抽出版」。空は 1）
#   2: Excel（.xlsx / .xlsm）の図形・コメントを読む。
#      Word・PowerPoint のコメント・SmartArt・グラフを読み、Word のテキストボックスを本文から図形に分ける
#      （Word・PowerPoint は旧形式も新形式に変換してから読むため、.doc / .ppt も上げる）
#   3: Excel のグラフ・SmartArt（表示のグラフシートを含む）を読む。
#      グラフの読み方を、タイトル・軸ラベル・系列名だけにし、項目名は読まないようにする
#      （.xlsx / .xlsm はグラフ・SmartArt を読むようになった分で 3。.docx / .docm / .pptx / .pptm は
#      項目名を読まなくなった分だけ上げる。.doc / .ppt はこのアイテムでは上げない）
#   4: Excel（.xlsx / .xlsm）のヘッダー・フッター（表示のワークシート・グラフシート）を読む。
#   4（.docx / .docm / .doc / .pptx / .pptm）: Word・PowerPoint に埋め込んだ Office のファイル（Word 文書・Excel ブック・
#      PowerPoint）の中の文字を、"ページNNN[埋め込みN]"・"スライドNNN[埋め込みN]" として読む
#      （.doc は Word が新形式に変換した後も埋め込みが残るため上げる。.ppt は変換後に埋め込みが残らないため上げない）。
#   5（.pptx / .pptm / .ppt）: PowerPoint のスライドマスター・レイアウト・ノートマスターの、プレースホルダー以外の文字を
#      "スライドマスター"・"ノートマスター" として読む（.ppt も .pptx に変換してから読むため、ここで上げる）。
#   5（.xlsx / .xlsm / .xls / .xlsb）: Excel のセルの字を画面の表示（日付・通貨などを PC の地域の設定の規則で書いた字）にする
#      （Excel の道はテキスト保存に Local を付け、C# の部品の読み手は画面の表示の字の型で読む。.xls・.xlsb も Excel の道の字が変わるため上げる。
#      ほかの形式の版と数をそろえて 5 にする）。
${extractVersions} = @{
    ".xlsx" = 5; ".xlsm" = 5; ".xls" = 5; ".xlsb" = 5
    ".docx" = 4; ".docm" = 4; ".doc" = 4
    ".pptx" = 5; ".pptm" = 5; ".ppt" = 5
}

function getExtractVersion {
    # ファイルの形式（拡張子）の今の抽出版を返す
    param (
        [string]$path
    )

    $version = ${extractVersions}[[System.IO.Path]::GetExtension($path).ToLowerInvariant()]
    return $(if ($null -eq $version) { 1 } else { $version })
}

function testExtractOutdated {
    # 取り込み一覧の行が、今の抽出版より前の版で取り込んだものか
    param (
        $row
    )

    $version = 1
    if ($row.抽出版) {
        [void][int]::TryParse([string]$row.抽出版, [ref]$version)
    }
    return ($version -lt (getExtractVersion $row.相対パス))
}

function getIngestDecision {
    # 前回の取り込み一覧の行と、いまのファイルの更新日時・サイズから、取り込むかどうかと、その理由を返す。
    #   Ingest: 取り込むか / Reason: done（取り込み済み）・failed（前回失敗。再取り込みするかは呼び出し元が決める）・
    #            new（一覧に無い）・updated（更新された）・pending（前回未完了）・lost（インデックスが無い・壊れている）・
    #            outdated（前の抽出版で取り込んだ）
    param (
        $old,                 # 前回の取り込み一覧の行（無ければ $null）
        [string]$updated,     # いまのファイルの更新日時（formatFileTime）
        [string]$size,        # いまのファイルのサイズ（文字列）
        [bool]$indexComplete  # インデックス（TSV）がそろっているか（状態が「済」のときだけ意味がある）
    )

    # 前回と更新日時・サイズが同じで、前回「未取り込み」で終わっていなければ、同じファイルとみなす
    $sameFile = ($old -and $old.更新日時 -eq $updated -and $old.サイズ -eq $size -and $old.状態 -ne ${stateNew})
    # 取り込み済みでも、インデックス（TSV）が無くなっていれば取り込み直す。
    # 一覧だけを見ると「済」のままになり、検索しても出てこない状態が続くため
    $lostIndex = ($sameFile -and $old.状態 -eq ${stateDone} -and -not $indexComplete)

    if ($sameFile -and -not $lostIndex) {
        if ($old.状態 -eq ${stateFailed}) {
            return @{ Ingest = $false; Reason = "failed" }
        }
        if (testExtractOutdated $old) {
            return @{ Ingest = $true; Reason = "outdated" }
        }
        return @{ Ingest = $false; Reason = "done" }
    }
    if ($lostIndex) {
        return @{ Ingest = $true; Reason = "lost" }
    }
    if ($null -eq $old) {
        return @{ Ingest = $true; Reason = "new" }
    }
    if ($old.状態 -eq ${stateNew}) {
        return @{ Ingest = $true; Reason = "pending" }
    }
    return @{ Ingest = $true; Reason = "updated" }
}

# 利用者が使っている PowerPoint のために取り込めなかったファイルの理由（取り込み一覧の「エラー」列と、［ファイルの一覧］の失敗の行の ToolTip に出す。
# 状態は「未取り込み」のまま残すので、閉じてからの次の更新で、再取り込みを選ばなくても取り込む）
${postponedReasonRunning} = "PowerPoint が起動していたため取り込めませんでした。PowerPoint を閉じてから、もう一度更新してください。"
${postponedReasonInUse}   = "PowerPoint を使っている方がいたため取り込めませんでした。PowerPoint を保存して閉じてから、もう一度更新してください。"

# 取り込むファイルが最初に要る Office のアプリ（docs/design/indexing/parallel.md）。Office を使わずに読めるファイルは空文字を返す
function getIngestApp {
    # Excel はセルの表示値を読むため Excel。ただし C# の部品でブックを読めるとき（nativeXlsx。司令が getNativeCore で決めた結果）は、
    # 新形式のブック（.xlsx・.xlsm。testNativeXlsxExtension）を Office を使わずに読む。
    # Word・PowerPoint は、旧形式（.doc / .ppt）だけ Office が要り、新形式は Office を使わずに直接読む
    # （中身が旧形式・パスワード付き、C# で読めないブックと分かったら、読み取りが Office が要ると返し、getRerouteApp のアプリに回し直す）。
    # テキストの拡張子（.txt 等）と PDF（.pdf）は、どの分岐にも当たらないため Office を使わずに読む
    param (
        [string]$relPath,
        [bool]$nativeXlsx = $false
    )

    # 種類は getOfficeFileKind（取り込みの対象の拡張子の表）で決め、旧形式かどうかだけをここで見る
    $kind = getOfficeFileKind $relPath
    if ($kind -eq "Excel") { return $(if ($nativeXlsx -and (testNativeXlsxExtension $relPath)) { "" } else { "Excel" }) }
    $extension = [System.IO.Path]::GetExtension($relPath).ToLowerInvariant()
    if ($kind -eq "Word" -and $extension -eq ".doc") { return "Word" }
    if ($kind -eq "PowerPoint" -and $extension -eq ".ppt") { return "PowerPoint" }
    return ""
}

function getRerouteApp {
    # Office を使わずに読めず、Office が要ると返したファイルの、回し直し先の Office のアプリ
    param (
        [string]$relPath
    )

    $kind = getOfficeFileKind $relPath
    if ($kind -eq "PowerPoint" -or $kind -eq "Excel") {
        return $kind
    }
    return "Word"
}

function testNativeXlsxExtension {
    # C# の部品のブックの読み手（readNativeXlsx）で読む拡張子（新形式の .xlsx・.xlsm）か。ほかの Excel の種類（.xls など）は今までどおり Excel で読む
    param (
        [string]$relPath
    )

    # 名前に使えない文字があっても例外にしない（getOfficeFileKind と同じく、拡張子を文字列で見る）
    return ($relPath -match '(?i)\.xls[xm]$')
}

# C# の部品が読んだブックのうち、印があれば Excel に回す印の名前（getXlsxNativeRoute）。空なら、C# の読み手が読んだ（Done）ブックは印があっても C# の字で取り込む。
# 印: volatile（揮発性の関数のセルがある）・foreign-calc（Excel 以外の道具が作ったブック）・conditional-number-format（表示形式を変える条件付き書式がある）。
# Excel に回す範囲を広げる（C# で読むブックを狭める）ときはここに足し、狭めるときは C# の読み手の見分け（scripts\native\XlsxReader.cs）と試験ブックを直す
${xlsxExcelMarks} = @()

function getXlsxNativeRoute {
    # C# の部品のブックの読み手の結果（readNativeXlsx の戻り値）から、そのブックを C# の字で取り込むか、Excel に回すかを決める。
    # C# で取り込むなら空文字、Excel に回すなら理由の名前（C# が読まなかった理由の種類（":" より前。例 not-zip・size・unsupported-format）か、
    # 回すと決めた印の名前（excelMarks。既定は xlsxExcelMarks））を返す
    param (
        [hashtable]$read,
        [string[]]$excelMarks = ${xlsxExcelMarks}
    )

    if (!$read.Done) {
        $kind = ([string]$read.Reason -split ":")[0].Trim()
        return $(if ($kind) { $kind } else { "unknown" })
    }
    $marks = [ordered]@{
        "volatile" = ([int]$read.VolatileCells -gt 0)
        "foreign-calc" = [bool]$read.ForeignCalc
        "conditional-number-format" = [bool]$read.ConditionalNumberFormat
    }
    # 印の名前は決まった語（大文字小文字も決まっている）
    foreach ($mark in $marks.Keys) {
        if ($marks[$mark] -and @($excelMarks) -ccontains $mark) {
            return $mark
        }
    }
    return ""
}

# 利用者が変えたかを見る地域の設定の形（getXlsxNativeCultureName）。長い日付・時刻の形（LongDatePattern・LongTimePattern）は、
# C# の部品の読み手が受け取ってシステムの長い日付・時刻（[$-F800]・[$-F400]）に使うので入れない
${xlsxCultureDateParts} = @("ShortDatePattern", "ShortTimePattern", "DateSeparator", "TimeSeparator", "AMDesignator", "PMDesignator")
${xlsxCultureNumberParts} = @("CurrencySymbol", "CurrencyDecimalSeparator", "CurrencyGroupSeparator", "CurrencyGroupSizes", "CurrencyNegativePattern",
    "CurrencyPositivePattern", "NumberDecimalSeparator", "NumberGroupSeparator", "NumberGroupSizes", "NumberNegativePattern", "NegativeSign",
    "PercentSymbol", "DigitSubstitution")

function getXlsxNativeCultureName {
    # C# の部品のブックの読み手（readNativeXlsx -display）に渡す地域の設定の名前を、PC の地域の設定（culture。取り込みは今のカルチャ）から決める。
    # C# の画面の表示の字の型は、日本語（ja-JP）の既定の形だけを持つ。ja-JP でも、利用者が Windows で日付・時刻・数・通貨の形（短い日付・区切り・
    # 午前と午後・暦・通貨記号・負の数の形など）を変えていれば、Excel の道の字がその形になりうるので、"ja-JP:custom" を返して C# に読ませない
    # （C# は ja-JP でない名前を、理由 locale: <名前> で Excel に回す）。変えたかは、利用者の上書きの無い ja-JP の形と比べて見分ける
    param (
        [System.Globalization.CultureInfo]$culture
    )

    if ($culture.Name -cne "ja-JP") {
        return $culture.Name
    }
    $default = [System.Globalization.CultureInfo]::new("ja-JP", $false)
    if ($culture.DateTimeFormat.Calendar.GetType() -ne $default.DateTimeFormat.Calendar.GetType()) {
        return "ja-JP:custom"
    }
    $pairs = @(${xlsxCultureDateParts} | ForEach-Object { , @($culture.DateTimeFormat.$_, $default.DateTimeFormat.$_) }) +
        @(${xlsxCultureNumberParts} | ForEach-Object { , @($culture.NumberFormat.$_, $default.NumberFormat.$_) })
    foreach ($pair in $pairs) {
        # 桁の区切りの数（int の並び）も、字にして比べる
        if ((@($pair[0]) -join ",") -cne (@($pair[1]) -join ",")) {
            return "ja-JP:custom"
        }
    }
    return "ja-JP"
}

function selectIngestWorker {
    # 取り込みのワーカーのうち、ファイル 1 つを渡す先を決める（取り込みのワーカーは 1 種類。IngestDispatcher が呼ぶ）。
    # Office の COM は作ったスレッドからしか呼べないため、Office のアプリは「初めてそのアプリのファイルを受けたワーカー」が持ち（Owns）、
    # そのアプリのファイルはそのワーカーにだけ渡す。Office のプロセスはアプリごとに最大 1 つのままにする。
    #   Office が要るファイル … 持ち主へ。いなければ、Office を持たないワーカーのうち空いているものを新しい持ち主にする。
    #                         Office を持たないワーカーが 1 つも無いときだけ、空いているワーカーが 2 つ目のアプリを持つ
    #   Office が要らないファイル … Office を持たないワーカーのうち空いているものを先に。無ければ、空いているワーカーへ
    # workers: ワーカーごとの @{ Busy（渡してある数）; Owns（持っているアプリの名前の並び）; Abandoned（諦めた）} の並び。
    #   まだ始めていないワーカーは Busy 0・Owns 空で並べる。app: ファイルが要る Office のアプリ（要らなければ空）。
    #   capacity: 1 ワーカーに同時に渡しておく数
    # 戻り値 @{ Kind; Index }。Kind: Worker（Index のワーカーに渡す）／Wait（空きが無い。今は渡さない）／
    #   Abandoned（渡し先が全部、制限時間を過ぎても利用者が使っている PowerPoint を止めずに諦めたワーカー。後回しにする）
    param (
        $workers,
        [string]$app,
        [int]$capacity
    )

    # 司令は空きを待つ間、1 件ごとにこれを何度も呼ぶので、パイプラインやスクリプトブロックを使わずに 1 回の走査で決める。
    # いちばん空いているもの（渡してある数が capacity 未満で最も少ないもの。同じなら番号の小さいもの）を、
    # 持ち主でない生きたワーカー（bareFree）と、生きたワーカー全体（aliveFree）の 2 つで同時に探す
    $alive = $false
    $hasBare = $false
    $bareFree = -1
    $aliveFree = -1
    $owner = -1
    for ($i = 0; $i -lt $workers.Count; $i++) {
        $worker = $workers[$i]
        $owns = @($worker.Owns)
        if ($app -and $owner -lt 0 -and $owns -contains $app) {
            $owner = $i
        }
        if ($worker.Abandoned) {
            continue
        }
        $alive = $true
        $busy = [int]$worker.Busy
        $isBare = $owns.Count -eq 0
        if ($isBare) {
            $hasBare = $true
        }
        if ($busy -ge $capacity) {
            continue
        }
        if ($isBare -and ($bareFree -lt 0 -or $busy -lt [int]$workers[$bareFree].Busy)) {
            $bareFree = $i
        }
        if ($aliveFree -lt 0 -or $busy -lt [int]$workers[$aliveFree].Busy) {
            $aliveFree = $i
        }
    }
    if (!$alive) {
        return @{ Kind = "Abandoned"; Index = -1 }
    }
    if ($owner -ge 0) {
        # そのアプリの持ち主（番号のいちばん小さいもの）にだけ渡す
        if ($workers[$owner].Abandoned) {
            return @{ Kind = "Abandoned"; Index = $owner }
        }
        if ([int]$workers[$owner].Busy -lt $capacity) {
            return @{ Kind = "Worker"; Index = $owner }
        }
        return @{ Kind = "Wait"; Index = -1 }
    }
    if ($app) {
        # 持ち主がいない: 持ち主でないワーカーがあればその中から、無ければ生きたワーカー全体から
        $index = if ($hasBare) { $bareFree } else { $aliveFree }
    } else {
        $index = if ($bareFree -ge 0) { $bareFree } else { $aliveFree }
    }
    if ($index -lt 0) {
        return @{ Kind = "Wait"; Index = -1 }
    }
    return @{ Kind = "Worker"; Index = $index }
}

function splitCloudItems {
    # クラウドにだけあるファイルの一覧を、取り込むものと、ダウンロードせずに残すものに分ける。
    #   取り込む: 「ダウンロードして取り込む」が選ばれていて、取り込み対象のもの（Failed が $false）。
    #            前回失敗したもの（Failed が $true）は、「前回失敗したものも取り込み直す」も選ばれているときだけ
    #   items の各要素は createTargetList が返す Cloud の要素（Failed: 前回失敗したファイルか）
    param (
        $items,
        [bool]$retryFailed,
        [bool]$includeCloud
    )

    $included = New-Object System.Collections.Generic.List[object]
    $skipped = New-Object System.Collections.Generic.List[object]
    # List[object] を @() に渡すと PowerShell 5.1 で落ちることがあるため、そのまま回す
    foreach ($item in $items) {
        if ($includeCloud -and ((-not $item.Failed) -or $retryFailed)) {
            $included.Add($item)
        }
        else {
            $skipped.Add($item)
        }
    }
    return @{ Included = $included; Skipped = $skipped }
}

function getCloudSkippedCounts {
    # クラウドにだけあるために残したファイル（items。RelPath を持つ）を、インデックス名（相対パスの最初の区切りまで）ごとに数え、
    # 名前 → 件数 の表（出てきた順）で返す
    param (
        [object[]]$items
    )

    # 序数の比べの表で数える（Group-Object はカルチャの比べで、ソフトハイフンだけ違う名前をまとめたり、同じ名前を別のまとまりにしたりする）
    # 名前は最初に出た書き方のまま持つ（順序付きの表に入れ直すと、後の書き方に変わるため、数え終えてから順に入れる）
    $counts = newNameTable
    $order = New-Object System.Collections.Generic.List[string]
    foreach ($item in @($items | Where-Object { $_ })) {
        $name = ([string]$item.RelPath).Split("\")[0]
        if (-not $counts.ContainsKey($name)) { $order.Add($name) }
        $counts[$name] = 1 + [int]$counts[$name]
    }
    $result = newOrderedNameTable
    foreach ($name in $order) { $result[$name] = $counts[$name] }
    return $result
}

function getIndexSelectableExtensions {
    # 取り込み対象として選べる拡張子の全部（小文字。Office 10 個・PDF・テキスト 75 個の 86 個。固定の一覧で、増やせない）。
    # 並びは Office・PDF・テキストの順
    return @(@(${officeExtensions}) + @(${pdfExtensions}) + @(${textExtensions}))
}

function getIndexTargetExtensions {
    # インデックスごとの取り込み対象の拡張子の一覧（Office・PDF・テキストの全部）。選べる 86 個（getIndexSelectableExtensions）から、
    # excluded（取り込まないと選んだ拡張子）を除く。大文字・小文字を区別せず、86 個に無いものは無視する（固定の一覧の外は増えない）
    param (
        [object[]]$excluded = @()
    )

    $skip = @(@($excluded) | ForEach-Object { ([string]$_).ToLowerInvariant() })
    return @(getIndexSelectableExtensions | Where-Object { $skip -notcontains $_ })
}

function getTargetExtensionCounts {
    # ファイル名（またはパス）の一覧から、選べる拡張子（Office・PDF・テキストの 86 個）ごとの件数を返す: 拡張子（小文字）→ 件数。
    # 86 個に無い拡張子は数えない
    param (
        [string[]]$names = @()
    )

    $selectable = @(getIndexSelectableExtensions)
    $counts = @{}
    foreach ($name in @($names)) {
        $extension = [System.IO.Path]::GetExtension([string]$name).ToLowerInvariant()
        if ($selectable -contains $extension) {
            $counts[$extension] = 1 + [int]$counts[$extension]
        }
    }
    return $counts
}

# ----------------------------------------------------------------------------
# 取り込みのジャーナル（store\journal\ingest.tsv。司令だけが 1 行ずつ追記する。読み書きは ingest_journal.ps1）の行の形と読み方
# ----------------------------------------------------------------------------
# 記録の種類（1 行 = 1 記録。タブ区切り。取り込みの結果は取り込み一覧にだけ置き、ここには置かない）:
#   版<TAB>版番号            先頭の 1 行。違えば読まない
#   回<TAB>日時<TAB>行数     インデックス作成の 1 回の始め。行数は、その回の始めに書き直した後の取り込み一覧のデータ行の数
#                            （これより後ろに追記された行を「この回の行」とする。日時では決めない）
#   書                       取り込み一覧を書き直す前の印（書き直しの途中で止まると行数がずれるため、印があれば行数で「この回の行」を決めない。後ろに終があれば済んでいる）
#   未<TAB>フォルダ          回の直後に、前の回から持ち越した「まだ書き出していないフォルダ」（始めの書き出しに失敗・中止で飛ばしたとき）
#   始<TAB>相対パス<TAB>回数  取り込みのワーカーに渡した（回数は続けて終わらなかった回数。この渡しを含む）
#   持<TAB>相対パス<TAB>回数  止まった仕事の回数の持ち越し（この回にまだ渡していない）
#   出<TAB>フォルダ          そのフォルダ（インデックスのフォルダからの相対）を本文インデックスに書き出した
#   終                       取り込み一覧を書き直し終えた（書き出せなかったフォルダがあっても書く。そのフォルダは始・未の出が無いことで残る）
# 知らない種類・余った列は読み飛ばす。

function convertToIngestJournalLine {
    # ジャーナルの 1 記録（種類と列）を 1 行の文字列にする。列のタブ・改行は 1 行を保つためスペースにする
    param (
        [string]$kind,
        [object[]]$fields = @()
    )

    $parts = New-Object System.Collections.Generic.List[string]
    $parts.Add($kind)
    foreach ($field in $fields) {
        $parts.Add((([string]$field) -replace "[\t\r\n]+", " "))
    }
    return [string]::Join("`t", $parts.ToArray())
}

function newIngestJournalHead {
    # 新しい回のジャーナルの頭の行を作る（版・回・持ち越した仕事の「持」・書き出せていないフォルダの「未」の順）。
    # $carried は 相対パス → 回数 のハッシュ、$unpublished はインデックスからの相対のフォルダ（無ければ空）
    param (
        [int]$version,
        [string]$stamp,
        [int]$rowCount,
        $carried,
        $unpublished
    )

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add((convertToIngestJournalLine "版" @($version)))
    $lines.Add((convertToIngestJournalLine "回" @($stamp, $rowCount)))
    if ($null -ne $carried) {
        foreach ($name in $carried.Keys) {
            $lines.Add((convertToIngestJournalLine "持" @($name, $carried[$name])))
        }
    }
    foreach ($rel in @($unpublished)) {
        if ($null -ne $rel -and [string]$rel -ne "") {
            $lines.Add((convertToIngestJournalLine "未" @($rel)))
        }
    }
    return $lines.ToArray()
}

function convertFromIngestJournal {
    # 前回のジャーナルの行と、そのときの取り込み一覧の相対パス（ファイルの順。同じ相対パスの追記も数える）から、
    # 始めの復旧の内容を決める。戻り値: @{ Valid; Finished; Aligned; Folders; Resume; Started（読んだ始の相対パス。初めて出た順） }
    #   Valid   : 版が合い、回の記録がある（無い・違うなら、読まない＝何も復旧しない）
    #   Finished: 回の後に「終」がある（取り込み一覧の書き直しまで済んだ。Resume は空。Folders は、終があっても出の無いものを返す）
    #   Aligned : 取り込み一覧の行数で「この回の行」を決められた（書の印が無く、行数が合う）
    #   Folders : 先に書き出すフォルダ（始・未にあって、その後の出が無い。記録の順）
    #   Resume  : 取り込み中に止まった仕事と、持ち越した仕事の @{ RelPath; Count } の並び（回数を上げずに返す。上限は呼び出し側が見る）。
    #             始の相対パスは、同じ回に何度も出たら最後の行。この回の行（取り込み一覧の、回の行数より後ろ）に相対パスがあれば済んでいる。
    #             持だけで始が無いものは回数のまま。書の印があるときは、行を見ずに始の仕事を全部返す
    param (
        [string[]]$lines,
        [string[]]$statusRelPaths,
        [int]$version
    )

    $result = @{ Valid = $false; Finished = $false; Aligned = $true; Folders = [string[]]@(); Resume = @(); Started = [string[]]@() }
    $records = New-Object System.Collections.Generic.List[string[]]
    foreach ($line in @($lines)) {
        if ($null -ne $line -and $line.Trim() -ne "") {
            $records.Add($line.Split("`t"))
        }
    }
    if ($records.Count -eq 0 -or $records[0][0] -cne "版" -or $records[0].Count -lt 2 -or $records[0][1] -ne [string]$version) {
        return $result
    }
    $round = -1
    for ($i = 0; $i -lt $records.Count; $i++) {
        if ($records[$i][0] -ceq "回") {
            $round = $i
        }
    }
    if ($round -lt 0) {
        return $result
    }
    $result.Valid = $true

    $rowCount = 0
    if ($records[$round].Count -lt 3 -or -not [int]::TryParse($records[$round][2], [ref]$rowCount) -or $rowCount -lt 0) {
        $result.Aligned = $false
    }
    $started = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    $held = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::OrdinalIgnoreCase)
    $unpublished = New-Object System.Collections.Specialized.OrderedDictionary ([System.StringComparer]::OrdinalIgnoreCase)
    $checkedNames = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::Ordinal)
    for ($i = $round + 1; $i -lt $records.Count; $i++) {
        $fields = $records[$i]
        $count = 0
        switch -CaseSensitive ($fields[0]) {
            "始" {
                if ($fields.Count -ge 3 -and [int]::TryParse($fields[2], [ref]$count) -and $count -ge 1 -and !(testIndexRelPath $fields[1] $false $checkedNames)) {
                    $started[$fields[1]] = $count
                    $startedFolder = [System.IO.Path]::GetDirectoryName($fields[1])
                    if (!$unpublished.Contains($startedFolder)) {
                        $unpublished.Add($startedFolder, $true)
                    }
                }
            }
            "未" {
                if ($fields.Count -ge 2 -and $fields[1] -ne "" -and !$unpublished.Contains($fields[1])) {
                    $unpublished.Add($fields[1], $true)
                }
            }
            "持" {
                if ($fields.Count -ge 3 -and [int]::TryParse($fields[2], [ref]$count) -and $count -ge 1 -and !(testIndexRelPath $fields[1] $false $checkedNames)) {
                    $held[$fields[1]] = $count
                }
            }
            "出" {
                if ($fields.Count -ge 2 -and $fields[1] -ne "") {
                    $unpublished.Remove($fields[1])
                }
            }
            "書" { $result.Aligned = $false }
            "終" { $result.Finished = $true }
        }
    }

    $result.Folders = [string[]]@($unpublished.Keys); $result.Started = [string[]]@($started.Keys)
    if ($result.Finished) {
        return $result
    }

    $paths = @($statusRelPaths)
    if ($result.Aligned -and $rowCount -gt $paths.Count) {
        $result.Aligned = $false
    }
    $roundRows = $null
    if ($result.Aligned) {
        $roundRows = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        for ($i = $rowCount; $i -lt $paths.Count; $i++) {
            [void]$roundRows.Add($paths[$i])
        }
    }
    $resume = New-Object System.Collections.Generic.List[hashtable]
    foreach ($relPath in $started.Keys) {
        if ($null -eq $roundRows -or !$roundRows.Contains($relPath)) {
            $resume.Add(@{ RelPath = $relPath; Count = $started[$relPath] })
        }
    }
    foreach ($relPath in $held.Keys) {
        if (!$started.ContainsKey($relPath)) {
            $resume.Add(@{ RelPath = $relPath; Count = $held[$relPath] })
        }
    }
    $result.Resume = $resume.ToArray()
    return $result
}

function getIngestJournalUnmerged {
    # 始めの復旧の内容（recovery。convertFromIngestJournal の戻り値）から、前の回に取り込みを始め、そのフォルダを本文インデックスに書き出していない
    # （出が無い）元のファイルの相対パスを、始の順に返す。本文が消えたかもしれない候補で、呼ぶ側（requeueUnmergedIngested）が、取り込み一覧の行・
    # 置き場の TSV・本文インデックスを見て、取り込みを終えたのに本文がどこにも無いものだけを取り込み直しにする。
    # 行の対応（Aligned）・終（Finished）は見ない（どちらでも、本文が消えていれば取り込み直しが要る）。読まない（Valid が偽）ときは空
    param (
        $recovery
    )

    $unmerged = New-Object System.Collections.Generic.List[string]
    if (!$recovery.Valid) {
        return , $unmerged.ToArray()
    }
    $folders = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($folder in @($recovery.Folders)) { [void]$folders.Add([string]$folder) }
    foreach ($rel in @($recovery.Started)) {
        if ($folders.Contains([string][System.IO.Path]::GetDirectoryName($rel))) {
            $unmerged.Add($rel)
        }
    }
    return , $unmerged.ToArray()
}

function convertToPendingRemoveLines {
    # 本文インデックスから外し終えていない、無くなった元のファイルの記録（pending_remove.tsv）の行を組み立てる。
    # 1 行 = "<置き場からのフォルダの相対パス><TAB><元のファイル名>"。entries は @{ Folder; Name } の並び（空のものは書かない）
    param (
        [object[]]$entries
    )

    # 重なりは大文字と小文字だけを区別しない序数の比べでまとめ、序数の順に並べる
    # （Sort-Object -Unique はカルチャの比べで、ソフトハイフンなどだけが違う行を 1 行にまとめてしまう）
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $lines = New-Object 'System.Collections.Generic.List[string]'
    foreach ($entry in @($entries | Where-Object { $_ })) {
        $folder = [string]$entry.Folder
        $name = [string]$entry.Name
        if ($folder.Length -eq 0 -or $name.Length -eq 0 -or $folder.Contains("`t") -or $name.Contains("`t")) {
            continue
        }
        if ($seen.Add("${folder}`t${name}")) {
            $lines.Add("${folder}`t${name}")
        }
    }
    $lines.Sort([System.StringComparer]::OrdinalIgnoreCase)
    return [string[]]$lines.ToArray()
}

function convertFromPendingRemoveLines {
    # 記録の行を @{ Folder; Name } の配列にする（convertToPendingRemoveLines の逆。壊れた行・空の行は飛ばす）
    param (
        [string[]]$lines
    )

    $result = New-Object System.Collections.Generic.List[hashtable]
    foreach ($line in @($lines)) {
        $fields = ([string]$line).Split("`t")
        if ($fields.Count -ne 2 -or $fields[0].Trim() -eq "" -or $fields[1].Trim() -eq "") {
            continue
        }
        $result.Add(@{ Folder = $fields[0]; Name = $fields[1] })
    }
    return $result.ToArray()
}

function getFullyIngestedIndexNames {
    # その回で取り込みを回したフォルダ（ranPaths）から、「その名前の有効なフォルダをすべて回した」インデックス名の配列を返す。
    # 取り込んだときの設定（取り込まない拡張子）は名前単位なので、同じ名前のフォルダの 1 つだけを回した回では、名前の記録を更新しない
    # （残ったフォルダに、外した拡張子のファイルが残ったまま［要更新］が消えないように）。
    # folders: @{ Name; Path; Enabled } の並び（クロール対象フォルダ）。有効なフォルダが 1 つも無い名前は返さない
    param (
        [string[]]$ranPaths,
        [object[]]$folders
    )

    # パス・名前は序数の比べの表で引く（@{} はソフトハイフンだけ違うものを同じとみなす）
    $ran = newNameTable
    foreach ($path in @($ranPaths)) { $ran[[string]$path] = $true }
    $enabledByName = newNameTable
    foreach ($folder in @($folders | Where-Object { $_ -and $_.Enabled -ne $false -and $_.Name })) {
        $name = [string]$folder.Name
        if (-not $enabledByName.ContainsKey($name)) { $enabledByName[$name] = New-Object System.Collections.Generic.List[string] }
        $enabledByName[$name].Add([string]$folder.Path)
    }
    $result = New-Object System.Collections.Generic.List[string]
    foreach ($name in (getSortedNames @($enabledByName.Keys))) {
        if (@($enabledByName[$name] | Where-Object { -not $ran.ContainsKey($_) }).Count -eq 0) {
            $result.Add($name)
        }
    }
    return $result.ToArray()
}
