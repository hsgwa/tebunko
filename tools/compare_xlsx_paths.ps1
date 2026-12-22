# .xlsx・.xlsm を 2 つの道で読み、字が同じかを件数だけで数える（影の運転）。メンテナが手元のブックで回す。
#
#   .\tools\compare_xlsx_paths.ps1 -Path <フォルダかブック> -Out <記録の TSV> [-Restart] [-MaxBooks <冊数>]
#
# 2 つの道:
#   今の道 … 今の取り込み（extractWorkbook。Excel のテキスト保存（Local を付ける）→ formatTsv）。Excel は自分で 1 本起動し、終わりにそれだけを止める
#            （office_app.ps1 の getApp・stopAllApps。1 冊の制限時間は取り込みと同じ見張りで止める）
#   C# の道 … C# の部品のブックの読み手（readNativeXlsx。取り込みと同じ画面の表示の字の型）。C# が読まずに Excel に回すと決めたブックは、今の道で読まずに理由だけを数える
# 両方で読めたブックは、シートごと・セルごとに字を比べる。ブックは作業フォルダ（%TEMP% の下）にコピーしてから読み、元のファイルには触らない。
#
# 記録（-Out）に書くのは件数だけ（項目・ブック・セル・ミリ秒の 4 列の TSV）。セルの値・ファイル名・フォルダ名・パス・シート名・
# 書式コードの中身・セルの位置は書かない（ハッシュも書かない）。画面に出す途中の経過も件数だけ。
# 記録は 1 冊ごとに書き直すので、途中で止めても（Ctrl+C・PC の再起動）、同じ -Path・-Out でもう一度流せば続きから回る。
# 続きは「ブックのフルパスの並び（序数の順）の何冊目まで済んだか」で決める。対象のブックの数が前と違えば止まる（-Restart で始め直す）。
#
# 項目の読み方（ブック = その項目に当たったブックの数、セル = セルの数、ミリ秒 = 時間の合計）:
#   全体:ブック・全体:C# で読んだブック・全体:Excel に回すブック・全体:比べたブック
#   全体:比べたセル・全体:一致したセル・全体:不一致のセル（例外を除く）
#   Excel に回す:<理由> … C# が読まずに Excel に回すと決めた理由（XlsxReader.cs の Reason。例外の文言は型の名前だけにする）。
#     取り込みと同じ上限（getXlsxNativeReadLimits）と決め方（getXlsxNativeRoute）で決める。回す印に当たったブックは Excel に回す:印:<印の名前>
#     （C# の道は C# で読む・Excel に回すの数え方が取り込みと同じになる）
#   不一致:型:<数値・文字・真偽・エラー・値の無いセル>・不一致:数式のセル・不一致:組み込み:<番号>・不一致:ユーザー定義:<部品の種類>
#     … 字が違ったセルの型と書式（書式の種類の分け方は tools\xlsx_format_parts.ps1 の getFormatParts）
#   不一致:シートの有無 … 片方の道にしか無いシート（セル = シートの数）
#   例外:<名前> … 同じにできないと決めている違い（揮発性の関数・Excel 以外の道具が作ったブックの数式）。不一致に入れない
#   印:<名前> … C# の道が返した印（揮発性の関数のセルの数・Excel 以外の道具のブック・条件付き書式の表示形式・図形などの読み手が要る）
#   今の道:読めない:<型>・C# の道:例外:<型> … その道で読めなかったブック（比べない）。比べられない:<型> … 比べる途中で読めなかったブック
#   時間:<道>:<区切り> … 1 冊の時間の分布（ミリ秒 = その区切りの時間の合計）
#   進み:対象のブック・進み:済みのブック … 続きから回すための数
param (
    [string[]]$Path,
    [string]$Out,
    [switch]$Restart,
    [int]$MaxBooks = 0
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
# 今の道（extractWorkbook）・C# の道（readNativeXlsx）・Excel の起動と終了（office_app.ps1）は、インデックス作成の読み込み口が読み込む
. ([WildcardPattern]::Escape("$PSScriptRoot\..\scripts\tebunko\indexer\indexer_lib.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\xlsx_format_parts.ps1".Replace('`', '``')))

# 1 冊の時間の分布の区切り（ミリ秒。これ以下の最初の区切りに数える）
$script:shadowTimeLimits = @(50, 100, 200, 500, 1000, 2000, 5000, 10000, 30000)
# C# が Excel に回す理由のうち、そのまま記録に書くもの（XlsxReader.cs の Reason の一覧）
$script:shadowFixedReasons = @("not-zip", "strict", "size: part", "size: total", "size: text", "xml depth", "show-formulas", "no-cached-value", "rich-value", "date-cell", "hidden-active-sheet")
# 「<種類>: <部品>」の形の理由。部品はブックの作りから決まる英数字の短い語（locale は PC の地域の設定の名前）だけを書く（そうでなければ「(その他)」）
$script:shadowTokenReasons = @("malformed", "sheet-type", "cell-type", "unsupported-format", "locale")

function getShadowRerouteItem {
    # C# が返した Excel に回す理由を、記録の項目にする。決まった語と、英数字の短い語だけを残す（例外の文言はブックの中身を含みうるので、型の名前だけ）
    param ([string]$reason)

    if ($script:shadowFixedReasons -contains $reason) { return "Excel に回す:$reason" }
    $colon = $reason.IndexOf(": ")
    if ($colon -gt 0) {
        $kind = $reason.Substring(0, $colon)
        $detail = $reason.Substring($colon + 2)
        if ($script:shadowTokenReasons -contains $kind) {
            if ($detail -cmatch '^[A-Za-z0-9:_.-]{1,24}$') { return "Excel に回す:${kind}: $detail" }
            return "Excel に回す:${kind}: (その他)"
        }
        if ($kind -cmatch '^[A-Za-z]{1,60}Exception$') { return "Excel に回す:$kind" }
    }
    return "Excel に回す:(その他)"
}

function getShadowTimeItem {
    # 1 冊の時間（ミリ秒）を、分布の区切りの項目にする
    param ([string]$route, [double]$ms)

    foreach ($limit in $script:shadowTimeLimits) {
        if ($ms -le $limit) { return ("時間:{0}:{1:D5} ms まで" -f $route, $limit) }
    }
    return ("時間:{0}:{1:D5} ms を超える" -f $route, $script:shadowTimeLimits[-1])
}

function addShadowCount {
    # 1 冊の数（項目 → @{ Cells; Ms }）に足す
    param ([hashtable]$counts, [string]$item, [long]$cells = 0, [long]$ms = 0)

    if (-not $counts.ContainsKey($item)) { $counts[$item] = @{ Cells = [long]0; Ms = [long]0 } }
    $counts[$item].Cells += $cells
    $counts[$item].Ms += $ms
}

function mergeShadowCounts {
    # 1 冊の数を、全体の数（項目 → @{ Books; Cells; Ms }）に足す。1 冊に出た項目は、ブックを 1 つ数える
    param ([hashtable]$total, [hashtable]$book)

    foreach ($item in $book.Keys) {
        if (-not $total.ContainsKey($item)) { $total[$item] = @{ Books = [long]0; Cells = [long]0; Ms = [long]0 } }
        $total[$item].Books += 1
        $total[$item].Cells += $book[$item].Cells
        $total[$item].Ms += $book[$item].Ms
    }
}

function writeShadowRecord {
    # 記録の TSV を書く（BOM 付き UTF-8。一時ファイルに書いてから置き換えるので、途中で止めても前の記録が残る）
    param ([string]$path, [hashtable]$total, [long]$target, [long]$done)

    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("項目`tブック`tセル`tミリ秒")
    foreach ($item in @($total.Keys | Sort-Object)) {
        $lines.Add("$item`t$($total[$item].Books)`t$($total[$item].Cells)`t$($total[$item].Ms)")
    }
    $lines.Add("進み:対象のブック`t$target`t0`t0")
    $lines.Add("進み:済みのブック`t$done`t0`t0")
    $temp = "$path.tmp"
    [System.IO.File]::WriteAllLines($temp, [string[]]$lines, (New-Object System.Text.UTF8Encoding($true)))
    if (Test-Path -LiteralPath $path) {
        [System.IO.File]::Replace($temp, $path, [NullString]::Value)
    } else {
        [System.IO.File]::Move($temp, $path)
    }
}

function readShadowRecord {
    # 記録の TSV を読み、@{ Total（項目 → @{ Books; Cells; Ms }）; Target; Done } を返す
    param ([string]$path)

    $total = @{}
    $target = -1
    $done = -1
    $lines = [System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8)
    if ($lines.Count -lt 1 -or $lines[0] -cne "項目`tブック`tセル`tミリ秒") { throw "影の運転の記録ではありません: $path" }
    foreach ($line in @($lines | Select-Object -Skip 1)) {
        $fields = $line -split "`t"
        if ($fields.Count -ne 4) { throw "影の運転の記録の行が読めません: $path" }
        switch ($fields[0]) {
            "進み:対象のブック" { $target = [long]$fields[1] }
            "進み:済みのブック" { $done = [long]$fields[1] }
            default { $total[$fields[0]] = @{ Books = [long]$fields[1]; Cells = [long]$fields[2]; Ms = [long]$fields[3] } }
        }
    }
    if ($target -lt 0 -or $done -lt 0) { throw "影の運転の記録に進みがありません: $path" }
    return @{ Total = $total; Target = $target; Done = $done }
}

function compareSheetTexts {
    # 同じシートの 2 つの TSV の中身（formatTsv の後の字）をセルごとに比べる。@{ Cells（どちらかに字のあるセルの数）; Mismatches（"行,列" の並び） }
    param ([string]$expected, [string]$actual)

    $expectedRows = @($expected -split "`r`n")
    $actualRows = @($actual -split "`r`n")
    $cells = 0
    $mismatches = New-Object System.Collections.Generic.List[string]
    for ($row = 0; $row -lt [Math]::Max($expectedRows.Count, $actualRows.Count); $row++) {
        $e = if ($row -lt $expectedRows.Count -and $expectedRows[$row] -ne "") { @(splitTsvCells $expectedRows[$row]) } else { @() }
        $a = if ($row -lt $actualRows.Count -and $actualRows[$row] -ne "") { @(splitTsvCells $actualRows[$row]) } else { @() }
        for ($col = 0; $col -lt [Math]::Max($e.Count, $a.Count); $col++) {
            $ev = if ($col -lt $e.Count) { [string]$e[$col] } else { "" }
            $av = if ($col -lt $a.Count) { [string]$a[$col] } else { "" }
            if ($ev -eq "" -and $av -eq "") { continue }
            $cells++
            if ($ev -cne $av) { $mismatches.Add("$($row + 1),$($col + 1)") }
        }
    }
    return @{ Cells = $cells; Mismatches = $mismatches.ToArray() }
}

function getShadowSheetPart {
    # ブックの中で、名前が sheetName のシートの部品のパス（ZIP の中の名前）を返す。無ければ $null
    param ($zip, [string]$sheetName)

    $workbook = readEntryXml $zip "xl/workbook.xml"
    $rels = readEntryXml $zip "xl/_rels/workbook.xml.rels"
    if ($null -eq $workbook -or $null -eq $rels) { return $null }
    $relationNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    foreach ($sheet in @($workbook.GetElementsByTagName("sheet", $workbook.DocumentElement.NamespaceURI))) {
        if ($sheet.GetAttribute("name") -cne $sheetName) { continue }
        $id = $sheet.GetAttribute("id", $relationNs)
        foreach ($rel in @($rels.DocumentElement.ChildNodes)) {
            if ($rel.LocalName -ne "Relationship" -or $rel.GetAttribute("Id") -cne $id) { continue }
            $target = $rel.GetAttribute("Target")
            if ($target.StartsWith("/")) { return $target.TrimStart("/") }
            return "xl/" + $target
        }
    }
    return $null
}

function getShadowFormatItems {
    # ブックの書式の表から、cellXfs の番号 → 記録の項目の並び（組み込み:<番号> か ユーザー定義:<部品の種類>）を返す
    param ($zip)

    $items = New-Object System.Collections.Generic.List[object]
    $styles = readEntryXml $zip "xl/styles.xml"
    if ($null -eq $styles) { return , $items.ToArray() }
    $ns = New-Object System.Xml.XmlNamespaceManager($styles.NameTable)
    $ns.AddNamespace("x", $styles.DocumentElement.NamespaceURI)
    $codes = @{}
    foreach ($format in @($styles.SelectNodes("/x:styleSheet/x:numFmts/x:numFmt", $ns))) {
        $codes[$format.GetAttribute("numFmtId")] = $format.GetAttribute("formatCode")
    }
    foreach ($xf in @($styles.SelectNodes("/x:styleSheet/x:cellXfs/x:xf", $ns))) {
        $id = $xf.GetAttribute("numFmtId")
        if ($id -eq "") { $id = "0" }
        if ($codes.ContainsKey($id)) {
            # getFormatParts は並びを 1 つの値で返すので、パイプに流さずに受け取る
            $parts = getFormatParts $codes[$id]
            $items.Add(@("不一致:ユーザー定義の書式") + @(foreach ($part in $parts) { "不一致:ユーザー定義:$part" }))
        } else {
            $number = 0
            if (-not [int]::TryParse($id, [ref]$number)) { $number = -1 }
            $items.Add(@($(if ($number -ge 0) { "不一致:組み込み:{0:D3}" -f $number } else { "不一致:組み込み:(読めない番号)" })))
        }
    }
    return , $items.ToArray()
}

function getShadowColumnNumber {
    # セルの位置（A1 の形）の列の番号。読めなければ 0
    param ([string]$reference)

    if ($reference -notmatch '^([A-Za-z]+)') { return 0 }
    $col = 0
    foreach ($ch in $Matches[1].ToUpperInvariant().ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
    return $col
}

function readShadowCellInfos {
    # シートの部品を読み、wanted（"行,列" の集まり）のセルの @{ Type; Style; Formula; Volatile } を、"行,列" → 情報で返す
    param ($zip, [string]$part, $wanted)

    $infos = @{}
    $entry = $zip.GetEntry($part)
    if ($null -eq $entry) { return $infos }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $sharedVolatile = @{}
    $stream = $entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        $row = 0; $col = 0; $cell = $null; $formula = $null
        while ($reader.Read()) {
            if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element) {
                switch ($reader.LocalName) {
                    "row" { $r = $reader.GetAttribute("r"); $row = if ($r) { [int]$r } else { $row + 1 }; $col = 0 }
                    "c" {
                        $ref = $reader.GetAttribute("r")
                        $col = if ($ref) { getShadowColumnNumber $ref } else { $col + 1 }
                        $s = $reader.GetAttribute("s")
                        $cell = @{ Key = "$row,$col"; Type = [string]$reader.GetAttribute("t"); Style = $(if ($s) { [int]$s } else { 0 }); Formula = $false; Volatile = $false }
                        if ($reader.IsEmptyElement) { $cell = $null }
                    }
                    "f" {
                        if ($null -ne $cell) {
                            $cell.Formula = $true
                            $formula = @{ Shared = ($reader.GetAttribute("t") -eq "shared"); Si = [string]$reader.GetAttribute("si"); Text = "" }
                            if ($reader.IsEmptyElement) { $cell.Volatile = [bool]$sharedVolatile[$formula.Si]; $formula = $null }
                        }
                    }
                }
            } elseif ($null -ne $formula -and ($reader.NodeType -eq [System.Xml.XmlNodeType]::Text -or $reader.NodeType -eq [System.Xml.XmlNodeType]::CDATA)) {
                $formula.Text += $reader.Value
            } elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $reader.LocalName -eq "f" -and $null -ne $formula) {
                $cell.Volatile = $(if ($formula.Text -ne "") { $formula.Text -match ${volatileFunctionPattern} } else { [bool]$sharedVolatile[$formula.Si] })
                if ($formula.Shared -and $formula.Text -ne "") { $sharedVolatile[$formula.Si] = $cell.Volatile }
                $formula = $null
            } elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $reader.LocalName -eq "c" -and $null -ne $cell) {
                if ($wanted.Contains($cell.Key)) { $infos[$cell.Key] = $cell }
                $cell = $null
            }
        }
    } finally {
        $stream.Dispose()
    }
    return $infos
}

function getShadowCellType {
    # セルの型（t）を、記録の語にする
    param ([string]$type)

    switch ($type) {
        { $_ -in @("s", "str", "inlineStr") } { return "文字" }
        "b" { return "真偽" }
        "e" { return "エラー" }
        default { return "数値" }
    }
}

function addShadowMismatches {
    # 字が違ったセルを、型と書式（と例外）ごとに数える。sheets: @(@{ Name（シート名）; Mismatches }) 。native: readNativeXlsx の答え
    param ([hashtable]$counts, [string]$bookPath, [object[]]$sheets, $native)

    $zip = [System.IO.Compression.ZipFile]::OpenRead($bookPath)
    try {
        $formatItems = getShadowFormatItems $zip
        foreach ($sheet in $sheets) {
            $wanted = New-Object 'System.Collections.Generic.HashSet[string]' (, [string[]]$sheet.Mismatches)
            $part = getShadowSheetPart $zip $sheet.Name
            $infos = if ($part) { readShadowCellInfos $zip $part $wanted } else { @{} }
            foreach ($key in $sheet.Mismatches) {
                $info = $infos[$key]
                if ($null -ne $info -and $info.Formula) {
                    if ($info.Volatile) { addShadowCount $counts "例外:揮発性の関数" 1; continue }
                    if ($native.ForeignCalc) { addShadowCount $counts "例外:Excel 以外の道具が作ったブックの数式" 1; continue }
                    if ($native.VolatileCells -gt 0) { addShadowCount $counts "例外:揮発性の関数のあるブックの数式" 1; continue }
                }
                addShadowCount $counts "全体:不一致のセル" 1
                if ($null -eq $info) { addShadowCount $counts "不一致:型:値の無いセル" 1; continue }
                addShadowCount $counts "不一致:型:$(getShadowCellType $info.Type)" 1
                if ($info.Formula) { addShadowCount $counts "不一致:数式のセル" 1 }
                $items = if ($info.Style -lt $formatItems.Count) { $formatItems[$info.Style] } else { @("不一致:組み込み:000") }
                foreach ($item in $items) { addShadowCount $counts $item 1 }
            }
        }
    } finally {
        $zip.Dispose()
    }
}

function compareShadowBook {
    # 両方の道で読めたブックを比べて数える。current: 今の道の答え（インデックスのファイル名 → 中身）、native: readNativeXlsx の答え
    param ([hashtable]$counts, [string]$bookPath, [hashtable]$current, $native)

    addShadowCount $counts "全体:比べたブック"
    $nativeSheets = @{}
    foreach ($sheet in $native.Sheets) { $nativeSheets[(toIndexFileName $sheet.Name)] = $sheet }
    $missing = @($current.Keys | Where-Object { -not $nativeSheets.ContainsKey($_) }).Count + @($nativeSheets.Keys | Where-Object { -not $current.ContainsKey($_) }).Count
    if ($missing -gt 0) { addShadowCount $counts "不一致:シートの有無" $missing }
    $differing = New-Object System.Collections.Generic.List[object]
    $cells = 0
    $mismatchCount = 0
    foreach ($name in @($nativeSheets.Keys | Where-Object { $current.ContainsKey($_) })) {
        $result = compareSheetTexts $current[$name] $nativeSheets[$name].Text
        $cells += $result.Cells
        $mismatchCount += $result.Mismatches.Count
        if ($result.Mismatches.Count -gt 0) { $differing.Add(@{ Name = $nativeSheets[$name].Name; Mismatches = $result.Mismatches }) }
    }
    addShadowCount $counts "全体:比べたセル" $cells
    addShadowCount $counts "全体:一致したセル" ($cells - $mismatchCount)
    if ($differing.Count -gt 0) { addShadowMismatches $counts $bookPath $differing.ToArray() $native }
}

function readCurrentPath {
    # 今の取り込みの道（extractWorkbook）でブックを読み、シートの TSV の中身を、インデックスのファイル名 → 中身（末尾の改行を除く）で返す。
    # 1 冊の制限時間は取り込みと同じ（見張りが自分の起動した Excel を止める）
    param ([string]$bookPath)

    clearTmpDir
    $script:officeWatchdog.State.TimedOut = $false
    $script:officeWatchdog.State.Deadline = (Get-Date).AddMinutes(${ingestFileTimeoutMinutes})
    try {
        [void](extractWorkbook $bookPath)
    } finally {
        $script:officeWatchdog.State.Deadline = [datetime]::MaxValue
    }
    $texts = @{}
    # 図形・コメントなどの場所（名前の末尾が [shape] などのファイル）は、セルの外なので比べない
    foreach ($file in @(Get-ChildItem -LiteralPath $tmpDir -File -Filter *.tsv | Where-Object { $_.Name -notmatch '\[[a-z_0-9]+\]\.tsv$' })) {
        $texts[$file.Name] = ([System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)) -replace "`r`n$", ""
    }
    return $texts
}

function invokeShadowBook {
    # 1 冊を 2 つの道で読み、数を返す（項目 → @{ Cells; Ms }）。copyPath: 作業フォルダにコピーしたブック
    param ([string]$copyPath, $core)

    $counts = @{}
    addShadowCount $counts "全体:ブック"
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        # 取り込みと同じ上限・地域の設定の名前・決め方（getXlsxNativeReadLimits・getXlsxNativeCultureName・getXlsxNativeRoute）で、C# で読むか Excel に回すかを決める
        $limits = getXlsxNativeReadLimits
        $culture = getXlsxNativeCultureName ([System.Globalization.CultureInfo]::CurrentCulture)
        $native = readNativeXlsx $core $copyPath $limits.PartMaxBytes $limits.TotalMaxBytes $script:xmlMaxDepth -display -cultureName $culture -textMaxChars $limits.TextMaxChars
    } catch {
        addShadowCount $counts "C# の道:例外:$($_.Exception.GetBaseException().GetType().Name)"
        return $counts
    }
    $ms = [long]$watch.Elapsed.TotalMilliseconds
    addShadowCount $counts (getShadowTimeItem "C# の道" $ms) 0 $ms
    $route = getXlsxNativeRoute $native
    if ($route) {
        addShadowCount $counts "全体:Excel に回すブック"
        # 読まなかったブックは C# の理由、読んだが回す印に当たったブックは印の名前（決まった語）
        addShadowCount $counts $(if (-not $native.Done) { getShadowRerouteItem $native.Reason } else { "Excel に回す:印:$route" })
        return $counts
    }
    addShadowCount $counts "全体:C# で読んだブック"
    if ($native.VolatileCells -gt 0) { addShadowCount $counts "印:揮発性の関数のセル" $native.VolatileCells }
    if ($native.ForeignCalc) { addShadowCount $counts "印:Excel 以外の道具が作ったブック" }
    if ($native.ConditionalNumberFormat) { addShadowCount $counts "印:条件付き書式の表示形式" }
    if ($native.NeedsObjectReader) { addShadowCount $counts "印:図形などの読み手が要る" }

    $watch.Restart()
    try {
        $current = readCurrentPath $copyPath
    } catch {
        $kind = if ($script:officeWatchdog.State.TimedOut) { "時間切れ" } else { $_.Exception.GetBaseException().GetType().Name }
        addShadowCount $counts "今の道:読めない:$kind"
        # Excel が不安定になっていることがあるので止める（次のブックで起動し直す）。自分で起動したものだけを止める
        try {
            stopApp "Excel"
        } catch {
            # 例外の文言はブックの中身を含みうるので、画面にも出さない
            Write-Warning "Excel を止められませんでした（次のブックで使い直します）。"
        }
        return $counts
    }
    $ms = [long]$watch.Elapsed.TotalMilliseconds
    addShadowCount $counts (getShadowTimeItem "今の道" $ms) 0 $ms
    try {
        compareShadowBook $counts $copyPath $current $native
    } catch {
        # 比べる途中で読めない作り（数でない番号など）に当たっても、ほかのブックは続ける
        addShadowCount $counts "比べられない:$($_.Exception.GetBaseException().GetType().Name)"
    }
    return $counts
}

function getShadowBooks {
    # 対象のブック（.xlsx・.xlsm。Office の一時ファイル ~$ を除く）のフルパスを、序数の順で返す
    param ([string[]]$paths)

    $books = New-Object System.Collections.Generic.List[string]
    foreach ($item in $paths) {
        $resolved = Get-Item -LiteralPath $item
        if ($resolved.PSIsContainer) {
            foreach ($file in @(Get-ChildItem -LiteralPath $resolved.FullName -Recurse -File -ErrorAction SilentlyContinue)) {
                if ($file.Extension -match '(?i)^\.xls[xm]$' -and -not $file.Name.StartsWith('~$')) { $books.Add($file.FullName) }
            }
        } else {
            $books.Add($resolved.FullName)
        }
    }
    $sorted = $books.ToArray()
    [System.Array]::Sort($sorted, [System.StringComparer]::Ordinal)
    return , $sorted
}

function copyShadowBook {
    # ブックを作業フォルダにコピーする（元と同じファイル名。CELL("filename") などの字を今の取り込みと同じにするため）。コピーのパスを返す
    param ([string]$book, [string]$sourceDir)

    if (Test-Path -LiteralPath $sourceDir) { Remove-Item -LiteralPath $sourceDir -Recurse -Force }
    [void][System.IO.Directory]::CreateDirectory($sourceDir)
    $copy = Join-Path $sourceDir ([System.IO.Path]::GetFileName($book))
    if ($copy.Length -ge ${excelMaxPath}) { $copy = Join-Path $sourceDir ("book" + [System.IO.Path]::GetExtension($book)) }
    [System.IO.File]::Copy((toLongPath $book), $copy, $true)
    return $copy
}

function invokeShadowRun {
    # 影の運転の本体。記録の項目の並び（@{ 項目; ブック; セル; ミリ秒 }）を返す
    param ([string[]]$paths, [string]$out, [bool]$restart, [int]$maxBooks)

    $core = getNativeCore
    if ($null -eq $core) {
        throw "C# の部品（scripts\native\tebunko.core.dll）が使えません（$((getNativeCoreStatus).Reason)）。.\scripts\native\build.ps1 で作ってから流してください。"
    }
    $books = getShadowBooks $paths
    $total = @{}
    $done = 0
    if (-not $restart -and (Test-Path -LiteralPath $out)) {
        $record = readShadowRecord $out
        if ($record.Target -ne $books.Count) {
            throw "対象のブックの数が前の記録と違います（前 $($record.Target) 冊・今 $($books.Count) 冊）。同じ -Path で流すか、-Restart で始め直してください。"
        }
        $total = $record.Total
        $done = [int]$record.Done
        Write-Information -InformationAction Continue "前の記録の続きから回します（$done / $($books.Count) 冊は済み）。"
    }
    $workDir = Join-Path ([System.IO.Path]::GetTempPath()) ("tebunko_xlsx_shadow_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
    # 今の道の作業フォルダ（extractWorkbook・clearTmpDir が $tmpDir で見る）。この関数の中の変数にし、ここから呼ぶ関数に見せる
    # （$script: にすると、テストが dot-source したときに、読み込み口が先に作った空の $tmpDir の方が見える）
    $tmpDir = Join-Path $workDir "tmp"
    [void][System.IO.Directory]::CreateDirectory($tmpDir)
    $script:officeWatchdog.Start()
    try {
        $thisRun = 0
        while ($done -lt $books.Count -and ($maxBooks -le 0 -or $thisRun -lt $maxBooks)) {
            $copy = copyShadowBook $books[$done] (Join-Path $workDir "source")
            mergeShadowCounts $total (invokeShadowBook $copy $core)
            $done++
            $thisRun++
            writeShadowRecord $out $total $books.Count $done
            if ($done % 20 -eq 0 -or $done -eq $books.Count) { Write-Information -InformationAction Continue "  $done / $($books.Count) 冊" }
        }
        if ($books.Count -eq 0) { writeShadowRecord $out $total 0 0 }
    } finally {
        $script:officeWatchdog.Stop()
        stopAllApps
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
    return @($total.Keys | Sort-Object | ForEach-Object { [pscustomobject]@{ 項目 = $_; ブック = $total[$_].Books; セル = $total[$_].Cells; ミリ秒 = $total[$_].Ms } })
}

function writeShadowSummary {
    # 画面に、読み方の要点（Excel に回す割合と目安・不一致のセルの数）を出す
    param ([object[]]$rows, [string]$out)

    $find = { param ([string]$item) $row = @($rows | Where-Object { $_.項目 -eq $item }); if ($row.Count -gt 0) { $row[0] } else { $null } }
    $books = & $find "全体:ブック"
    $rerouted = & $find "全体:Excel に回すブック"
    $mismatch = & $find "全体:不一致のセル"
    $bookCount = if ($books) { $books.ブック } else { 0 }
    $reroutedCount = if ($rerouted) { $rerouted.ブック } else { 0 }
    $rate = if ($bookCount -gt 0) { 100.0 * $reroutedCount / $bookCount } else { 0 }
    Write-Information -InformationAction Continue ("済んだブック {0} 冊。Excel に回すブック {1} 冊（{2:N1}%。目安は 3% 以下）。" -f $bookCount, $reroutedCount, $rate)
    Write-Information -InformationAction Continue ("字の不一致（例外を除く）: セル {0}・ブック {1} 冊。記録: {2}" -f $(if ($mismatch) { $mismatch.セル } else { 0 }), $(if ($mismatch) { $mismatch.ブック } else { 0 }), $out)
}

# dot-source したとき（テスト）は関数だけを読み込む
if ($MyInvocation.InvocationName -ne ".") {
    if (-not $Path -or -not $Out) { throw "-Path（フォルダかブック）と -Out（記録の TSV）を渡してください。" }
    $rows = invokeShadowRun $Path ([System.IO.Path]::GetFullPath($Out)) $Restart.IsPresent $MaxBooks
    writeShadowSummary $rows $Out
}
