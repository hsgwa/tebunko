# Excel の流れ読みの計測（measure_xlsx.ps1）で使うブックを、その場で作る（Office は使わない。ZIP を直接組み立てる）。
# テストデータには置かない。中身は架空の文字と数だけ。

function newXlsxPerfBook {
    # 最小のブック（.xlsx）を作る。シートの部品は 1 つで、<sheet> を $sheets 個並べて、すべて同じ部品を指す。
    # シートの部品は、行（sheetData）を $rows 行持ち、その後ろにヘッダーとフッターを持つ（読む側は sheetData を飛ばしてヘッダーを読む）。
    #   path   : 書き出すファイルのパス（あれば上書きする）
    #   sheets : <sheet> の数（1 なら普通のブック。名前は Sheet1 …）
    #   rows   : シートの部品の行の数
    param (
        [string]$path,
        [int]$sheets = 1,
        [int]$rows = 1000
    )

    if ($sheets -lt 1) { throw "sheets は 1 以上にしてください。" }
    if ($rows -lt 0) { throw "rows は 0 以上にしてください。" }
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $nsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    $nsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    $nsPkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    if ([System.IO.File]::Exists($path)) { [System.IO.File]::Delete($path) }
    $zip = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $addText = {
            param ([string]$name, [string]$text)
            $entry = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
            $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
            try { $writer.Write($text) } finally { $writer.Dispose() }
        }
        & $addText "[Content_Types].xml" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        & $addText "_rels/.rels" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsPkg + '"><Relationship Id="rId1" Type="' + $nsRel + '/officeDocument" Target="xl/workbook.xml"/></Relationships>')

        $sheetTags = New-Object System.Text.StringBuilder
        $relTags = New-Object System.Text.StringBuilder
        for ($i = 1; $i -le $sheets; $i++) {
            [void]$sheetTags.Append('<sheet name="Sheet' + $i + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>')
            [void]$relTags.Append('<Relationship Id="rId' + $i + '" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet1.xml"/>')
        }
        & $addText "xl/workbook.xml" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '"><sheets>' + $sheetTags.ToString() + '</sheets></workbook>')
        & $addText "xl/_rels/workbook.xml.rels" ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="' + $nsPkg + '">' + $relTags.ToString() + '</Relationships>')

        $entry = $zip.CreateEntry("xl/worksheets/sheet1.xml", [System.IO.Compression.CompressionLevel]::Optimal)
        $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
        try {
            $writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="' + $nsMain + '"><sheetData>')
            for ($r = 1; $r -le $rows; $r++) {
                $writer.Write('<row r="' + $r + '"><c r="A' + $r + '" t="inlineStr"><is><t>row ' + $r + ' sample text</t></is></c><c r="B' + $r + '"><v>' + $r + '</v></c></row>')
            }
            $writer.Write('</sheetData><headerFooter><oddHeader>&amp;CPerf Header</oddHeader><oddFooter>&amp;CPerf Footer</oddFooter></headerFooter></worksheet>')
        } finally {
            $writer.Dispose()
        }
    } finally {
        $zip.Dispose()
    }
}

function newXlsxBigBook {
    # 取り込みのメモリのピークを測るための大きいブック（.xlsx）を作る（tools\perf\new_xlsx_big_data.ps1 が使う）。
    # Excel が保存したブックと同じ作り（セルの番地・スタイル・calcPr・docProps/app.xml の作ったアプリ）にし、C# の部品の読み手が Excel に回さない形だけを使う。
    # シートの部品は ASCII だけで書くので、字の数が展開後の大きさ（バイト）になる。どのシートも同じ中身の別の部品にする。
    #   path      : 書き出すファイルのパス（あれば上書きする）
    #   kind      : numbers … どのセルも数値（1 行 10 セル。表示形式なし・桁区切り・小数 2 桁・百分率を混ぜる）
    #               strings … どのセルも共有文字列を指す（1 行 8 セル。words 種類の文字列を順に繰り返し指すので、読んだ字はシートの部品より大きくなる）
    #   sheets    : シートの数
    #   partBytes : シートの部品 1 つの展開後の大きさの上限（バイト。超えない所まで行を足す）
    #   words     : strings の共有文字列の種類の数
    #   textChars : 1 冊の読んだ字（TSV）の量の上限（字。0 は上限なし）。行ごとの字の量の上の見積もりで、超えない所まで行を足す
    # 戻り値: @{ Rows（シート 1 枚の行の数）; Cells（全部のシートのセルの数）; PartBytes（シートの部品 1 つの展開後の大きさ）; TotalBytes（全部の部品の展開後の大きさの合計） }
    param (
        [string]$path,
        [string]$kind,
        [int]$sheets,
        [long]$partBytes,
        [int]$words = 1000,
        [long]$textChars = 0
    )

    if ($sheets -lt 1) { throw "sheets は 1 以上にしてください。" }
    # シートの部品を 1 回だけ組み立て、シートの数だけ書く（字の量の上限は、シートで等分する）
    $sheet = newXlsxBigSheet $kind $partBytes $words ([long][Math]::Floor($textChars / $sheets))
    $sheetBytes = $sheet.Bytes
    $cells = $sheet.Rows * $sheet.CellsPerRow * $sheets
    $parts = getXlsxBigParts $kind $sheets $cells $words
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    if ([System.IO.File]::Exists($path)) { [System.IO.File]::Delete($path) }
    $zip = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($name in $parts.Keys) {
            $entry = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
            $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
            try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
        }
        for ($i = 1; $i -le $sheets; $i++) {
            $entry = $zip.CreateEntry("xl/worksheets/sheet$i.xml", [System.IO.Compression.CompressionLevel]::Optimal)
            $stream = $entry.Open()
            try { $stream.Write($sheetBytes, 0, $sheetBytes.Length) } finally { $stream.Dispose() }
        }
    } finally {
        $zip.Dispose()
    }

    $read = [System.IO.Compression.ZipFile]::OpenRead($path)
    try {
        $total = 0L
        foreach ($entry in $read.Entries) { $total += $entry.Length }
    } finally {
        $read.Dispose()
    }
    return @{ Rows = $sheet.Rows; Cells = $cells; PartBytes = [long]$sheetBytes.Length; TotalBytes = $total }
}

function getXlsxBigParts {
    # newXlsxBigBook のシート以外の部品（部品の名前 → XML の字）を、書く順の辞書で返す。
    # kind・sheets・words は newXlsxBigBook と同じ。cells は共有文字列の count に書く、全部のシートのセルの数
    param (
        [string]$kind,
        [int]$sheets,
        [long]$cells,
        [int]$words
    )

    $nsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    $nsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    $nsPkg = "http://schemas.openxmlformats.org/package/2006/relationships"
    $nsType = "application/vnd.openxmlformats-officedocument"
    $declaration = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n"
    $types = New-Object System.Text.StringBuilder
    [void]$types.Append($declaration + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    [void]$types.Append('<Override PartName="/xl/workbook.xml" ContentType="' + $nsType + '.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="' + $nsType + '.spreadsheetml.styles+xml"/>')
    [void]$types.Append('<Override PartName="/docProps/app.xml" ContentType="' + $nsType + '.extended-properties+xml"/>')
    if ($kind -eq "strings") { [void]$types.Append('<Override PartName="/xl/sharedStrings.xml" ContentType="' + $nsType + '.spreadsheetml.sharedStrings+xml"/>') }
    $sheetTags = New-Object System.Text.StringBuilder
    $relTags = New-Object System.Text.StringBuilder
    for ($i = 1; $i -le $sheets; $i++) {
        [void]$types.Append('<Override PartName="/xl/worksheets/sheet' + $i + '.xml" ContentType="' + $nsType + '.spreadsheetml.worksheet+xml"/>')
        [void]$sheetTags.Append('<sheet name="Sheet' + $i + '" sheetId="' + $i + '" r:id="rId' + $i + '"/>')
        [void]$relTags.Append('<Relationship Id="rId' + $i + '" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet' + $i + '.xml"/>')
    }
    [void]$types.Append('</Types>')
    [void]$relTags.Append('<Relationship Id="rId' + ($sheets + 1) + '" Type="' + $nsRel + '/styles" Target="styles.xml"/>')
    if ($kind -eq "strings") { [void]$relTags.Append('<Relationship Id="rId' + ($sheets + 2) + '" Type="' + $nsRel + '/sharedStrings" Target="sharedStrings.xml"/>') }

    $parts = [ordered]@{}
    $parts["[Content_Types].xml"] = $types.ToString()
    $parts["_rels/.rels"] = $declaration + '<Relationships xmlns="' + $nsPkg + '"><Relationship Id="rId1" Type="' + $nsRel + '/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="' + $nsRel + '/extended-properties" Target="docProps/app.xml"/></Relationships>'
    $parts["docProps/app.xml"] = $declaration + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>'
    $parts["xl/workbook.xml"] = $declaration + '<workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' + $sheetTags.ToString() + '</sheets><calcPr calcId="191029"/></workbook>'
    $parts["xl/_rels/workbook.xml.rels"] = $declaration + '<Relationships xmlns="' + $nsPkg + '">' + $relTags.ToString() + '</Relationships>'
    # スタイル 1 = 桁区切り（3: #,##0）・2 = 小数 2 桁（2: 0.00）・3 = 百分率（10: 0.00%）。どれも Excel の組み込みの表示形式
    $parts["xl/styles.xml"] = $declaration + '<styleSheet xmlns="' + $nsMain + '"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
        '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs></styleSheet>'
    if ($kind -eq "strings") {
        $sst = New-Object System.Text.StringBuilder
        [void]$sst.Append($declaration + '<sst xmlns="' + $nsMain + '" count="' + $cells + '" uniqueCount="' + $words + '">')
        for ($i = 0; $i -lt $words; $i++) {
            [void]$sst.Append("<si><t>" + (getXlsxBigWord $i) + "</t></si>")
        }
        [void]$sst.Append('</sst>')
        $parts["xl/sharedStrings.xml"] = $sst.ToString()
    }
    return $parts
}

function getXlsxBigWord {
    # strings の共有文字列の index 番目（0 から）。架空の取引先と住所の字（タブ・,・" を含まないので、TSV で囲まれない）
    param (
        [int]$index
    )

    return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, "取引先 {0:D5} 東京都千代田区丸の内 {1} 丁目 第 {2} 営業部 備考", $index, ($index % 9 + 1), ($index % 30 + 1))
}

function newXlsxBigSheet {
    # newXlsxBigBook のシートの部品 1 つ（UTF-8 のバイト列）を、partBytes を超えず、読んだ字の量の見積もりが textChars を超えない所まで行を足して作る。
    # 戻り値: @{ Bytes（部品のバイト列）; Rows（行の数）; CellsPerRow（1 行のセルの数） }。kind・partBytes・words は newXlsxBigBook と同じ。
    # textChars はシート 1 枚の字の量の上限（0 は上限なし）
    param (
        [string]$kind,
        [long]$partBytes,
        [int]$words,
        [long]$textChars = 0
    )

    if (@("numbers", "strings") -notcontains $kind) { throw "kind は numbers か strings にしてください。" }
    if ($words -lt 1) { throw "words は 1 以上にしてください。" }
    # 1 行の読んだ字（TSV の 1 行と行の区切りの CRLF）の量の上の見積もり。
    # numbers は、どのセルも 11 字以下（行の番号が 100 万までの値。桁区切りのある 3 セルは " で囲まれて 2 字増える）で、10 セル・タブ 9・CRLF で 128 字に収まる。
    # strings は、いちばん長い共有文字列のセル 8 つと、タブ 7・CRLF
    if ($kind -eq "numbers") {
        $rowTextChars = 128
    } else {
        $longest = 0
        for ($i = 0; $i -lt $words; $i++) { $longest = [Math]::Max($longest, (getXlsxBigWord $i).Length) }
        $rowTextChars = 8 * ($longest + 1) + 1
    }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n" +
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData>'
    $tail = '</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>'
    if ($kind -eq "numbers") {
        $cellsPerRow = 10
        $rowFormat = '<row r="{0}"><c r="A{0}"><v>{0}</v></c><c r="B{0}" s="1"><v>{1}</v></c><c r="C{0}" s="2"><v>{2}</v></c><c r="D{0}" s="3"><v>{3}</v></c><c r="E{0}"><v>{4}</v></c>' +
            '<c r="F{0}" s="1"><v>{5}</v></c><c r="G{0}" s="2"><v>{6}</v></c><c r="H{0}" s="3"><v>{7}</v></c><c r="I{0}"><v>{8}</v></c><c r="J{0}" s="1"><v>{9}</v></c></row>'
    } else {
        $cellsPerRow = 8
        $rowFormat = '<row r="{0}"><c r="A{0}" t="s"><v>{1}</v></c><c r="B{0}" t="s"><v>{2}</v></c><c r="C{0}" t="s"><v>{3}</v></c><c r="D{0}" t="s"><v>{4}</v></c>' +
            '<c r="E{0}" t="s"><v>{5}</v></c><c r="F{0}" t="s"><v>{6}</v></c><c r="G{0}" t="s"><v>{7}</v></c><c r="H{0}" t="s"><v>{8}</v></c></row>'
    }
    $text = New-Object System.Text.StringBuilder
    [void]$text.Append($head)
    $rows = 0L
    while ($true) {
        $r = $rows + 1
        if ($kind -eq "numbers") {
            $values = [object[]]@($r, ($r * 37), ($r / 8), (($r % 100) / 100), ($r * 1.5), ($r * 101), ($r / 4), (($r % 50) / 50), ($r * 2.5), ($r * 1009))
        } else {
            $first = ($rows * $cellsPerRow) % $words
            $values = New-Object object[] ($cellsPerRow + 1)
            $values[0] = $r
            for ($k = 0; $k -lt $cellsPerRow; $k++) { $values[$k + 1] = ($first + $k) % $words }
        }
        $row = [string]::Format($inv, $rowFormat, $values)
        if ($text.Length + $row.Length + $tail.Length -gt $partBytes) { break }
        if ($textChars -gt 0 -and ($rows + 1) * $rowTextChars -gt $textChars) { break }
        [void]$text.Append($row)
        $rows++
    }
    if ($rows -eq 0) { throw "partBytes か字の量の上限が小さすぎて、シートに行を 1 つも入れられません。" }
    [void]$text.Append($tail)
    return @{ Bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($text.ToString()); Rows = $rows; CellsPerRow = $cellsPerRow }
}
