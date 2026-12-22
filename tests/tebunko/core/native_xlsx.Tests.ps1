# C# の部品の .xlsx のブックの読み手（scripts\native\XlsxReader.cs）が、試験ブックを今の取り込みの字（Excel のテキスト保存 → formatTsv）と
# 同じ字で読むか、Excel に回すと判定する（字の不一致 0）ことを、試験ブックと Excel の答え（tests\testdata\xlsx_answers）で確かめる。
# どの試験ブックをどう確かめるかは、期待の表 tests\testdata\xlsx_answers\manifest.tsv から取る（冊数・理由をここに書き写さない）。
# 合成の試験ブックの山（corpus/。tebunko-perfdata に置く）は、tools\fetch_xlsx_corpus.ps1 で取ってきたものを読む。無ければ、手元では
# corpus/ のブックを飛ばし（知らせを 1 行出す）、CI では「山を取ってある」の It が失敗する（tests\helpers\xlsx_manifest.ps1 の assertXlsxCorpus）。
#   答えのあるブック … 期待が read なら、読んだシートが save\（今の字の型）・local\（画面の表示の字の型。-display）と 1 文字も違わない
#                      （manifest の except のセルだけは違ってよく、違うままであることも確かめる）。読み手の印（flags）も manifest と同じ。
#                      期待が reroute: <理由> なら、決めた理由で回る。
#                      書式の総当たりと丸めの境目のブック（books\ の matrix_number など）は、範囲の外の書式（Excel に回す）をわざと含むので、
#                      そのセルを外した写しでも読み、残りが答えと同じことも確かめる
#   答えの無いブック … 決めた理由で回る（reroute\ のブックなど）か、読んで印を付ける（揮発性の関数）
# 置き場（scripts\native）に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ流れる。
# Office タグは、tests\testdata\office\Excel のブックを今の製品の経路（extractWorkbook）と C# の読み手の両方で読んで比べる（Excel の入った機械で
# `.\tests\run.ps1 -Tag Office -Path tests\tebunko\core\native_xlsx.Tests.ps1`）。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
    $answersDir = Join-Path $PSScriptRoot "..\..\testdata\xlsx_answers"
    . (Join-Path $PSScriptRoot "..\..\helpers\xlsx_manifest.ps1")
    # 合成の試験ブックの山が無ければ、corpus/ の行を除く（無いことは「山を取ってある」の It が知らせる）
    $manifest = @(selectXlsxRows (readXlsxManifest $answersDir) (getXlsxCorpusState))
    # 字の型（save = 今の字の型で読んで save\ と比べる。local = 画面の表示の字の型で読んで local\ と比べる）と、その答えのある試験ブックの組
    $kindCases = @(foreach ($kind in @("save", "local")) {
            foreach ($row in @($manifest | Where-Object { $_.Answers -contains $kind -and $_.Flags -notcontains "pclocale" })) {
                @{ book = $row.Name; path = $row.Book; root = $row.Root; kind = $kind; expect = $row.Expect; reason = $row.Reason; flags = $row.Flags; except = $row.Except }
            }
        })
    # 答えの無い試験ブックと、返す理由（* はその後に例外の文言が続く）。読むもの（揮発性の関数など）は印だけを確かめる
    $rerouteCases = @(foreach ($row in @($manifest | Where-Object { $_.Answers.Count -eq 0 -and $_.Flags -notcontains "pclocale" })) {
            @{ book = $row.Name; path = $row.Book; root = $row.Root; expect = $row.Expect; reason = $row.Reason; flags = $row.Flags }
        })
    # 試験ブックの置き場（tebunko と合成の山）ごとの、置くブック（manifest の book）
    $placeCases = @(foreach ($place in @(getXlsxPlaces $manifest)) { @{ place = $place.Place; dir = $place.Dir; books = @($place.Rows | ForEach-Object { $_.Book }) } })
    $dataRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\..\testdata"))
    # tests\testdata\office\Excel の新形式のブック（壊れたもの・パスワード付きも）
    $officeCases = @(Get-ChildItem -LiteralPath "$dataRoot\office\Excel" -Recurse -File -Force | Where-Object { $_.Extension -match '(?i)^\.xls[xm]$' } | Sort-Object FullName | ForEach-Object {
        @{ name = $_.FullName.Substring($dataRoot.Length + 1); path = $_.FullName }
    })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "$PSScriptRoot\..\..\helpers\xlsx_manifest.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"

    $script:answersDir = "${testDataDir}\xlsx_answers"
    # 答えを作った PC の地域の設定（システムの長い日付・時刻の形。tests\testdata\README.md の「Excel の答え」）
    $script:answerDateFormat = ([System.Globalization.CultureInfo]::new("ja-JP")).DateTimeFormat
    # 書式の総当たりと丸めの境目のブックで、範囲の外と決めている書式と値（tests\tebunko\core\native_xlsx_format.Tests.ps1 と同じ）。
    # 書式コード → 値（空なら、その書式のすべての数値）
    $script:outOfRange = @{
        '[DBNum1]ggge"年"m"月"d"日"' = @()
        '[DBNum1][$-411]ggge"年"m"月"d"日"' = @()
        '[DBNum1]h:mm' = @()
        '[DBNum2]yyyy"年"m"月"d"日"' = @()
        '?/4' = @("45658.75", "2.5E+15", "1234567.891", "12345678901", "123456789012")
        '# ?/?' = @("1E+100")
    }

    # 置き場の DLL を、このランスペースで使う（DLL が無ければ $null）
    function script:useProductCore {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        return (getNativeCore)
    }

    # $kind は字の型（save = 今の字の型。local = 画面の表示の字の型。地域の設定は答えを作った PC と同じ ja-JP として渡す）。
    # $textMax は 1 冊の読んだ字の上限（0 は上限なし）
    function script:readBook([string]$path, $dateFormat = $script:answerDateFormat, [long]$partMax = $script:zipPartMaxBytes, [long]$totalMax = $script:zipTotalMaxBytes, [string]$kind = "save", [long]$textMax = 0) {
        return readNativeXlsx (getNativeCore) $path $partMax $totalMax $script:xmlMaxDepth $dateFormat -display:($kind -eq "local") -cultureName "ja-JP" -textMaxChars $textMax
    }

    # 答え（<置き場>\<字の型>\<ブック>\<シート名>.tsv。save\ か local\）の中身を、シート名 → 中身（末尾の CRLF を除く）で返す。
    # 置き場の既定は tests\testdata\xlsx_answers（合成の山のブックは manifest の Root を渡す）。
    # ファイル名はシート名を製品のインデックスのファイル名と同じく符号化したもの（tests\testdata\xlsx_answers_lib.ps1）。
    # 中身のあるシートが 1 つも無いブックは、答えのフォルダが無い
    function script:readAnswers([string]$book, [string]$kind = "save", [string]$root = $script:answersDir) {
        $answers = @{}
        $dir = Join-Path $root "$kind\$book"
        if (!(Test-Path -LiteralPath $dir)) { return $answers }
        foreach ($file in @(Get-ChildItem -LiteralPath $dir -Filter *.tsv)) {
            $answers[(decodeIndexPlace $file.BaseName)] = ([System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)) -replace "`r`n$", ""
        }
        return $answers
    }

    # 同じにできないと決めたセル（manifest の except）の置き換え（hideXlsxExceptCells）と、行で比べる getXlsxFirstDifference は
    # tests\helpers\xlsx_manifest.ps1（取り込みのテスト extract_office.Tests.ps1 と共通）

    # C# が読んだシートと答えを比べ、違いを「シート: …」の並びで返す
    function script:compareWithAnswers($result, [hashtable]$answers) {
        $names = @($result.Sheets | ForEach-Object { $_.Name })
        $differences = New-Object System.Collections.Generic.List[string]
        if ((@($names | Sort-Object) -join "|") -cne (@($answers.Keys | Sort-Object) -join "|")) {
            $differences.Add("シートが違う: 答え「$(@($answers.Keys | Sort-Object) -join '|')」／C#「$(@($names | Sort-Object) -join '|')」")
        }
        foreach ($sheet in $result.Sheets) {
            if (!$answers.ContainsKey($sheet.Name)) { continue }
            $difference = getXlsxFirstDifference $answers[$sheet.Name] $sheet.Text
            if ($difference) { $differences.Add("$($sheet.Name): $difference") }
        }
        return $differences.ToArray()
    }

    function script:newZip([string]$path, $entries) {
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in $entries.Keys) {
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
                $writer.Write($entries[$name])
                $writer.Dispose()
            }
        } finally {
            $zip.Dispose()
            $stream.Dispose()
        }
    }

    # ワークシート 1 枚のブックの部品（sheetXml はシートの worksheet の中身。formats は 164 番からの書式コード（s="1" から））
    function script:bookEntries([string]$sheetXml, [string[]]$formats = @()) {
        $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $numFmts = (@(for ($i = 0; $i -lt $formats.Count; $i++) { "<numFmt numFmtId=`"$(164 + $i)`" formatCode=`"$([System.Security.SecurityElement]::Escape($formats[$i]))`"/>" }) -join "")
        $xfs = (@(for ($i = 0; $i -lt $formats.Count; $i++) { "<xf numFmtId=`"$(164 + $i)`"/>" }) -join "")
        return [ordered]@{
            "xl/workbook.xml" = "<workbook ${main}><sheets><sheet name=`"S`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
            "xl/_rels/workbook.xml.rels" = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
            "xl/styles.xml" = "<styleSheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`"><numFmts>${numFmts}</numFmts><cellXfs><xf numFmtId=`"0`"/>${xfs}</cellXfs></styleSheet>"
            "xl/worksheets/sheet1.xml" = "<worksheet ${main}>${sheetXml}</worksheet>"
        }
    }

    # シートが sheetXmls の枚数のブックの部品（共有文字列 sharedStrings は sst の中身。空なら共有文字列の部品を置かない）
    function script:booksEntries([string[]]$sheetXmls, [string]$sharedStrings = "") {
        $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $sheets = (@(for ($i = 1; $i -le $sheetXmls.Count; $i++) { "<sheet name=`"S$i`" sheetId=`"$i`" r:id=`"rId$i`"/>" }) -join "")
        $rels = (@(for ($i = 1; $i -le $sheetXmls.Count; $i++) { "<Relationship Id=`"rId$i`" Type=`"$relType/worksheet`" Target=`"worksheets/sheet$i.xml`"/>" }) -join "")
        if ($sharedStrings) { $rels += "<Relationship Id=`"rIdS`" Type=`"$relType/sharedStrings`" Target=`"sharedStrings.xml`"/>" }
        $entries = [ordered]@{
            "xl/workbook.xml" = "<workbook ${main}><sheets>${sheets}</sheets></workbook>"
            "xl/_rels/workbook.xml.rels" = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">${rels}</Relationships>"
            "xl/styles.xml" = "<styleSheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`"><cellXfs><xf numFmtId=`"0`"/></cellXfs></styleSheet>"
        }
        for ($i = 1; $i -le $sheetXmls.Count; $i++) { $entries["xl/worksheets/sheet$i.xml"] = "<worksheet ${main}>$($sheetXmls[$i - 1])</worksheet>" }
        if ($sharedStrings) { $entries["xl/sharedStrings.xml"] = "<sst xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`">${sharedStrings}</sst>" }
        return $entries
    }

    # 部品をそれぞれの文字コードで書いた ZIP を作る（encodings は部品の名前 → Encoding。無い部品は BOM の無い UTF-8）
    function script:newZipEncoded([string]$path, $entries, [hashtable]$encodings) {
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($name in $entries.Keys) {
                $encoding = if ($encodings.ContainsKey($name)) { $encodings[$name] } else { New-Object System.Text.UTF8Encoding($false) }
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), $encoding)
                $writer.Write($entries[$name])
                $writer.Dispose()
            }
        } finally {
            $zip.Dispose()
            $stream.Dispose()
        }
    }

    # 書式の総当たりと丸めの境目のブックから、範囲の外と決めたセルを外した写しを作る。@{ Path; Removed（外したセルの "行,列" の集まり） }
    function script:newInRangeCopy([string]$book) {
        $source = [System.IO.Compression.ZipFile]::OpenRead((Join-Path $answersDir "books\$book.xlsx"))
        try {
            $entries = [ordered]@{}
            foreach ($entry in $source.Entries) {
                $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
                try { $entries[$entry.FullName] = $reader.ReadToEnd() } finally { $reader.Dispose() }
            }
        } finally {
            $source.Dispose()
        }
        $styles = [xml]$entries["xl/styles.xml"]
        $codes = @{}
        foreach ($fmt in @($styles.styleSheet.SelectNodes("*[local-name()='numFmts']/*[local-name()='numFmt']"))) { $codes[[int]$fmt.GetAttribute("numFmtId")] = $fmt.GetAttribute("formatCode") }
        $xfIds = @($styles.styleSheet.SelectNodes("*[local-name()='cellXfs']/*[local-name()='xf']") | ForEach-Object { [int]$_.GetAttribute("numFmtId") })
        $sheet = [xml]$entries["xl/worksheets/sheet1.xml"]
        $removed = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($c in @($sheet.SelectNodes("//*[local-name()='c']"))) {
            $code = $codes[$xfIds[[int]$(if ($c.GetAttribute("s")) { $c.GetAttribute("s") } else { "0" })]]
            if ($null -eq $code -or !$outOfRange.ContainsKey($code)) { continue }
            $values = $outOfRange[$code]
            if ($values.Count -gt 0 -and $values -notcontains $c.SelectSingleNode("*[local-name()='v']").InnerText) { continue }
            if ($c.GetAttribute("r") -notmatch '^([A-Z]+)(\d+)$') { throw "セルの位置が読めない" }
            $col = 0
            foreach ($ch in $Matches[1].ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
            [void]$removed.Add("$($Matches[2]),$col")
            [void]$c.ParentNode.RemoveChild($c)
        }
        $entries["xl/worksheets/sheet1.xml"] = $sheet.OuterXml
        $path = Join-Path $TestDrive "$book.xlsx"
        newZip $path $entries
        return @{ Path = $path; Removed = $removed }
    }
}

Describe "C# のブックの読み手が、試験ブックを今の取り込みの字で読むか、Excel に回す（DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        [void](useProductCore)
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "置き場の DLL を使い、ブックの読み手の口がある" {
        (getNativeCoreStatus).Reason | Should -Be "loaded"
        (getNativeCore).XlsxReader | Should -Not -BeNullOrEmpty
    }

    It "合成の試験ブックの山（tebunko-perfdata の xlsx_answers）を取ってある（無い手元では corpus/ のブックを飛ばす）" {
        assertXlsxCorpus
    }

    It "試験ブック <book>（<kind>）: 答えと同じ字で読むか、決めた理由で Excel に回す" -TestCases $kindCases {
        param ($book, $path, $root, $kind, $expect, $reason, $flags, $except)
        $result = readBook (Join-Path $root $path) -kind $kind
        if ($expect -eq "reroute") {
            $result.Done | Should -BeFalse
            testXlsxReason $result.Reason $reason | Should -BeTrue -Because "理由「$($result.Reason)」が manifest の「$reason」に合う"
            return
        }
        $result.Reason | Should -Be ""
        $result.Done | Should -BeTrue
        # 読み手の印（Excel 以外の道具のブック・揮発性の関数・表示形式を変える条件付き書式・図形などの読み手が要る）は manifest と同じ
        $actualFlags = @(if ($result.ForeignCalc) { "foreign" }; if ($result.VolatileCells -gt 0) { "volatile" }; if ($result.ConditionalNumberFormat) { "cf-numfmt" }; if ($result.NeedsObjectReader) { "objects" })
        ($actualFlags -join ",") | Should -Be ((@("foreign", "volatile", "cf-numfmt", "objects") | Where-Object { $flags -contains $_ }) -join ",")
        $answers = readAnswers $book $kind $root
        # 同じにできないと決めたセル（Excel 以外の道具のブックの、わざと違う保存値など）は除いて比べ、違うままであることも確かめる
        $texts = @{}
        foreach ($sheet in $result.Sheets) { $texts[$sheet.Name] = $sheet.Text }
        $hidden = hideXlsxExceptCells $texts $answers $except
        (@($hidden.Same) -join ", ") | Should -Be "" -Because "except のセルが答えと同じになった（manifest の表を直す）"
        foreach ($sheet in $result.Sheets) { $sheet.Text = $hidden.Texts[$sheet.Name] }
        (@(compareWithAnswers $result $hidden.Answers) -join "`n") | Should -Be ""
        if ($answers.Count -gt 0) { $result.Cells | Should -BeGreaterThan 0 }
    }

    It "Excel 以外の道具が作ったブック（<book>）は、決まりどおり保存された値で読む（Excel は開くと計算し直す）" -TestCases @(
        @{ book = "calc_none" }, @{ book = "calc_excel" }, @{ book = "calc_fullload" }, @{ book = "calc_old" }, @{ book = "calc_manual" }
    ) {
        param ($book)
        $result = readBook (Join-Path $answersDir "books\$book.xlsx")
        $result.ForeignCalc | Should -BeTrue
        $result.Sheets.Count | Should -Be 1
        $result.Sheets[0].Text | Should -BeExactly "2`t5`t違う文字"
    }

    It "試験ブック <book>（<kind>）: 範囲の外と決めたセルを外した写しは、全部のセルが答えと同じ字" -TestCases @(
        foreach ($kind in @("save", "local")) {
            foreach ($book in @("matrix_number", "matrix_number_1904", "precision")) { @{ book = $book; kind = $kind } }
        }
    ) {
        param ($book, $kind)
        $copy = newInRangeCopy $book
        $copy.Removed.Count | Should -BeGreaterThan 0
        $result = readBook $copy.Path -kind $kind
        $result.Reason | Should -Be ""
        $result.Sheets.Count | Should -Be 1
        $answers = readAnswers $book $kind
        $name = $result.Sheets[0].Name
        $answers.ContainsKey($name) | Should -BeTrue
        # 外したセルは答えの側も空にして比べる（このブックの答えには、囲みの中のタブが無い）
        $expected = @($answers[$name] -split "`r`n")
        for ($row = 1; $row -le $expected.Count; $row++) {
            $cells = @($expected[$row - 1] -split "`t")
            for ($col = 1; $col -le $cells.Count; $col++) {
                if ($copy.Removed.Contains("$row,$col")) { $cells[$col - 1] = "" }
            }
            $expected[$row - 1] = ($cells -join "`t").TrimEnd("`t")
        }
        getXlsxFirstDifference ($expected -join "`r`n") $result.Sheets[0].Text | Should -Be ""
    }

    It "画面の表示の字の型は、地域の設定が <culture> なら読まずに「locale: <culture>」を返す（今の字の型は読む）" -TestCases @(
        @{ culture = "en-US" }
        @{ culture = "zh-CN" }
        @{ culture = "ja" }
        @{ culture = "ja-JP_radstr" }
        @{ culture = "" }
    ) {
        param ($culture)
        $path = Join-Path $answersDir "books\matrix_text.xlsx"
        $result = readNativeXlsx (getNativeCore) $path $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth $script:answerDateFormat -display -cultureName $culture
        $result.Done | Should -BeFalse
        $result.Reason | Should -Be "locale: $culture"
        $result.Sheets.Count | Should -Be 0
        $saved = readNativeXlsx (getNativeCore) $path $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth $script:answerDateFormat -cultureName $culture
        $saved.Done | Should -BeTrue
    }

    It "答えの無い試験ブック <book>: 読まずに「<reason>」を返すか、読んで印を付ける" -TestCases $rerouteCases {
        param ($path, $root, $expect, $reason, $flags)
        $result = readBook (Join-Path $root $path)
        if ($expect -eq "reroute") {
            $result.Done | Should -BeFalse
            testXlsxReason $result.Reason $reason | Should -BeTrue -Because "理由「$($result.Reason)」が manifest の「$reason」に合う"
            $result.Sheets.Count | Should -Be 0
            return
        }
        $result.Done | Should -BeTrue
        $actualFlags = @(if ($result.ForeignCalc) { "foreign" }; if ($result.VolatileCells -gt 0) { "volatile" }; if ($result.ConditionalNumberFormat) { "cf-numfmt" }; if ($result.NeedsObjectReader) { "objects" })
        ($actualFlags -join ",") | Should -Be ((@("foreign", "volatile", "cf-numfmt", "objects") | Where-Object { $flags -contains $_ }) -join ",")
    }

    It "試験ブックのファイル（答えのフォルダ save\・local\・display\ のほかのフォルダのファイル）と manifest の行は、置き場（<place>）ごとに 1 対 1（manifest に無いブックを置かない）" -TestCases $placeCases {
        param ($dir, $books)
        $listed = @($books | Sort-Object)
        $present = @(foreach ($folder in @(Get-ChildItem -LiteralPath $dir -Directory | Where-Object { @("save", "local", "display") -notcontains $_.Name })) {
                Get-ChildItem -LiteralPath $folder.FullName -File | ForEach-Object { "$($folder.Name)/$($_.Name)" }
            }) | Sort-Object
        (@($present | Where-Object { $listed -notcontains $_ }) -join ", ") | Should -Be ""
        (@($listed | Where-Object { $present -notcontains $_ }) -join ", ") | Should -Be ""
    }
    It "ZIP として開けないもの（<label>）は not-zip を返す" -TestCases @(
        @{ label = "壊れたファイル"; file = "office\Excel\異常系\壊れたファイル.xlsx" }
        @{ label = "空のファイル"; file = "office\Excel\異常系\空ファイル.xlsx" }
        @{ label = "中身が旧形式"; file = "office\Excel\異常系\中身はxls.xlsx" }
        @{ label = "読み取りのパスワード付き"; file = "office\Excel\異常系\読み取りパスワード付き.xlsx" }
    ) {
        param ($file)
        $result = readBook (Join-Path $testDataDir $file)
        $result.Done | Should -BeFalse
        $result.Reason | Should -Be "not-zip"
    }

    # Excel 以外の道具が作ったブックの空の保存値は、試験ブック reroute\empty_cached_value（数値の数式の <v/>）と
    # reroute\empty_cached_text（文字の数式の <v></v>）が確かめる。ここは Excel が保存したブック（calcPr と app.xml のある形）の側
    It "Excel が保存したブックの数式の空の保存値: <label>" -TestCases @(
        @{ label = "文字の数式（空の文字の結果）は、回さずに空のセルとして読む"; cell = '<c r="A1" t="str"><f>""</f><v></v></c>'; reason = ""; text = "`t1" }
        @{ label = "数値の数式の <v></v> は、結果が保存されていないのと同じに回す"; cell = '<c r="A1"><f>B1*2</f><v></v></c>'; reason = "no-cached-value"; text = $null }
    ) {
        param ($cell, $reason, $text)
        $path = Join-Path $TestDrive "空の保存値.xlsx"
        $entries = bookEntries ('<sheetData><row r="1">' + $cell + '<c r="B1"><v>1</v></c></row></sheetData>')
        $entries["xl/workbook.xml"] = $entries["xl/workbook.xml"].Replace("</sheets>", '</sheets><calcPr calcId="191029"/>')
        $entries["_rels/.rels"] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>'
        $entries["docProps/app.xml"] = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>'
        newZip $path $entries
        $result = readBook $path
        $result.Reason | Should -Be $reason
        if ($null -eq $text) { return }
        $result.ForeignCalc | Should -BeFalse
        $result.Sheets[0].Text | Should -BeExactly $text
    }

    It "ブックの部品が無い ZIP は malformed: workbook を返す" {
        $path = Join-Path $TestDrive "部品なし.xlsx"
        newZip $path @{ "docProps/core.xml" = "<x/>" }
        (readBook $path).Reason | Should -Be "malformed: workbook"
    }

    It "非表示のシートは読まない（Excel に回す形があっても回さない）" {
        # probe_layout の隠しシートは、数式を表示するシートで、数式の結果の無いセルもある
        $result = readBook (Join-Path $answersDir "books\probe_layout.xlsx")
        $result.Done | Should -BeTrue
        @($result.Sheets | ForEach-Object { $_.Name }) | Should -Not -Contain "隠しシート"
    }

    It "システムの長い日付・時刻の形が <label> なら、<expected>" -TestCases @(
        @{ label = "日本語の地域の設定の形"; date = "yyyy'年'M'月'd'日'"; time = "H:mm:ss"; expected = "答えと同じ字"; texts = $null; reason = "" }
        @{ label = "数字と記号だけの形（2 桁）"; date = "yyyy/MM/dd"; time = "HH:mm"; expected = "その形の字"; texts = @("2025/01/01", "18:00"); reason = "" }
        @{ label = '\ と " で書いた文字・2 桁の年';date = 'd\.M\.yy "r."'; time = "H.mm"; expected = "その形の字"; texts = @("1.1.25 r.", "18.00"); reason = "" }
        @{ label = "曜日と月名のある形（英語（米国））"; date = "dddd, MMMM d, yyyy"; time = "h:mm:ss tt"; expected = "Excel に回す"; texts = $null; reason = "unsupported-format: system:F800" }
        @{ label = "12 時間の時と午前午後の形"; date = "yyyy/M/d"; time = "tt h:mm:ss"; expected = "Excel に回す"; texts = $null; reason = "unsupported-format: system:F400" }
        @{ label = "時の後の月（Excel では分と読まれる）"; date = "yyyy/M/d"; time = "H:M"; expected = "Excel に回す"; texts = $null; reason = "unsupported-format: system:F400" }
        @{ label = "閉じていない '"; date = "yyyy'年"; time = "H:mm:ss"; expected = "Excel に回す"; texts = $null; reason = "unsupported-format: system:F800" }
        @{ label = "空"; date = ""; time = ""; expected = "Excel に回す"; texts = $null; reason = "unsupported-format: system:F800" }
    ) {
        param ($date, $time, $texts, $reason)
        $format = [System.Globalization.CultureInfo]::InvariantCulture.DateTimeFormat.Clone()
        $format.LongDatePattern = $date
        $format.LongTimePattern = $time
        $result = readBook (Join-Path $answersDir "reroute\system_date.xlsx") $format
        $result.Reason | Should -Be $reason
        if ($reason) { return }
        $cells = @($result.Sheets[0].Text -split "`t")
        if ($null -eq $texts) {
            # 答え（matrix_number）の、同じ書式・同じ値（45658.75）のセルの字
            $rows = @((readAnswers "matrix_number")["数値"] -split "`r`n")
            $column = [array]::IndexOf(@($rows[0] -split "`t"), "45658.75")
            $texts = foreach ($code in @('[$-F800]dddd, mmmm dd, yyyy', '[$-F400]h:mm:ss AM/PM')) {
                # 書式の名前の列は、, を含むと " で囲まれている
                $label = $(if ($code.Contains(",")) { '"' + $code + '"' } else { $code })
                $line = @($rows | Where-Object { ($_ -split "`t")[0] -ceq $label })
                $line.Count | Should -Be 1
                ($line[0] -split "`t")[$column]
            }
            $texts | Should -Be @("2025年1月1日", "18:00:00")
        }
        @($cells[2], $cells[3]) | Should -Be $texts
    }

    It "長い日付・時刻の形を渡さなければ、今のカルチャ（PC の地域の設定）の形を使う" {
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        try {
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new("ja-JP")
            $result = readNativeXlsx (getNativeCore) (Join-Path $answersDir "reroute\system_date.xlsx") $zipPartMaxBytes $zipTotalMaxBytes $xmlMaxDepth
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new("en-US")
            $english = readNativeXlsx (getNativeCore) (Join-Path $answersDir "reroute\system_date.xlsx") $zipPartMaxBytes $zipTotalMaxBytes $xmlMaxDepth
        } finally {
            $thread.CurrentCulture = $saved
        }
        @($result.Sheets[0].Text -split "`t")[2] | Should -Be "2025年1月1日"
        $english.Reason | Should -Be "unsupported-format: system:F800"
    }

    It "部品が上限を超えたら読まずに size: part・size: total を返す" {
        $path = Join-Path $answersDir "books\objects.xlsx"
        (readBook $path -partMax 1000).Reason | Should -Be "size: part"
        (readBook $path -totalMax 5000).Reason | Should -Be "size: total"
    }

    It "部品の申告の大きさを偽った ZIP は、申告の大きさを超えて読まずに size: part を返す" {
        $path = Join-Path $TestDrive "偽り.xlsx"
        $entries = bookEntries ('<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>')
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $bytes = [System.Text.Encoding]::UTF8.GetBytes($entries[$name])
            $entryStream = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::NoCompression).Open()
            $entryStream.Write($bytes, 0, $bytes.Length)
            $entryStream.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()
        # 中央ディレクトリの「展開後の大きさ」（名前の前 46 バイトの見出しの 24 バイト目から 4 バイト）を、シートの部品だけ 10 に書き換える
        $raw = [System.IO.File]::ReadAllBytes($path)
        $sheetName = [System.Text.Encoding]::UTF8.GetBytes("xl/worksheets/sheet1.xml")
        for ($i = 0; $i -le $raw.Length - 46 - $sheetName.Length; $i++) {
            if ($raw[$i] -eq 0x50 -and $raw[$i + 1] -eq 0x4B -and $raw[$i + 2] -eq 0x01 -and $raw[$i + 3] -eq 0x02 -and
                [System.Text.Encoding]::UTF8.GetString($raw, $i + 46, $sheetName.Length) -ceq "xl/worksheets/sheet1.xml") {
                [System.Array]::Copy([BitConverter]::GetBytes([uint32]10), 0, $raw, $i + 24, 4)
            }
        }
        [System.IO.File]::WriteAllBytes($path, $raw)
        (readBook $path).Reason | Should -Be "size: part"
    }

    It "行・列の順が乱れたシートは、全部のセルを並べ直して読む（同じ位置は後のセル。数えたセルも 1 回ずつ）" {
        $path = Join-Path $TestDrive "乱れ.xlsx"
        newZip $path (bookEntries ('<sheetData><row r="3"><c r="A3"><v>3</v></c></row><row r="1"><c r="B1"><v>12</v></c><c r="A1"><v>11</v></c><c r="A1"><v>10</v></c></row></sheetData>'))
        $result = readBook $path
        $result.Done | Should -BeTrue
        $result.Sheets[0].Text | Should -BeExactly "10`t12`r`n`r`n3"
        $result.Cells | Should -Be 4
    }

    It "空白だけの行は、後ろに中身のある行があれば残し、末尾なら落とす（セルを読んだ順に TSV にする道）" {
        $path = Join-Path $TestDrive "空白の行.xlsx"
        $space = '<is><t xml:space="preserve"> </t></is>'
        newZip $path (bookEntries ("<sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`">$space</c></row><row r=`"3`"><c r=`"A3`"><v>1</v></c></row>" +
            "<row r=`"4`"><c r=`"A4`" t=`"inlineStr`">$space</c></row><row r=`"6`"><c r=`"B6`" t=`"inlineStr`">$space</c></row></sheetData>"))
        (readBook $path).Sheets[0].Text | Should -BeExactly " `r`n`r`n1"
    }

    It "シートの部品の文字コード（<name>）を BOM で見分けて読む" -TestCases @(
        @{ name = "BOM 付き UTF-8"; encoding = (New-Object System.Text.UTF8Encoding($true)) }
        @{ name = "UTF-16 LE"; encoding = (New-Object System.Text.UnicodeEncoding($false, $true)) }
        @{ name = "UTF-16 BE"; encoding = (New-Object System.Text.UnicodeEncoding($true, $true)) }
    ) {
        param ($name, $encoding)
        $path = Join-Path $TestDrive "文字コード.xlsx"
        newZipEncoded $path (bookEntries ('<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>日本語の字</t></is></c></row></sheetData>')) @{ "xl/worksheets/sheet1.xml" = $encoding }
        (readBook $path).Sheets[0].Text | Should -BeExactly "日本語の字" -Because $name
    }

    It "共有文字列の部品の文字コード（UTF-16 LE）も BOM で見分けて読む" {
        $path = Join-Path $TestDrive "共有文字列の文字コード.xlsx"
        $entries = booksEntries @('<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>') '<si><t>共有の字</t></si>'
        newZipEncoded $path $entries @{ "xl/sharedStrings.xml" = (New-Object System.Text.UnicodeEncoding($false, $true)) }
        (readBook $path).Sheets[0].Text | Should -BeExactly "共有の字"
    }

    It "1 冊の読んだ字の上限は、シートをまたいで数える" {
        $path = Join-Path $TestDrive "2 枚.xlsx"
        newZip $path (booksEntries @('<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>abcd</t></is></c></row></sheetData>', '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>efgh</t></is></c></row></sheetData>'))
        # 1 枚目 4 字・2 枚目 4 字
        @((readBook $path -textMax 8).Sheets).Count | Should -Be 2
        (readBook $path -textMax 7).Reason | Should -Be "size: text"
    }

    It "空白だけの行も、読んだ字の上限に数える（末尾で落ちる行も数え、早めに回す）" {
        $space = '<is><t xml:space="preserve">      </t></is>'
        $middle = Join-Path $TestDrive "間の空白.xlsx"
        newZip $middle (bookEntries ("<sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>a</t></is></c></row><row r=`"2`"><c r=`"A2`" t=`"inlineStr`">$space</c></row>" +
            "<row r=`"3`"><c r=`"A3`" t=`"inlineStr`"><is><t>b</t></is></c></row></sheetData>"))
        # a・CRLF・空白 6 字・CRLF・b の 12 字
        (readBook $middle -textMax 12).Sheets[0].Text | Should -BeExactly "a`r`n      `r`nb"
        (readBook $middle -textMax 11).Reason | Should -Be "size: text"
        # 末尾の空白だけの行は TSV から落ちるが（a の 1 字）、読む間は数える（共有文字列の空白を繰り返し指して膨らむのを止める）
        $tail = Join-Path $TestDrive "末尾の空白.xlsx"
        newZip $tail (bookEntries ("<sheetData><row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>a</t></is></c></row><row r=`"2`"><c r=`"A2`" t=`"inlineStr`">$space</c></row></sheetData>"))
        (readBook $tail).Sheets[0].Text | Should -BeExactly "a"
        (readBook $tail -textMax 5).Reason | Should -Be "size: text"
    }

    It "順の乱れたシートを読み直しても、揮発性の関数のセルと部品の大きさの合計を 2 回数えない" {
        $path = Join-Path $TestDrive "乱れと揮発.xlsx"
        $entries = bookEntries '<sheetData><row r="2"><c r="A2"><v>2</v></c></row><row r="1"><c r="A1"><f>RAND()</f><v>0.5</v></c></row></sheetData>'
        newZip $path $entries
        $result = readBook $path
        $result.Sheets[0].Text | Should -BeExactly "0.5`r`n2"
        $result.Cells | Should -Be 2
        $result.VolatileCells | Should -Be 1
        # 読む部品の大きさの合計（どれも BOM の無い UTF-8）ちょうどなら読み、1 バイト少なければ回す
        $total = 0
        foreach ($name in $entries.Keys) { $total += [System.Text.Encoding]::UTF8.GetByteCount($entries[$name]) }
        (readBook $path -totalMax $total).Done | Should -BeTrue
        (readBook $path -totalMax ($total - 1)).Reason | Should -Be "size: total"
    }

    It "セルより後ろの sheetView が字の出し方を変えるなら回し（malformed: sheet）、変えないなら読む" {
        $changes = Join-Path $TestDrive "後ろの sheetView.xlsx"
        newZip $changes (bookEntries '<sheetData><row r="1"><c r="A1"><v>0</v></c></row></sheetData><sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews>')
        (readBook $changes).Reason | Should -Be "malformed: sheet"
        $same = Join-Path $TestDrive "後ろの sheetView（変えない）.xlsx"
        newZip $same (bookEntries '<sheetData><row r="1"><c r="A1"><v>0</v></c></row></sheetData><sheetViews><sheetView workbookViewId="0"/></sheetViews>')
        (readBook $same).Sheets[0].Text | Should -BeExactly "0"
    }

    It "1 冊の読んだ字が上限を超えたら、読まずに size: text を返す（<way>）" -TestCases @(
        @{ way = "セルを読んだ順に TSV にする道"; rows = '<row r="1"><c r="A1" t="inlineStr"><is><t>abcd</t></is></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>efgh</t></is></c></row>' }
        @{ way = "順が乱れたシートを並べ直す道"; rows = '<row r="2"><c r="A2" t="inlineStr"><is><t>efgh</t></is></c></row><row r="1"><c r="A1" t="inlineStr"><is><t>abcd</t></is></c></row>' }
    ) {
        param ($way, $rows)
        $path = Join-Path $TestDrive "字の量.xlsx"
        newZip $path (bookEntries "<sheetData>$rows</sheetData>")
        # TSV は abcd・CRLF・efgh の 10 字。上限ちょうどなら読み、1 字少なければ回す。0 は上限なし
        (readBook $path -textMax 10).Sheets[0].Text | Should -BeExactly "abcd`r`nefgh"
        (readBook $path -textMax 9).Reason | Should -Be "size: text"
        (readBook $path).Done | Should -BeTrue
    }

    It "<part> の XML の入れ子が上限ちょうどなら読み、上限を超えたら xml depth を返す" -TestCases @(
        @{ part = "シート" }
        @{ part = "共有文字列" }
    ) {
        param ($part)
        foreach ($extra in @(0, 1)) {
            # 根（worksheet・sst）を 1 段と数え、上限の段まで（extra が 1 なら 1 段多く）入れ子にする
            $levels = $xmlMaxDepth - 1 + $extra
            $entries = bookEntries ('<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>')
            if ($part -eq "シート") {
                $entries["xl/worksheets/sheet1.xml"] = $entries["xl/worksheets/sheet1.xml"].Replace("</worksheet>", ("<x>" * ($levels - 1)) + "<x/>" + ("</x>" * ($levels - 1)) + "</worksheet>")
                $entries["xl/sharedStrings.xml"] = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>文字</t></si></sst>'
            } else {
                $entries["xl/sharedStrings.xml"] = '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>文字</t></si>' + ("<x>" * ($levels - 1)) + "<x/>" + ("</x>" * ($levels - 1)) + '</sst>'
            }
            $entries["xl/_rels/workbook.xml.rels"] = $entries["xl/_rels/workbook.xml.rels"].Replace("</Relationships>", '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
            $path = Join-Path $TestDrive "深い$extra.xlsx"
            newZip $path $entries
            $result = readBook $path
            if ($extra -eq 0) {
                $result.Reason | Should -Be ""
                $result.Sheets[0].Text | Should -Be "文字"
            } else {
                $result.Reason | Should -Be "xml depth"
            }
        }
    }

    It "セルの位置が <label> なら、<expected>" -TestCases @(
        @{ label = "行の上限ちょうど（1,048,576）"; sheet = '<sheetData><row r="1048576"><c r="A1048576"><v>7</v></c></row></sheetData>'; expected = "読む"; reason = "" }
        @{ label = "列の上限ちょうど（XFD）"; sheet = '<sheetData><row r="1"><c r="XFD1"><v>7</v></c></row></sheetData>'; expected = "読む"; reason = "" }
        @{ label = "行の上限を 1 超える"; sheet = '<sheetData><row r="1048577"><c r="A1048577"><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "行が 20 億（セルの位置だけ）"; sheet = '<sheetData><row><c r="A2000000000"><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "行が 20 億（行の要素だけ）"; sheet = '<sheetData><row r="2000000000"><c><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "行が int に収まらない"; sheet = '<sheetData><row><c r="A99999999999"><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "行が 0"; sheet = '<sheetData><row r="0"><c><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "番号の無い行が上限を超える"; sheet = '<sheetData><row r="1048576"><c><v>7</v></c></row><row><c><v>8</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "列の上限を 1 超える（XFE）"; sheet = '<sheetData><row r="1"><c r="XFE1"><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
        @{ label = "列の文字がとても長い"; sheet = '<sheetData><row r="1"><c r="AAAAAAAAAAAAAAAAAAAA1"><v>7</v></c></row></sheetData>'; expected = "回す"; reason = "malformed: sheet" }
    ) {
        param ($sheet, $reason)
        $path = Join-Path $TestDrive "位置.xlsx"
        newZip $path (bookEntries $sheet)
        # 直す前は、大きな行の番号で空の行を数十億作って固まる・メモリが尽きる。別のランスペースで読み、時間の上限で守る
        $reader = (getNativeCore).XlsxReader
        $ps = [PowerShell]::Create()
        try {
            [void]$ps.AddScript({
                    param ($reader, $requestType, $path, $contract, $partMax, $totalMax, $depth)
                    $request = New-Object $requestType
                    $request.Contract = $contract
                    $request.Path = $path
                    $request.PartMaxBytes = $partMax
                    $request.TotalMaxBytes = $totalMax
                    $request.XmlMaxDepth = $depth
                    $r = $reader::Read($request)
                    $text = $(if ($r.SheetTexts.Length -gt 0) { $r.SheetTexts[0] } else { "" })
                    @{ Reason = $r.Reason; Lines = @($text -split "`r`n").Count; Last = @($text -split "`r`n")[-1] }
                }).AddArgument($reader).AddArgument($reader.Assembly.GetType("Tebunko.Native.XlsxReadRequest")).AddArgument($path).AddArgument((getNativeCore).Contract).AddArgument($zipPartMaxBytes).AddArgument($zipTotalMaxBytes).AddArgument($xmlMaxDepth)
            $handle = $ps.BeginInvoke()
            if (!$handle.AsyncWaitHandle.WaitOne(60000)) {
                $ps.Stop()
                throw "60 秒で読み終わらない"
            }
            $result = @($ps.EndInvoke($handle))[0]
        } finally {
            $ps.Dispose()
        }
        $result.Reason | Should -Be $reason
        if (!$reason) { $result.Last.Trim("`t") | Should -Be "7" }
        if ($sheet -like '*A1048576*') { $result.Lines | Should -Be 1048576 }
    }

    It "スタイルの番号が <label> なら、<expected>" -TestCases @(
        @{ label = "cellXfs の外"; styles = $true; cell = '<c r="A1" s="5"><v>7</v></c>'; expected = "Excel に回す"; reason = "malformed: styles" }
        @{ label = "styles.xml が無いのにある"; styles = $false; cell = '<c r="A1" s="1"><v>7</v></c>'; expected = "Excel に回す"; reason = "malformed: styles" }
        @{ label = "無く、styles.xml も無い"; styles = $false; cell = '<c r="A1"><v>7</v></c>'; expected = "標準の書式で読む"; reason = "" }
    ) {
        param ($styles, $cell, $reason)
        $entries = bookEntries ('<sheetData><row r="1">' + $cell + '</row></sheetData>')
        if (!$styles) { $entries.Remove("xl/styles.xml") }
        $path = Join-Path $TestDrive "スタイル.xlsx"
        newZip $path $entries
        $result = readBook $path
        $result.Reason | Should -Be $reason
        if (!$reason) { $result.Sheets[0].Text | Should -Be "7" }
    }

    It "リレーションシップの Target が .. で ZIP の外を指しても、ZIP の中の名前に直して読み、無ければ回す（.. を含む名前の部品は読まない）" {
        $entries = bookEntries '<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>'
        $entries["xl/_rels/workbook.xml.rels"] = $entries["xl/_rels/workbook.xml.rels"].Replace('Target="worksheets/sheet1.xml"', 'Target="../../../outside/sheet1.xml"')
        # .. を含む名前の部品（ZIP を展開すると外に出る名前）を置いても、それは読まない
        $entries["../../outside/sheet1.xml"] = $entries["xl/worksheets/sheet1.xml"]
        $entries.Remove("xl/worksheets/sheet1.xml")
        $path = Join-Path $TestDrive "外.xlsx"
        newZip $path $entries
        (readBook $path).Reason | Should -Be "malformed: sheet"
    }

    It "揮発性の関数のセルは、保存された値で読み、数える（共有の数式の子も）" {
        $path = Join-Path $TestDrive "揮発性.xlsx"
        $sheet = '<sheetData><row r="1"><c r="A1"><f>TODAY()</f><v>45658</v></c><c r="B1"><f t="shared" ref="B1:B2" si="0">rand()*1</f><v>0.5</v></c><c r="C1"><f>1+1</f><v>2</v></c></row>' +
            '<row r="2"><c r="B2"><f t="shared" si="0"/><v>0.25</v></c></row></sheetData>'
        newZip $path (bookEntries $sheet)
        $result = readBook $path
        $result.Done | Should -BeTrue
        $result.VolatileCells | Should -Be 3
        $result.Sheets[0].Text | Should -BeExactly "45658`t0.5`t2`r`n`t0.25"
    }

    It "Excel が保存したブック（objects）は、Excel 以外の道具が作ったブックの印を付けない" {
        (readBook (Join-Path $answersDir "books\objects.xlsx")).ForeignCalc | Should -BeFalse
    }

    It "同じブックを複数のスレッドから同時に読んでも、結果は毎回同じ" {
        $books = @("probe_layout", "objects", "matrix_text", "calc_none") | ForEach-Object { Join-Path $answersDir "books\$_.xlsx" }
        $expected = foreach ($book in $books) { $r = readBook $book; "$($r.Done)|$($r.Reason)|$(@($r.Sheets | ForEach-Object { $_.Name + '=' + $_.Text }) -join '|')" }
        $reader = (getNativeCore).XlsxReader
        $requestType = $reader.Assembly.GetType("Tebunko.Native.XlsxReadRequest")
        $pool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(1, 4)
        $pool.Open()
        $jobs = New-Object System.Collections.Generic.List[object]
        try {
            for ($n = 0; $n -lt 8; $n++) {
                $ps = [PowerShell]::Create()
                $ps.RunspacePool = $pool
                [void]$ps.AddScript({
                        param ($reader, $requestType, $books, $contract, $partMax, $totalMax, $depth)
                        foreach ($round in 1..3) {
                            foreach ($book in $books) {
                                $request = New-Object $requestType
                                $request.Contract = $contract
                                $request.Path = $book
                                $request.PartMaxBytes = $partMax
                                $request.TotalMaxBytes = $totalMax
                                $request.XmlMaxDepth = $depth
                                $request.LongDatePattern = "yyyy'年'M'月'd'日'"
                                $request.LongTimePattern = "H:mm:ss"
                                $r = $reader::Read($request)
                                $sheets = for ($i = 0; $i -lt $r.SheetNames.Length; $i++) { $r.SheetNames[$i] + "=" + $r.SheetTexts[$i] }
                                "$($r.Done)|$($r.Reason)|$(@($sheets) -join '|')"
                            }
                        }
                    }).AddArgument($reader).AddArgument($requestType).AddArgument($books).AddArgument((getNativeCore).Contract).AddArgument($zipPartMaxBytes).AddArgument($zipTotalMaxBytes).AddArgument($xmlMaxDepth)
                $jobs.Add(@{ PowerShell = $ps; Handle = $ps.BeginInvoke() })
            }
            foreach ($job in $jobs) {
                $outputs = @($job.PowerShell.EndInvoke($job.Handle))
                $outputs.Count | Should -Be ($books.Count * 3)
                for ($i = 0; $i -lt $outputs.Count; $i++) {
                    $outputs[$i] | Should -BeExactly $expected[$i % $books.Count]
                }
            }
        } finally {
            foreach ($job in $jobs) { $job.PowerShell.Dispose() }
            $pool.Dispose()
        }
    }

    It "頼みの口の版が違う・入れ子の上限が 1 未満のときは例外にする" {
        $reader = (getNativeCore).XlsxReader
        $request = New-Object ($reader.Assembly.GetType("Tebunko.Native.XlsxReadRequest"))
        $request.Contract = (getNativeCore).Contract + 1
        $request.Path = Join-Path $answersDir "books\objects.xlsx"
        $request.XmlMaxDepth = 10
        { $reader::Read($request) } | Should -Throw "*口の版が違います*"
        $request.Contract = (getNativeCore).Contract
        $request.XmlMaxDepth = 0
        { $reader::Read($request) } | Should -Throw "*XML の入れ子の上限は 1 以上です*"
    }
}

Describe "C# のブックの読み手と今の製品の経路（Excel）が、tests\testdata\office\Excel のブックで同じ字になるか、C# が Excel に回す" -Tag Office -Skip:(!$dllPlaced) {
    BeforeAll {
        . "$PSScriptRoot\..\..\helpers\process.ps1"
        . "${scriptsDir}\shared\office\office_embedded.ps1"
        . "${scriptsDir}\shared\office\office_app.ps1"
        . "${scriptsDir}\tebunko\indexer\extract_office.ps1"
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        [void](useProductCore)
        if (-not ("TebunkoNativeXlsxTestNative" -as [type])) {
            Add-Type -Namespace "" -Name TebunkoNativeXlsxTestNative -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
        }
        # 自分で Excel を起こして getApp の代わりに渡す（終わりに起こした Process だけを止める）
        $excelApp = New-Object -ComObject Excel.Application
        $excelProcessId = [uint32]0
        [void][TebunkoNativeXlsxTestNative]::GetWindowThreadProcessId([IntPtr]$excelApp.Hwnd, [ref]$excelProcessId)
        $excelProcess = [System.Diagnostics.Process]::GetProcessById([int]$excelProcessId)
        $excelApp.Visible = $false
        $excelApp.DisplayAlerts = $false
        $excelApp.AutomationSecurity = 3
        Mock getApp { $excelApp } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}
        $tmpDir = Join-Path $TestDrive "tmp"
        $sourceDir = Join-Path $TestDrive "source"
        [System.IO.Directory]::CreateDirectory($sourceDir) | Out-Null
    }

    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
        try {
            $excelApp.Quit()
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excelApp)
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            if (-not $excelProcess.WaitForExit(15000)) {
                stopStartedProcess $excelProcess
            }
        }
    }

    BeforeEach {
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "<name>" -TestCases $officeCases {
        param ($path)
        # 製品と同じく、地域の設定は今の PC のもの（Excel も同じ設定で書く）
        $result = readNativeXlsx (getNativeCore) $path $zipPartMaxBytes $zipTotalMaxBytes $xmlMaxDepth
        if (!$result.Done) {
            Set-ItResult -Skipped -Because "C# は読まずに Excel に回す（$($result.Reason)）"
            return
        }
        $source = Join-Path $sourceDir ([System.IO.Path]::GetFileName($path))
        Copy-Item -LiteralPath $path -Destination $source -Force
        [void](extractWorkbook $source)
        # 図形・コメントなどの場所（名前の末尾が [shape] などのファイル）は、セルの外（図形などの読み手の比べで確かめる）
        $answers = @{}
        foreach ($file in @(Get-ChildItem -LiteralPath $tmpDir -File | Where-Object { $_.Name -notmatch '\[[a-z_0-9]+\]\.tsv$' })) {
            $answers[$file.Name] = ([System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)) -replace "`r`n$", ""
        }
        $actual = @{}
        foreach ($sheet in $result.Sheets) { $actual[(toIndexFileName $sheet.Name)] = $sheet.Text }
        (@($actual.Keys | Sort-Object) -join "|") | Should -Be (@($answers.Keys | Sort-Object) -join "|")
        $differences = foreach ($name in $answers.Keys) {
            $difference = getXlsxFirstDifference $answers[$name] $actual[$name]
            if ($difference) { "${name}: $difference" }
        }
        if ($result.ForeignCalc -or $result.VolatileCells -gt 0) {
            # 揮発性の関数・Excel 以外の道具が作ったブックは、保存された値で読む決まり（違いうる例外）
            if ($differences) { Set-ItResult -Inconclusive -Because "保存された値で読む例外: $(@($differences)[0])" }
            return
        }
        (@($differences) -join "`n") | Should -Be ""
    }
}
