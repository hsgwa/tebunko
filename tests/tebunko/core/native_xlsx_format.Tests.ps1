# C# の部品の .xlsx のセルの書式の再現（scripts\native\XlsxFormat.cs）が、今の取り込みの字（Excel のテキスト保存 → formatTsv）と
# 同じ字を作ることを、試験ブックと Excel の答え（tests\testdata\xlsx_answers の books\ と save\）で確かめる。
# 書式の規則の正本は C# にだけある（docs/design/structure/native.md「形式と定数の正本」の例外）。DLL が無いときの代わりは Excel なので、
# 2 つの道の字が同じことは、この表で守る。
#   matrix_number・matrix_number_1904 … 書式の総当たり（組み込み 55・ユーザー定義 147）× 数値 24（1900 年起点と 1904 年起点）
#   matrix_text … 同じ書式 × 文字 5
#   precision … 丸めの境目の値 × 書式 9
# 入力（生の値・numFmtId・formatCode・1904 年起点か）は試験ブックの ZIP から読み、答えは save\ の同じ位置のセルを使う。
# 画面の表示の字の型（頼みの Display）は、同じ試験ブックで local\（テキスト保存に Local:=True を付けた字）と比べる。
# 置き場（scripts\native）に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ流れる。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
    $bookCases = @(@("matrix_number", "matrix_number_1904", "matrix_text", "precision") | ForEach-Object { @{ book = $_ } })
    # 字の型（save = 今の字の型で作って save\ と比べる。local = 画面の表示の字の型で作って local\ と比べる）と試験ブックの組
    $kindCases = @(foreach ($kind in @("save", "local")) {
            foreach ($case in $bookCases) { @{ book = $case.book; kind = $kind } }
        })
    $cultureCases = @(foreach ($culture in @("en-US", "tr-TR", "de-DE")) {
            foreach ($case in $kindCases) { @{ book = $case.book; kind = $case.kind; culture = $culture } }
        })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    $script:answersDir = "${testDataDir}\xlsx_answers"
    # 答えを作った PC の、システムの長い日付（[$-F800]）・時刻（[$-F400]）の形（tests\testdata\README.md の「Excel の答え」）
    $script:longDateCode = 'yyyy"年"m"月"d"日"'
    $script:longTimeCode = 'h:mm:ss'

    # 今の字と同じにならない（Excel に回す）と決めている書式と値。C# は字を作らず、読めない（unsupported-format: と部品の名前）を返す。
    # 書式コード → @{ Part = 部品の名前; Values = 読めない値（空なら、その書式のすべての数値） }。
    # 読めないを返してよいのは、ここに挙げたセルだけ。挙げたセルでも、字を作ったら答えと比べる（日付にできない値の # など）
    $script:outOfRange = @{
        # [DBNum1]・[DBNum2] の日付・時刻は、部品ごとに位取りと 1 文字ずつが混ざる（規則を詰めていない）
        '[DBNum1]ggge"年"m"月"d"日"' = @{ Part = "dbnumdate"; Values = @() }
        '[DBNum1][$-411]ggge"年"m"月"d"日"' = @{ Part = "dbnumdate"; Values = @() }
        '[DBNum1]h:mm' = @{ Part = "dbnumdate"; Values = @() }
        '[DBNum2]yyyy"年"m"月"d"日"' = @{ Part = "dbnumdate"; Values = @() }
        # 分子の大きい仮分数（Excel は # で埋める。境目を詰めていない）
        '?/4' = @{ Part = "fractionlarge"; Values = @("45658.75", "2.5E+15", "1234567.891", "12345678901", "123456789012") }
        # 1E+28 を超える値の分数（整数の部分の桁が多すぎる）
        '# ?/?' = @{ Part = "fractionlarge"; Values = @("1E+100") }
    }

    # 置き場の DLL を、このランスペースで使う（DLL が無ければ $null）
    function script:useProductCore {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        return (getNativeCore)
    }

    function script:readZipText([System.IO.Compression.ZipArchive]$zip, [string]$name) {
        $reader = New-Object System.IO.StreamReader($zip.GetEntry($name).Open(), [System.Text.Encoding]::UTF8)
        try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
    }

    # 試験ブックのセル（1 枚目のシート）と、1904 年起点か。セルは @{ Row; Col; Value; IsText; Id; Code }
    function script:readBookCells([string]$book) {
        $stream = [System.IO.File]::OpenRead((Join-Path $answersDir "books\$book.xlsx"))
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            $workbook = [xml](readZipText $zip "xl/workbook.xml")
            $styles = [xml](readZipText $zip "xl/styles.xml")
            $sheet = [xml](readZipText $zip "xl/worksheets/sheet1.xml")
        } finally {
            $zip.Dispose()
            $stream.Dispose()
        }
        $pr = $workbook.workbook.SelectSingleNode("*[local-name()='workbookPr']")
        $date1904 = $null -ne $pr -and @("1", "true") -contains $pr.GetAttribute("date1904")
        $codes = @{}
        foreach ($fmt in @($styles.styleSheet.SelectNodes("*[local-name()='numFmts']/*[local-name()='numFmt']"))) {
            $codes[[int]$fmt.GetAttribute("numFmtId")] = $fmt.GetAttribute("formatCode")
        }
        $xfIds = @($styles.styleSheet.SelectNodes("*[local-name()='cellXfs']/*[local-name()='xf']") | ForEach-Object { [int]$_.GetAttribute("numFmtId") })
        $cells = New-Object System.Collections.Generic.List[object]
        foreach ($c in @($sheet.SelectNodes("//*[local-name()='c']"))) {
            if ($c.GetAttribute("r") -notmatch '^([A-Z]+)(\d+)$') { throw "セルの位置が読めない: $($c.GetAttribute('r'))" }
            $col = 0
            foreach ($ch in $Matches[1].ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
            $styleIndex = $(if ($c.GetAttribute("s")) { [int]$c.GetAttribute("s") } else { 0 })
            $id = $xfIds[$styleIndex]
            $isText = $c.GetAttribute("t") -eq "inlineStr"
            $value = $(if ($isText) { $c.SelectSingleNode("*[local-name()='is']/*[local-name()='t']").InnerText } else { $c.SelectSingleNode("*[local-name()='v']").InnerText })
            $cells.Add(@{ Row = [int]$Matches[2]; Col = $col; Value = $value; IsText = $isText; Id = $id; Code = $(if ($codes.ContainsKey($id)) { $codes[$id] } else { $null }) })
        }
        return @{ Date1904 = $date1904; Cells = $cells.ToArray() }
    }

    # 答え（<字の型>\<ブック>\ の 1 つだけの TSV。save\ か local\）を、行ごとのセルの並びにする
    function script:readAnswerRows([string]$book, [string]$kind) {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $answersDir "$kind\$book") -Filter *.tsv)
        $files.Count | Should -Be 1
        $text = [System.IO.File]::ReadAllText($files[0].FullName, [System.Text.Encoding]::UTF8)
        return , @($text -split "`r`n" | ForEach-Object { , ($_ -split "`t") })
    }

    # テキスト保存の囲み: ,・"・タブ・改行を含むセルは " で囲み、中の " は "" にする
    function script:quoteField([string]$text) {
        if ($text.IndexOfAny([char[]]@('"', "`t", "`r", "`n", ',')) -ge 0) { return '"' + $text.Replace('"', '""') + '"' }
        return $text
    }

    # 試験ブックの全セルを C# の書式の再現に通し、答えと比べる。
    # @{ Count（セルの数）; Matched（答えと同じ字の数）; Mismatches（違った「位置: 書式 / 値 → 答え／C#」の並び）;
    #    Expected（範囲の外と決めたセルで、決めた理由で読めないにした数）; Unexpected（範囲の外と決めたもの以外の「読めない」の並び） }
    # $kind は字の型（save = 今の字の型。local = 画面の表示の字の型）。同じ名前の答えと比べる
    function script:compareBook([string]$book, [string]$kind = "save") {
        $data = readBookCells $book
        $rows = readAnswerRows $book $kind
        $core = $script:core
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract
        $request.Date1904 = $data.Date1904
        $request.LongDateCode = $longDateCode
        $request.LongTimeCode = $longTimeCode
        $request.Values = [string[]]@($data.Cells | ForEach-Object { $_.Value })
        $request.IsText = [bool[]]@($data.Cells | ForEach-Object { $_.IsText })
        $request.FormatIds = [int[]]@($data.Cells | ForEach-Object { $_.Id })
        $request.FormatCodes = [string[]]@($data.Cells | ForEach-Object { $_.Code })
        $request.Display = $kind -eq "local"
        $formatter = $core.XlsxFormatter
        $result = $formatter::Format($request)

        $summary = @{ Count = $data.Cells.Count; Matched = 0; Expected = 0; Mismatches = New-Object System.Collections.Generic.List[string]; Unexpected = New-Object System.Collections.Generic.List[string] }
        for ($i = 0; $i -lt $data.Cells.Count; $i++) {
            $cell = $data.Cells[$i]
            $label = "R$($cell.Row)C$($cell.Col): 書式「$(if ($null -ne $cell.Code) { $cell.Code } else { "builtin:$($cell.Id)" })」/ 値「$($cell.Value)」"
            $range = $(if ($null -ne $cell.Code -and !$cell.IsText) { $outOfRange[$cell.Code] } else { $null })
            $out = $null -ne $range -and ($range.Values.Count -eq 0 -or $range.Values -contains $cell.Value)
            if ($null -ne $result.Reasons[$i]) {
                if ($out -and $result.Reasons[$i] -eq "unsupported-format: $($range.Part)") { $summary.Expected++ } else { $summary.Unexpected.Add("$label → 読めない（$($result.Reasons[$i])）") }
                continue
            }
            # 行末の空のセルは答えに無い（formatTsv が落とす）。1 つだけのセルの行も配列のまま扱う（$() で包むと文字列に開かれる）
            [string[]]$line = @()
            if ($cell.Row -le $rows.Count) { $line = $rows[$cell.Row - 1] }
            $expected = ""
            if ($cell.Col -le $line.Count) { $expected = $line[$cell.Col - 1] }
            $actual = quoteField $result.Texts[$i]
            if ($actual -ceq $expected) { $summary.Matched++ } else { $summary.Mismatches.Add("$label → 答え「$expected」／C#「$actual」") }
        }
        return $summary
    }
}

Describe "C# の書式の再現が、今の取り込みの字（試験ブックと Excel の答え）と同じ字を作る（DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:core = useProductCore
        # 試験ブックごとの比べた結果（地域の設定を変えないとき）
        $script:summaries = @{}
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "置き場の DLL を使い、書式の再現の口がある" {
        (getNativeCoreStatus).Reason | Should -Be "loaded"
        $script:core.XlsxFormatter | Should -Not -BeNullOrEmpty
    }

    It "試験ブック <book>（<kind>）: 全部のセルが答えと同じ字で、読めないのは範囲の外と決めたものだけ" -TestCases $kindCases {
        param ($book, $kind)
        $summary = compareBook $book $kind
        $script:summaries["$book|$kind"] = $summary
        $summary.Count | Should -BeGreaterThan 0
        ($summary.Mismatches | Select-Object -First 20) -join "`n" | Should -Be "" -Because "$($summary.Mismatches.Count) 件違う"
        ($summary.Unexpected | Select-Object -First 20) -join "`n" | Should -Be "" -Because "$($summary.Unexpected.Count) 件"
        ($summary.Matched + $summary.Expected) | Should -Be $summary.Count
    }

    It "範囲の外と決めた書式と値は、試験ブックにあって読めないを返す（読む範囲が黙って広がらない）" {
        $counts = @{}
        foreach ($book in @("matrix_number", "matrix_number_1904", "matrix_text", "precision")) {
            foreach ($kind in @("save", "local")) {
                if (!$script:summaries.ContainsKey("$book|$kind")) { $script:summaries["$book|$kind"] = compareBook $book $kind }
            }
            # 範囲の外は、字の型によらない
            $script:summaries["$book|local"].Expected | Should -Be $script:summaries["$book|save"].Expected -Because $book
            $counts[$book] = $script:summaries["$book|save"].Expected
        }
        # [DBNum1]・[DBNum2] の日付の 4 書式は、日付にできる値だけ（1900 年起点は負の 4 値と 9999 年を超える 3 値が # になるので 17 値、
        # 1904 年起点は負の値も日付になるので 21 値）。?/4 は分子が 10 万以上になる 5 値。丸めの境目は # ?/? の 1E+100 だけ
        $counts["matrix_number"] | Should -Be (4 * 17 + 5)
        $counts["matrix_number_1904"] | Should -Be (4 * 21 + 5)
        $counts["matrix_text"] | Should -Be 0
        $counts["precision"] | Should -Be 1
    }

    It "地域の設定が <culture> でも、試験ブック <book>（<kind>）の字は同じ" -TestCases $cultureCases {
        param ($book, $kind, $culture)
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        try {
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new($culture)
            $summary = compareBook $book $kind
        } finally {
            $thread.CurrentCulture = $saved
        }
        ($summary.Mismatches | Select-Object -First 5) -join "`n" | Should -Be ""
        ($summary.Unexpected | Select-Object -First 5) -join "`n" | Should -Be ""
    }

    It "地域の設定が <culture> でも、色の [] の部品は大文字と小文字を区別せずに捨てる（[WHITE]・[White]）" -TestCases @(
        @{ culture = "en-US" }
        @{ culture = "tr-TR" }
    ) {
        param ($culture)
        $core = $script:core
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract
        $request.Values = [string[]]@("1", "2", "-3")
        $request.IsText = [bool[]]@($false, $false, $false)
        $request.FormatIds = [int[]]@(164, 165, 166)
        $request.FormatCodes = [string[]]@('[WHITE]0', '[White]0.0', '0;[MAGENTA]-0')
        $formatter = $core.XlsxFormatter
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        try {
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new($culture)
            $result = $formatter::Format($request)
        } finally {
            $thread.CurrentCulture = $saved
        }
        ($result.Reasons | Where-Object { $_ }) -join "|" | Should -Be ""
        ($result.Texts -join "|") | Should -Be "1|2.0|-3"
    }

    It "確かめていない部品に当たったら、字を作らずに読めないを返す（<label>）" -TestCases @(
        @{ label = "表に無い組み込みの書式"; id = 23; code = $null; value = "1"; isText = $false; longDate = "x"; reason = "unsupported-format: builtin:23" }
        @{ label = "知らない [] の部品"; id = 164; code = '[foo]0'; value = "1"; isText = $false; longDate = "x"; reason = "unsupported-format: bracket" }
        @{ label = "システムの長い日付の形を受け取っていない"; id = 164; code = '[$-F800]dddd'; value = "1"; isText = $false; longDate = ""; reason = "unsupported-format: system:F800" }
        @{ label = "[DBNum4]"; id = 164; code = '[DBNum4]0'; value = "1"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnum" }
        @{ label = "@ が最後でない区切りにある書式の文字"; id = 164; code = '"x"@;0'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: atsection" }
        @{ label = "@ が最後でない区切りにもある書式の文字"; id = 164; code = '0;"a"@;"b"@'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: atsection" }
        @{ label = "条件付きの書式の @ の区切りの文字"; id = 164; code = '[<0]0;@'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: condat" }
        @{ label = "文字の区切りに数の桁の部品（0）"; id = 164; code = '0;0@'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: textpart" }
        @{ label = "文字の区切りに小数点と数の桁の部品"; id = 164; code = '0;0.0"x"@'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: textpart" }
        @{ label = "4 つ目の文字の区切りに百分率"; id = 164; code = '0;-0;0;@%'; value = "abc"; isText = $true; longDate = "x"; reason = "unsupported-format: textpart" }
        @{ label = "日付の書式の確かめていない言語"; id = 164; code = '[$-407]dddd'; value = "1"; isText = $false; longDate = "x"; reason = "unsupported-format: locale:407" }
        @{ label = "数でない値"; id = 0; code = $null; value = "abc"; isText = $false; longDate = "x"; reason = "FormatException:*" }
        @{ label = "暦の指定"; id = 164; code = 'B2yyyy/mm/dd'; value = "45000"; isText = $false; longDate = "x"; reason = "unsupported-format: calendar" }
        @{ label = "分母の桁に 0 のある分数"; id = 164; code = '# 0/00'; value = "1000.25"; isText = $false; longDate = "x"; reason = "unsupported-format: fractionzero" }
        @{ label = "分子の桁に 0 のある分数"; id = 164; code = '# 0/4'; value = "1.25"; isText = $false; longDate = "x"; reason = "unsupported-format: fractionzero" }
        @{ label = "分母を決めた仮分数の大きい分子"; id = 164; code = '?/2'; value = "45000"; isText = $false; longDate = "x"; reason = "unsupported-format: fractionlarge" }
        @{ label = "1 京以上の漢数字の標準"; id = 164; code = '[DBNum1]General'; value = "1E+16"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumlarge" }
        @{ label = "大きすぎる経過時間"; id = 164; code = '[s]'; value = "1E+100"; isText = $false; longDate = "x"; reason = "unsupported-format: elapsedlarge" }
        @{ label = "仏暦の年"; id = 164; code = 'bbbb/m/d'; value = "45000"; isText = $false; longDate = "x"; reason = "unsupported-format: calendar" }
        @{ label = "条件と @ のある区切りが混ざる書式の数"; id = 164; code = '[<0]0;@'; value = "-5"; isText = $false; longDate = "x"; reason = "unsupported-format: condat" }
        @{ label = "[DBNum3] の日本語の月名"; id = 164; code = '[DBNum3][$-411]mmm d ddd'; value = "45000.75"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumdate" }
        @{ label = "分母を決めた仮分数の分子が 2 万を超える"; id = 164; code = '?/2'; value = "10000.5"; isText = $false; longDate = "x"; reason = "unsupported-format: fractionlarge" }
        @{ label = "分母を決めた分数で分子が半分の近く"; id = 164; code = '# ??/100'; value = "2.675"; isText = $false; longDate = "x"; reason = "unsupported-format: fractionhalf" }
        @{ label = "条件の無い区切りが 2 つある条件付きの書式"; id = 164; code = '[=-1]"マイナス一";0;0'; value = "-0.5"; isText = $false; longDate = "x"; reason = "unsupported-format: condrest" }
        @{ label = "条件の無い区切りが条件の区切りより前にある条件付きの書式"; id = 164; code = '0;[<0]"負"0'; value = "-5"; isText = $false; longDate = "x"; reason = "unsupported-format: condrest" }
        @{ label = "漢数字の標準で桁を並べると 255 文字を超える値"; id = 164; code = '[DBNum1]General'; value = "1E-254"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumexp" }
        @{ label = "数の区切りの数字の形の指定"; id = 164; code = '[$-2000000]0'; value = "12345"; isText = $false; longDate = "x"; reason = "unsupported-format: locale:2000000" }
        @{ label = "数の区切りの数字の形の指定（タイの数字）"; id = 164; code = '[$-D07041E]#,##0'; value = "12345"; isText = $false; longDate = "x"; reason = "unsupported-format: locale:D07041E" }
        @{ label = "数の区切りのシステムの日付の指定"; id = 164; code = '[$-x-sysdate]0'; value = "45658"; isText = $false; longDate = "x"; reason = "unsupported-format: locale:X-SYSDATE" }
        @{ label = "[DBNum3] と 409 の日付"; id = 164; code = '[DBNum3][$-409]mmm d ddd'; value = "45000.75"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumdate" }
        @{ label = "漢数字と英語の言語の指定（算用数字のまま）"; id = 164; code = '[DBNum1][$-409]0'; value = "12345"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumlocale" }
        @{ label = "漢数字と中国語の言語の指定"; id = 164; code = '[DBNum2][$-804]General'; value = "12345"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumlocale" }
        @{ label = "漢数字と暦つきの日本語の言語の指定"; id = 164; code = '[DBNum1][$-1010411]0'; value = "12345"; isText = $false; longDate = "x"; reason = "unsupported-format: dbnumlocale" }
        @{ label = "絶対値で選び直して合う区切りが無い"; id = 164; code = '[<=0]0'; value = "-0.4"; isText = $false; longDate = "x"; reason = "unsupported-format: condnone" }
    ) {
        param ($id, $code, $value, $isText, $longDate, $reason)
        $core = $script:core
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract
        $request.LongDateCode = $longDate
        $request.LongTimeCode = $longDate
        $request.Values = [string[]]@($value, "1")
        $request.IsText = [bool[]]@($isText, $false)
        $request.FormatIds = [int[]]@($id, 0)
        $request.FormatCodes = [string[]]@($code, $null)
        $formatter = $core.XlsxFormatter
        $result = $formatter::Format($request)
        $result.Texts[0] | Should -BeNullOrEmpty
        $result.Reasons[0] | Should -BeLike $reason
        # ほかのセルは続けて読む
        $result.Texts[1] | Should -Be "1"
        $result.Reasons[1] | Should -BeNullOrEmpty
    }

    # 上の回す形のすぐ隣で、字が Excel と同じになる形（試験ブック format_cases の答えで確かめた字）。読む範囲が黙って狭まらない
    It "回す形の隣の形は読む（<label>）" -TestCases @(
        @{ label = "数字の形を変えない言語の指定（上の 1 バイトが 1）"; code = '[$-1010409]0'; value = "12345"; text = "12345" }
        @{ label = "数字の形を変えない言語の指定（暦だけ）"; code = '[$-1000000]0.00'; value = "12345"; text = "12345.00" }
        @{ label = "数の区切りの言語の名前（ja-JP）"; code = '[$-ja-JP]0'; value = "12345"; text = "12345" }
        @{ label = "数の区切りの言語の名前（en-US）"; code = '[$-en-US]#,##0.00'; value = "12345"; text = "12,345.00" }
        @{ label = "漢数字の標準のふつうの値"; code = '[DBNum1]General'; value = "12345"; text = "一万二千三百四十五" }
        @{ label = "漢数字の標準の小さい値（桁を並べて 255 文字まで）"; code = '[DBNum1]General'; value = "1E-10"; text = "〇.〇〇〇〇〇〇〇〇〇一" }
        @{ label = "[DBNum3] と 411 の日付"; code = '[DBNum3][$-411]yyyy/m/d'; value = "45000.75"; text = "２０２３/３/１５" }
        @{ label = "漢数字と 411 の言語の指定"; code = '[DBNum1][$-411]0'; value = "12345"; text = "一二三四五" }
        @{ label = "漢数字と ja-JP の言語の指定"; code = '[DBNum1][$-ja-JP]0'; value = "12345"; text = "一二三四五" }
        @{ label = "漢数字と通貨の記号だけの指定"; code = '[DBNum1][$¥]0'; value = "100"; text = "¥一〇〇" }
        @{ label = "条件の無い区切りが 1 つで最後にある条件付きの書式"; code = '[>-1]0.0;[Red]-0'; value = "-1"; text = "-1" }
    ) {
        param ($code, $value, $text)
        $core = $script:core
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract
        $request.LongDateCode = 'yyyy"年"m"月"d"日"'
        $request.LongTimeCode = 'h:mm:ss'
        $request.Values = [string[]]@($value)
        $request.IsText = [bool[]]@($false)
        $request.FormatIds = [int[]]@(164)
        $request.FormatCodes = [string[]]@($code)
        $formatter = $core.XlsxFormatter
        $result = $formatter::Format($request)
        $result.Reasons[0] | Should -BeNullOrEmpty
        $result.Texts[0] | Should -BeExactly $text
    }

    # 区切りが 3 つまでで @ が最後の区切りにある書式（日本語の日付と時刻の既定の書式 yyyy/m/d;@ など）の文字は、その区切りで出す
    # （Excel の答えで確かめた字。255 文字の数え方は UTF-16 の数）
    It "文字のセルを最後の @ の区切りで出す（<label>）" -TestCases @(
        @{ label = "日付の書式の文字"; code = 'yyyy/m/d;@'; value = "未定"; text = "未定" }
        @{ label = "文字を囲む 2 つ目の区切り"; code = '0;"<"@">"'; value = "abc"; text = "<abc>" }
        @{ label = "3 つ目の区切りの空の文字"; code = '0;-0;"<"@">"'; value = ""; text = "<>" }
        @{ label = "@ が 2 つの区切り"; code = '0;@@'; value = "abc"; text = "abcabc" }
        @{ label = "右から左の文字"; code = '0;"<"@">"'; value = "مرحبا"; text = "<مرحبا>" }
        @{ label = "文字の区切りの ,（文字のまま）"; code = '0;@,'; value = "abc"; text = "abc," }
        @{ label = "文字の区切りの引用符で囲んだ 0"; code = '0;@"0"'; value = "abc"; text = "abc0" }
        @{ label = "文字の区切りの円記号を付けた 0"; code = '0;@\0'; value = "abc"; text = "abc0" }
        @{ label = "@ だけの区切りの 256 文字"; code = '0;@'; value = ("a" * 256); text = ("a" * 256) }
        @{ label = "囲んで 256 文字"; code = '0;"<"@">"'; value = ("a" * 254); text = ("#" * 255) }
        @{ label = "絵文字 127 個（UTF-16 で 254）と文字で 255"; code = '0;"x"@'; value = ([char]::ConvertFromUtf32(0x1F600) * 127); text = ("x" + [char]::ConvertFromUtf32(0x1F600) * 127) }
        @{ label = "絵文字 128 個（UTF-16 で 256）と文字で 257"; code = '0;"x"@'; value = ([char]::ConvertFromUtf32(0x1F600) * 128); text = ("#" * 255) }
    ) {
        param ($code, $value, $text)
        $core = $script:core
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract
        $request.LongDateCode = 'yyyy"年"m"月"d"日"'
        $request.LongTimeCode = 'h:mm:ss'
        $request.Values = [string[]]@($value)
        $request.IsText = [bool[]]@($true)
        $request.FormatIds = [int[]]@(164)
        $request.FormatCodes = [string[]]@($code)
        $formatter = $core.XlsxFormatter
        $result = $formatter::Format($request)
        $result.Reasons[0] | Should -BeNullOrEmpty
        $result.Texts[0] | Should -BeExactly $text
    }

    It "頼みの口の版が違う・並びの数がそろっていないときは例外にする" {
        $core = $script:core
        $formatter = $core.XlsxFormatter
        $request = New-Object ($core.XlsxFormatter.Assembly.GetType("Tebunko.Native.XlsxFormatRequest"))
        $request.Contract = $core.Contract + 1
        $request.Values = [string[]]@("1")
        $request.IsText = [bool[]]@($false)
        $request.FormatIds = [int[]]@(0)
        $request.FormatCodes = [string[]]@($null)
        { $formatter::Format($request) } | Should -Throw "*口の版が違います*"
        $request.Contract = $core.Contract
        $request.IsText = [bool[]]@($false, $false)
        { $formatter::Format($request) } | Should -Throw "*数がそろっていません*"
    }
}
