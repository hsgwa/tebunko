# 影の運転の道具（tools\compare_xlsx_paths.ps1）のテスト。
#   Unit   … 理由・時間の項目の作り方、セルごとの比べ方、記録の書き読み
#   Io     … 今の道（Excel）を試験ブックの答え（tests\testdata\xlsx_answers\local。Excel の道の字）に差し替えて回す。C# の部品（DLL）のある run だけ。
#            冊数と Excel に回す理由が、試験ブックの期待の表（manifest.tsv。C# のブックの読み手のテスト native_xlsx.Tests.ps1 と同じ表）から
#            数えたものと同じこと・字の違いの数え方・続きから回せること・記録にセルの値・シート名・ファイル名・書式コードの中身・パスが入らないこと。
#            合成の試験ブックの山（corpus/。tools\fetch_xlsx_corpus.ps1 で取ってくる）が無い手元では、前からある試験ブックだけで回す
#            （「山を取ってある」の It が知らせる。CI では失敗）
#   Office … 今の道を本物の Excel で回し、試験ブックで字の不一致が 0（Excel と DLL のある機械で
#            `.\tests\run.ps1 -Tag Office -Path tests\tools\compare_xlsx_paths.Tests.ps1`）
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\..\..\tools\compare_xlsx_paths.ps1"
    . "$PSScriptRoot\..\helpers\xlsx_manifest.ps1"
    $script:answersDir = "${testDataDir}\xlsx_answers"
    # 回す試験ブック（manifest の行）。システムの長い日付のブック（pclocale）は、読めるかが PC の地域の設定で変わるので外す。
    # 今の道を答えに差し替えるので、C# が読むブックは local\ の答えのあるものだけ（揮発性の関数のブックは答えが無い）。
    # 合成の試験ブックの山が無ければ、corpus/ の行を除く
    $script:shadowRows = @(selectXlsxRows (readXlsxManifest $answersDir) (getXlsxCorpusState) |
            Where-Object { $_.Flags -notcontains "pclocale" -and ($_.Expect -eq "reroute" -or $_.Answers -contains "local") })
    # ブックの名前（答えのフォルダの名前）→ ブックと答えのある置き場
    $script:bookRoots = @{}
    foreach ($row in $shadowRows) { $bookRoots[$row.Name] = $row.Root }

    # 回す試験ブックを 1 つのフォルダに写す
    function script:newTestBooks {
        $dir = Join-Path $TestDrive ("books_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        [void][System.IO.Directory]::CreateDirectory($dir)
        foreach ($row in $shadowRows) { Copy-Item -LiteralPath (Join-Path $row.Root $row.Book) -Destination $dir }
        return $dir
    }

    # 今の道の代わりに、答え（<置き場>\local\<ブック>\<インデックスのファイル名>）をインデックスのファイル名 → 中身で返す。中身のあるシートが無いブックは空
    function script:readAnswerTexts([string]$bookPath) {
        $texts = @{}
        $name = [System.IO.Path]::GetFileNameWithoutExtension($bookPath)
        $root = $(if ($bookRoots.ContainsKey($name)) { $bookRoots[$name] } else { $answersDir })
        $dir = Join-Path $root "local\$name"
        if (!(Test-Path -LiteralPath $dir)) { return $texts }
        foreach ($file in @(Get-ChildItem -LiteralPath $dir -Filter *.tsv)) {
            $texts[$file.Name] = ([System.IO.File]::ReadAllText($file.FullName, [System.Text.Encoding]::UTF8)) -replace "`r`n$", ""
        }
        return $texts
    }

    # 答えの地域の設定（日本語）で回す（C# の道は、システムの長い日付・時刻の形と地域の名前を今のカルチャから取り、ja-JP でなければ読まない）
    function script:invokeWithAnswerCulture([scriptblock]$block) {
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        try {
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new("ja-JP", $false)
            return (& $block)
        } finally {
            $thread.CurrentCulture = $saved
        }
    }

    # 記録の TSV を、項目 → @{ ブック; セル }（時間の行を除く）で返す
    function script:readRecordCounts([string]$path) {
        $counts = @{}
        foreach ($line in @([System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8) | Select-Object -Skip 1)) {
            $fields = $line -split "`t"
            if ($fields[0] -like "時間:*") { continue }
            $counts[$fields[0]] = @{ ブック = [long]$fields[1]; セル = [long]$fields[2] }
        }
        return $counts
    }

    # manifest から数えた、試験ブックが Excel に回る理由の項目と冊数（理由の末尾の * は例外の文言なので、型の名前だけの項目になる）
    $script:expectedReroutes = @{}
    foreach ($row in @($shadowRows | Where-Object { $_.Expect -eq "reroute" })) {
        $item = getShadowRerouteItem ($row.Reason.TrimEnd("*") + $(if ($row.Reason.EndsWith("*")) { "x" } else { "" }))
        $expectedReroutes[$item] = 1 + $(if ($expectedReroutes.ContainsKey($item)) { $expectedReroutes[$item] } else { 0 })
    }
    $script:expectedRead = @($shadowRows | Where-Object { $_.Expect -eq "read" }).Count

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
}

Describe "compare_xlsx_paths.ps1 の部品" -Tag Unit {
    It "Excel に回す理由「<reason>」は、記録では「<item>」" -TestCases @(
        @{ reason = "not-zip"; item = "Excel に回す:not-zip" }
        @{ reason = "size: total"; item = "Excel に回す:size: total" }
        @{ reason = "size: text"; item = "Excel に回す:size: text" }
        @{ reason = "locale: en-US"; item = "Excel に回す:locale: en-US" }
        @{ reason = "locale: "; item = "Excel に回す:locale: (その他)" }
        @{ reason = "unsupported-format: system:F800"; item = "Excel に回す:unsupported-format: system:F800" }
        @{ reason = "sheet-type: xlMacrosheet"; item = "Excel に回す:sheet-type: xlMacrosheet" }
        @{ reason = "cell-type: 山田"; item = "Excel に回す:cell-type: (その他)" }
        @{ reason = "cell-type: a b"; item = "Excel に回す:cell-type: (その他)" }
        @{ reason = "XmlException: 'あ' is an unexpected token. Line 1, position 2."; item = "Excel に回す:XmlException" }
        @{ reason = "山田Exception: 中身"; item = "Excel に回す:(その他)" }
        @{ reason = "何か新しい理由"; item = "Excel に回す:(その他)" }
    ) {
        param ($reason, $item)
        getShadowRerouteItem $reason | Should -BeExactly $item
    }

    It "<ms> ミリ秒は「<item>」に数える" -TestCases @(
        @{ ms = 0; item = "時間:今の道:00050 ms まで" }
        @{ ms = 50; item = "時間:今の道:00050 ms まで" }
        @{ ms = 50.5; item = "時間:今の道:00100 ms まで" }
        @{ ms = 1660; item = "時間:今の道:02000 ms まで" }
        @{ ms = 30001; item = "時間:今の道:30000 ms を超える" }
    ) {
        param ($ms, $item)
        getShadowTimeItem "今の道" $ms | Should -BeExactly $item
    }

    It "セルごとに比べる: <label>" -TestCases @(
        @{ label = "同じ"; expected = "a`tb`r`n`r`nc"; actual = "a`tb`r`n`r`nc"; cells = 3; mismatches = @() }
        @{ label = "1 つ違う"; expected = "a`tb`r`nc"; actual = "a`tx`r`nc"; cells = 3; mismatches = @("1,2") }
        @{ label = "片方にだけ行がある"; expected = "a"; actual = "a`r`n`tz"; cells = 2; mismatches = @("2,2") }
        @{ label = "囲みの中のタブは区切りにしない"; expected = "`"a`tb`"`tc"; actual = "`"a`tb`"`tc"; cells = 2; mismatches = @() }
        @{ label = "大文字と小文字を区別する"; expected = "TRUE"; actual = "True"; cells = 1; mismatches = @("1,1") }
    ) {
        param ($expected, $actual, $cells, $mismatches)
        $result = compareSheetTexts $expected $actual
        $result.Cells | Should -Be $cells
        @($result.Mismatches) | Should -Be $mismatches
    }

    It "記録は書いた数をそのまま読める（続きから回すため）" {
        $path = Join-Path $TestDrive "record.tsv"
        $total = @{ "全体:ブック" = @{ Books = [long]3; Cells = [long]0; Ms = [long]0 }; "全体:比べたセル" = @{ Books = [long]2; Cells = [long]12345678901; Ms = [long]7 } }
        writeShadowRecord $path $total 10 3
        writeShadowRecord $path $total 10 3
        $record = readShadowRecord $path
        $record.Target | Should -Be 10
        $record.Done | Should -Be 3
        $record.Total["全体:比べたセル"].Cells | Should -Be 12345678901
        $record.Total["全体:ブック"].Books | Should -Be 3
        Test-Path -LiteralPath "$path.tmp" | Should -BeFalse
    }

    It "影の運転の記録でないファイルは続きに使わない" {
        $path = Join-Path $TestDrive "other.tsv"
        [System.IO.File]::WriteAllText($path, "a`tb")
        { readShadowRecord $path } | Should -Throw "*影の運転の記録ではありません*"
    }
}

Describe "compare_xlsx_paths.ps1 で今の道を答えに差し替えて回す（DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        $script:books = newTestBooks
        Mock readCurrentPath { readAnswerTexts $bookPath }
        $script:fullOut = Join-Path $TestDrive "full.tsv"
        [void](invokeWithAnswerCulture { invokeShadowRun @($books) $fullOut $true 0 })
        $script:full = readRecordCounts $fullOut
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "合成の試験ブックの山（tebunko-perfdata の xlsx_answers）を取ってある（無い手元では corpus/ のブックを飛ばす）" {
        assertXlsxCorpus
    }

    It "試験ブック全部で、字の不一致が 0（Excel 以外の道具が作ったブックの数式は例外に数える）" {
        $full["全体:ブック"].ブック | Should -Be $shadowRows.Count
        $full["全体:C# で読んだブック"].ブック | Should -Be $expectedRead
        $full["全体:比べたブック"].ブック | Should -Be $expectedRead
        $full.ContainsKey("全体:不一致のセル") | Should -BeFalse
        $full.ContainsKey("不一致:シートの有無") | Should -BeFalse
        @($full.Keys | Where-Object { $_ -like "今の道:*" -or $_ -like "C# の道:*" -or $_ -like "比べられない:*" }) | Should -Be @()
        $full["全体:比べたセル"].セル | Should -BeGreaterThan 1000
        $full["全体:一致したセル"].セル + $full["例外:Excel 以外の道具が作ったブックの数式"].セル | Should -Be $full["全体:比べたセル"].セル
    }

    It "Excel に回すブックの数と理由が、C# の読み手のテストと同じ" {
        $full["全体:Excel に回すブック"].ブック | Should -Be ($shadowRows.Count - $expectedRead)
        $actual = @($full.Keys | Where-Object { $_ -like "Excel に回す:*" } | Sort-Object | ForEach-Object { "$_=$($full[$_].ブック)" })
        $actual | Should -Be @($expectedReroutes.Keys | Sort-Object | ForEach-Object { "$_=$($expectedReroutes[$_])" })
    }

    It "途中で止めても、続きから回して同じ数になる。対象の数が変わったら止まり、-Restart で始め直せる" {
        $out = Join-Path $TestDrive "resume.tsv"
        [void](invokeWithAnswerCulture { invokeShadowRun @($books) $out $true 5 })
        (readShadowRecord $out).Done | Should -Be 5
        [void](invokeWithAnswerCulture { invokeShadowRun @($books) $out $false 7 })
        (readShadowRecord $out).Done | Should -Be 12
        [void](invokeWithAnswerCulture { invokeShadowRun @($books) $out $false 0 })
        $resumed = readRecordCounts $out
        (@($resumed.Keys | Sort-Object | ForEach-Object { "$_=$($resumed[$_].ブック)/$($resumed[$_].セル)" }) -join "`n") |
            Should -Be (@($full.Keys | Sort-Object | ForEach-Object { "$_=$($full[$_].ブック)/$($full[$_].セル)" }) -join "`n")

        Copy-Item -LiteralPath (Join-Path $answersDir "reroute\system_date.xlsx") -Destination $books
        try {
            { invokeShadowRun @($books) $out $false 0 } | Should -Throw "*対象のブックの数が前の記録と違います*"
            [void](invokeWithAnswerCulture { invokeShadowRun @($books) $out $true 1 })
            (readShadowRecord $out).Target | Should -Be ($shadowRows.Count + 1)
        } finally {
            Remove-Item -LiteralPath (Join-Path $books "system_date.xlsx")
        }
    }

    It "字が違うセルを、型と書式の種類で数え、揮発性の関数・Excel 以外の道具のブックの数式は例外に数える" {
        $dir = Join-Path $TestDrive "mismatch"
        [void][System.IO.Directory]::CreateDirectory($dir)
        $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        newZip (Join-Path $dir "ずれ.xlsx") ([ordered]@{
                "xl/workbook.xml" = "<workbook ${main}><sheets><sheet name=`"S`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
                "xl/_rels/workbook.xml.rels" = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
                "xl/styles.xml" = '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts><numFmt numFmtId="164" formatCode="yyyy&quot;年&quot;m&quot;月&quot;d&quot;日&quot;"/></numFmts><cellXfs><xf numFmtId="0"/><xf numFmtId="164"/></cellXfs></styleSheet>'
                "xl/worksheets/sheet1.xml" = "<worksheet ${main}><sheetData><row r=`"1`"><c r=`"A1`" s=`"1`"><v>45658</v></c><c r=`"B1`"><v>1</v></c>" +
                    "<c r=`"C1`"><f>TODAY()</f><v>45658</v></c><c r=`"D1`"><f>1+1</f><v>2</v></c><c r=`"E1`"><v>5</v></c></row></sheetData></worksheet>"
            })
        Mock readCurrentPath { @{ (toIndexFileName "S") = "違う`t違う`t違う`t違う`t5`t余り" } }
        $out = Join-Path $TestDrive "mismatch.tsv"
        [void](invokeWithAnswerCulture { invokeShadowRun @($dir) $out $true 0 })
        $counts = readRecordCounts $out
        (@($counts.Keys | Where-Object { $_ -like "不一致:*" -or $_ -like "例外:*" -or $_ -like "全体:*セル" } | Sort-Object | ForEach-Object { "$_=$($counts[$_].セル)" }) -join "`n") | Should -Be ((@(
                "例外:Excel 以外の道具が作ったブックの数式=1"
                "例外:揮発性の関数=1"
                "全体:一致したセル=1"
                "全体:比べたセル=6"
                "全体:不一致のセル=3"
                "不一致:ユーザー定義:日付=1"
                "不一致:ユーザー定義:文字の部品=1"
                "不一致:ユーザー定義の書式=1"
                "不一致:型:数値=2"
                "不一致:型:値の無いセル=1"
                "不一致:組み込み:000=1"
            ) | Sort-Object) -join "`n")
    }

    It "記録に、セルの値・シート名・ファイル名・書式コードの中身・パスが入らない（字が全部違っても）" {
        # 今の道の字を全部変え、すべてのセルを不一致として数えさせる
        Mock readCurrentPath {
            $texts = readAnswerTexts $bookPath
            foreach ($key in @($texts.Keys)) { $texts[$key] = (@($texts[$key] -split "`r`n") | ForEach-Object { "!" + $_.Replace("`t", "`t!") }) -join "`r`n" }
            $texts
        }
        $out = Join-Path $TestDrive "secret.tsv"
        [void](invokeWithAnswerCulture { invokeShadowRun @($books) $out $true 0 })
        $lines = @([System.IO.File]::ReadAllLines($out, [System.Text.Encoding]::UTF8))
        $counts = readRecordCounts $out
        $counts["全体:不一致のセル"].セル | Should -BeGreaterThan 1000

        # 項目は決まった形だけ（ブックから来る部分は、決まった語・英数字の短い語・番号だけ）。数の列は数字だけ
        $parts = "文字の部品|システムの日付時刻|言語・通貨の指定|漢数字|条件|色|経過時間|標準|指数|時刻|和暦|曜日・月名|日付|分数|パーセント|文字\(@\)|埋め\(\*\)|空白\(_\)|通貨の記号|千単位で割る|区切り|数値だけ"
        $grammar = @(
            '^全体:(ブック|C# で読んだブック|Excel に回すブック|比べたブック|比べたセル|一致したセル|不一致のセル)$'
            '^Excel に回す:((malformed|sheet-type|cell-type|unsupported-format): ([A-Za-z0-9:_.-]{1,24}|\(その他\))|[a-z: -]+|[A-Za-z]+Exception|\(その他\))$'
            '^不一致:(型:(数値|文字|真偽|エラー|値の無いセル)|数式のセル|組み込み:\d{3}|ユーザー定義の書式|シートの有無|ユーザー定義:(' + $parts + '))$'
            '^例外:(揮発性の関数|Excel 以外の道具が作ったブックの数式|揮発性の関数のあるブックの数式)$'
            '^印:(揮発性の関数のセル|Excel 以外の道具が作ったブック|条件付き書式の表示形式|図形などの読み手が要る)$'
            '^(今の道:読めない|C# の道:例外|比べられない):[A-Za-z時間切れ]+$'
            '^時間:(C# の道|今の道):\d{5} ms (まで|を超える)$'
            '^進み:(対象のブック|済みのブック)$'
        ) -join "|"
        $lines[0] | Should -BeExactly "項目`tブック`tセル`tミリ秒"
        foreach ($line in @($lines | Select-Object -Skip 1)) {
            $fields = $line -split "`t"
            $fields.Count | Should -Be 4
            $fields[0] | Should -Match $grammar
            ($fields[1..3] -join "`t") | Should -Match '^\d+\t\d+\t\d+$'
        }

        # 試験ブックの中の文字列（ファイル名・シート名・共有文字列とセルの字・書式コード）を集め、記録に無いことを確かめる。
        # 記録の決まった語（項目の語）に含まれてしまう短い語は、上の形の検査で守る
        $secrets = New-Object 'System.Collections.Generic.HashSet[string]'
        foreach ($file in @(Get-ChildItem -LiteralPath $books -Filter *.xlsx)) {
            [void]$secrets.Add($file.Name)
            [void]$secrets.Add($file.BaseName)
            $zip = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
            try {
                foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -match '^xl/(workbook|sharedStrings|styles)\.xml$' })) {
                    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
                    try { $xml = $reader.ReadToEnd() } finally { $reader.Dispose() }
                    foreach ($m in [regex]::Matches($xml, '<sheet [^>]*name="([^"]*)"|<t(?: [^>]*)?>([^<]*)</t>|formatCode="([^"]*)"')) {
                        foreach ($g in 1..3) { if ($m.Groups[$g].Success) { [void]$secrets.Add([System.Net.WebUtility]::HtmlDecode($m.Groups[$g].Value)) } }
                    }
                }
            } finally {
                $zip.Dispose()
            }
        }
        $answerDirs = @($shadowRows | ForEach-Object { Join-Path $_.Root "local" } | Sort-Object -Unique | Where-Object { Test-Path -LiteralPath $_ })
        foreach ($tsv in @(Get-ChildItem -LiteralPath $answerDirs -Recurse -Filter *.tsv)) {
            [void]$secrets.Add($tsv.BaseName)
            foreach ($line in [System.IO.File]::ReadAllLines($tsv.FullName, [System.Text.Encoding]::UTF8)) {
                foreach ($cell in @(splitTsvCells $line)) { [void]$secrets.Add($cell) }
            }
        }
        $vocabulary = ($lines | ForEach-Object { ($_ -split "`t")[0] }) -join "`n"
        $text = [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8)
        $checked = 0
        foreach ($secret in $secrets) {
            # 数字と記号だけの字・1 文字の字は、数の列や項目の語と見分けられないので外す
            if ($secret.Length -lt 2 -or $secret -notmatch '[\p{L}]') { continue }
            # 合成の試験ブックの字のうち、記録の決まった語に含まれてしまうもの（書式コードの部品 dd・ee・ge は hidden-active-sheet・sheet-type・
            # fractionlarge に、表の隅の見出し format と組み込みの番号の見出し builtin:2 は unsupported-format: builtin:23 に含まれる）も外す
            if ($vocabulary.Contains($secret) -and $secret -cmatch '^(strict|format|builtin:\d{1,3}|[a-z]{2}|[\p{IsCJKUnifiedIdeographs}\p{IsHiragana}\p{IsKatakana}・]{2,4})$') { continue }
            $checked++
            $text.Contains($secret) | Should -BeFalse -Because "「$secret」を記録に書かない"
        }
        $checked | Should -BeGreaterThan 300
        $text.Contains($books) | Should -BeFalse
        $text.Contains(".xls") | Should -BeFalse
        $text.Contains("\") | Should -BeFalse
    }
}

Describe "compare_xlsx_paths.ps1 を本物の Excel で回す（Excel と DLL のある機械）" -Tag Office -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        $script:excelBefore = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        # 今の道（Excel）と C# の道を、同じ地域の設定（この PC のもの）で回す
        # （記録のパスの変数は $out にしない。道具の引数 -Out の変数と同じ名前になり、上の BeforeAll の空の値が見える）
        $script:officeRecord = Join-Path $TestDrive "office.tsv"
        [void](invokeShadowRun @(newTestBooks) $officeRecord $true 0)
        $script:counts = readRecordCounts $officeRecord
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "試験ブック全部で、字の不一致が 0、今の道で読めないブックが 0" {
        $counts["全体:比べたブック"].ブック | Should -Be $expectedRead
        $counts.ContainsKey("全体:不一致のセル") | Should -BeFalse
        $counts.ContainsKey("不一致:シートの有無") | Should -BeFalse
        @($counts.Keys | Where-Object { $_ -like "今の道:*" -or $_ -like "C# の道:*" -or $_ -like "比べられない:*" }) | Should -Be @()
    }

    It "Excel に回すブックの数と理由が、C# の読み手のテストと同じ" {
        $actual = @($counts.Keys | Where-Object { $_ -like "Excel に回す:*" } | Sort-Object | ForEach-Object { "$_=$($counts[$_].ブック)" })
        $actual | Should -Be @($expectedReroutes.Keys | Sort-Object | ForEach-Object { "$_=$($expectedReroutes[$_])" })
    }

    It "自分で起動した Excel だけを止め、ほかの Excel は残す" {
        $after = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
        @($after | Where-Object { $excelBefore -notcontains $_ }) | Should -Be @()
        @($excelBefore | Where-Object { $after -notcontains $_ }) | Should -Be @()
    }
}
