# .xlsx の試験ブックと Excel の答え（tests\testdata\xlsx_answers\）のテスト。
#   Io の Describe … 試験ブックと答えがそろっていること（CI で毎回流す）。
#   Office の Describe … 試験ブックを今の製品の経路（extractWorkbook。Excel のテキスト保存 → formatTsv）で読み、
#     答え（save\）と同じ字になること。答え（local\）の字で Excel の検索（Range.Find）をすると、同じセルに当たること
#     （当たらないセルは、理由の分かるものだけ）。Excel の入った機械で
#     `.\tests\run.ps1 -Tag Office -Path tests\tebunko\indexer\xlsx_answers.Tests.ps1`。
# 答えの作り直しは tests\testdata\make_xlsx_answers.ps1（tests\testdata\README.md の「Excel の答え」）。
BeforeDiscovery {
    $answersDir = "$PSScriptRoot\..\..\testdata\xlsx_answers"
    $bookCases = @(Get-ChildItem -LiteralPath "$answersDir\books" -Filter *.xlsx | Sort-Object Name | ForEach-Object { @{ book = $_.BaseName } })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "$PSScriptRoot\..\..\helpers\process.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"
    . "${scriptsDir}\shared\office\office_embedded.ps1"
    . "${scriptsDir}\shared\office\office_app.ps1"
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"

    $answersDir = "${testDataDir}\xlsx_answers"

    function getAnswerNames {
        # 答えのフォルダにあるシート名（<シート名>.tsv の名前の部分）を名前の順で返す
        param ([string]$kind, [string]$book)
        $dir = Join-Path $answersDir "$kind\$book"
        if (-not (Test-Path -LiteralPath $dir)) { return @() }
        return @(Get-ChildItem -LiteralPath $dir -Filter *.tsv | ForEach-Object { $_.BaseName } | Sort-Object)
    }

    function getFirstDifference {
        # 2 つの文字列を行で比べ、最初に違う行を「<行>行目: 答え「…」／製品「…」」で返す。同じなら空文字
        param ([string]$expected, [string]$actual)
        if ($expected -ceq $actual) { return "" }
        $expectedLines = $expected -split "`r`n"
        $actualLines = $actual -split "`r`n"
        $count = [math]::Max($expectedLines.Count, $actualLines.Count)
        for ($i = 0; $i -lt $count; $i++) {
            $e = if ($i -lt $expectedLines.Count) { $expectedLines[$i] } else { "(無い)" }
            $a = if ($i -lt $actualLines.Count) { $actualLines[$i] } else { "(無い)" }
            if ($e -cne $a) { return "$($i + 1) 行目: 答え「$e」／製品「$a」" }
        }
        return "行の区切りが違う"
    }

    function startTestExcel {
        # 自分で Excel を起こし、COM と Process を返す（製品の Office の見張り・後始末とは切り離し、終わりに起こした Process だけを止める）
        if (-not ("TebunkoXlsxAnswersTestNative" -as [type])) {
            Add-Type -Namespace "" -Name TebunkoXlsxAnswersTestNative -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
        }
        $app = New-Object -ComObject Excel.Application
        $processId = [uint32]0
        [void][TebunkoXlsxAnswersTestNative]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$processId)
        $process = [System.Diagnostics.Process]::GetProcessById([int]$processId)
        $app.Visible = $false
        $app.DisplayAlerts = $false
        $app.AutomationSecurity = 3
        return @{ App = $app; Process = $process }
    }

    function stopTestExcel {
        param ($excel)
        try {
            $excel.App.Quit()
        } finally {
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel.App)
            [GC]::Collect()
            [GC]::WaitForPendingFinalizers()
            if (-not $excel.Process.WaitForExit(15000)) {
                stopStartedProcess $excel.Process
            }
        }
    }

    function releaseTestCom($object) {
        if ($null -ne $object) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
    }

    function showAllCells {
        # Range.Find は画面に見えている字で探し、隠れたセルには当たらない。テキスト保存は列幅・行と列の非表示に関係なく書くので、
        # 比べる前にフィルタを外し、使用範囲の行と列を表示して列幅を自動調整する（ブックは保存しない）
        param ($sheet)

        if ($sheet.FilterMode) { $sheet.ShowAllData() }
        $used = $sheet.UsedRange
        $rows = $used.EntireRow
        $columns = $used.EntireColumn
        try {
            $rows.Hidden = $false
            $columns.Hidden = $false
            [void]$columns.AutoFit()
        } finally {
            releaseTestCom $rows
            releaseTestCom $columns
            releaseTestCom $used
        }
    }

    function findCellColumns {
        # Excel の検索（Range.Find。値で探す・大文字と小文字・全角と半角を区別する）で、$row 行目から $text に当たるセルの列番号を全部返す。
        # 検索の語は 255 文字までなので、長い字は先頭の 255 文字で部分一致にする。* ? ~ は ~ を付けて文字として探す
        param ($sheet, [int]$row, [string]$text)

        $lookAt = 1   # xlWhole
        if ($text.Length -gt 255) {
            $text = $text.Substring(0, 255)
            $lookAt = 2   # xlPart
        }
        $what = [regex]::Replace($text, '[~*?]', '~$0')
        $range = $sheet.Rows($row)
        $columns = New-Object System.Collections.Generic.List[int]
        try {
            # -4163 = xlValues・1 = xlByRows・1 = xlNext
            $found = $range.Find($what, [Type]::Missing, -4163, $lookAt, 1, 1, $true, $true)
            if ($null -eq $found) { return , $columns }
            $first = $found.Address()
            do {
                $columns.Add($found.Column)
                $next = $range.FindNext($found)
                releaseTestCom $found
                $found = $next
            } while ($null -ne $found -and $found.Address() -ne $first)
            releaseTestCom $found
        } finally {
            releaseTestCom $range
        }
        return , $columns
    }
}

Describe "試験ブックと Excel の答えがそろっている" -Tag Io {
    It "<book> は、今の製品の経路の答え（save）・Local の答え（local）・画面の表示の答え（display）が同じシートである" -TestCases $bookCases {
        $save = @(getAnswerNames "save" $book)
        $save.Count | Should -BeGreaterThan 0
        ($save -join "|") | Should -Be (@(getAnswerNames "local" $book) -join "|")
        ($save -join "|") | Should -Be (@(getAnswerNames "display" $book) -join "|")
    }

    It "save\・local\・display\ のフォルダは、試験ブックと 1 対 1 に対応する" {
        $bookNames = @(Get-ChildItem -LiteralPath "$answersDir\books" -Filter *.xlsx | ForEach-Object { $_.BaseName } | Sort-Object)
        foreach ($kind in @("save", "local", "display")) {
            (@(Get-ChildItem -LiteralPath "$answersDir\$kind" -Directory | ForEach-Object { $_.Name } | Sort-Object) -join "|") | Should -Be ($bookNames -join "|") -Because $kind
        }
    }

    It "<book> に、作成者名・保存先のパス・プリンター名・外部へのリンクが残っていない" -TestCases $bookCases {
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $problems = New-Object System.Collections.Generic.List[string]
        $zip = [System.IO.Compression.ZipFile]::OpenRead((Join-Path $answersDir "books\$book.xlsx"))
        try {
            foreach ($entry in @($zip.Entries)) {
                $name = $entry.FullName
                $stream = $entry.Open()
                try {
                    $buffer = New-Object System.IO.MemoryStream
                    $stream.CopyTo($buffer)
                    $bytes = $buffer.ToArray()
                } finally {
                    $stream.Dispose()
                }
                if ($name -like "xl/printerSettings/*") {
                    # DEVMODE の先頭 64 バイトがデバイス名（UTF-16LE）
                    $device = [System.Text.Encoding]::Unicode.GetString($bytes, 0, [math]::Min(64, $bytes.Length)).TrimEnd([char]0)
                    if ($device -ne "Microsoft Print to PDF") { $problems.Add("${name}: プリンター名") }
                    continue
                }
                if ($name -notmatch '\.(xml|rels|vml)$') { continue }
                $text = [System.Text.Encoding]::UTF8.GetString($bytes)
                if ($name -like "xl/persons/*") {
                    foreach ($m in [regex]::Matches($text, 'displayName="([^"]*)"')) { if ($m.Groups[1].Value -ne "test") { $problems.Add("${name}: displayName") } }
                    foreach ($m in [regex]::Matches($text, 'userId="([^"]*)"')) { if ($m.Groups[1].Value -notmatch '^0+$') { $problems.Add("${name}: userId") } }
                }
                foreach ($m in [regex]::Matches($text, '<(dc:creator|cp:lastModifiedBy|author)>([^<]*)<')) {
                    if ($m.Groups[2].Value -ne "test" -and $m.Groups[2].Value -notmatch '^tc=\{[0-9A-Fa-f-]+\}$') { $problems.Add("${name}: $($m.Groups[1].Value)") }
                }
                foreach ($m in [regex]::Matches($text, 'absPath url="([^"]*)"')) {
                    if (-not $m.Groups[1].Value.StartsWith("C:\Users\test\")) { $problems.Add("${name}: absPath") }
                }
                if ($name -like "*.rels" -and $text -match 'TargetMode="External"') { $problems.Add("${name}: 外部へのリンク") }
            }
        } finally {
            $zip.Dispose()
        }
        ($problems -join ", ") | Should -Be ""
    }

    It "答えは製品の書く TSV と同じ形（BOM 付き UTF-8、末尾が CRLF）" {
        $bad = foreach ($file in @(Get-ChildItem -LiteralPath $answersDir -Recurse -Filter *.tsv)) {
            $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
            $bom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
            $crlf = $bytes.Length -ge 2 -and $bytes[-2] -eq 13 -and $bytes[-1] -eq 10
            if (-not ($bom -and $crlf)) { $file.FullName.Substring($answersDir.Length) }
        }
        (@($bad) -join ", ") | Should -Be ""
    }
}

Describe "試験ブックを今の製品の経路で読むと、Excel の答え（save）と同じ字になる" -Tag Office {
    BeforeAll {
        $excel = startTestExcel
        $excelApp = $excel.App
        Mock getApp { $excelApp } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}
        $tmpDir = Join-Path $TestDrive "tmp"
        $sourceDir = Join-Path $TestDrive "source"
        [System.IO.Directory]::CreateDirectory($sourceDir) | Out-Null
    }

    AfterAll {
        stopTestExcel $excel
    }

    BeforeEach {
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "<book>" -TestCases $bookCases {
        $source = Join-Path $sourceDir "$book.xlsx"
        Copy-Item -LiteralPath (Join-Path $answersDir "books\$book.xlsx") -Destination $source -Force
        [void](extractWorkbook $source)

        $names = @(getAnswerNames "save" $book)
        $expectedFiles = @($names | ForEach-Object { toIndexFileName $_ } | Sort-Object)
        # 図形・コメントなどの場所（名前の末尾が [shape] などのファイル）は、Excel の答えの外（6-3 の読み手の比べで確かめる）
        $sheetFiles = @(Get-ChildItem -LiteralPath $tmpDir -File | Where-Object { $_.Name -notmatch '\[[a-z_0-9]+\]\.tsv$' } | ForEach-Object { $_.Name } | Sort-Object)
        ($sheetFiles -join "|") | Should -Be ($expectedFiles -join "|")

        $differences = foreach ($name in $names) {
            $expected = [System.IO.File]::ReadAllText((Join-Path $answersDir "save\$book\$name.tsv"))
            $actual = [System.IO.File]::ReadAllText((Join-Path $tmpDir (toIndexFileName $name)))
            $difference = getFirstDifference $expected $actual
            if ($difference -ne "") { "${name}: $difference" }
        }
        (@($differences) -join "`n") | Should -Be ""
    }
}

Describe "答え（local）の字で Excel の検索（Range.Find）をすると、同じセルに当たる" -Tag Office {
    BeforeAll {
        $excel = startTestExcel
        $sourceDir = Join-Path $TestDrive "find"
        [System.IO.Directory]::CreateDirectory($sourceDir) | Out-Null
        # 当たらないと分かっているセル（<ブック>/<シート>!<セル>）と、その理由。ここに無いセルが当たらなければ失敗し、
        # ここにあるセルが当たるようになっても失敗する（表が古くならないように）。セルによらない理由は getFindMissReason にある
        $knownMisses = @{
            "calc_none/計算!B1" = "わざと違う保存値（テキスト保存は計算し直した字、Range.Find は保存値）"
            "calc_none/計算!C1" = "わざと違う保存値（テキスト保存は計算し直した字、Range.Find は保存値）"
            "calc_manual/計算!B1" = "わざと違う保存値（テキスト保存は計算し直した字、Range.Find は保存値）"
            "calc_manual/計算!C1" = "わざと違う保存値（テキスト保存は計算し直した字、Range.Find は保存値）"
            "cond_format/条件付き!B1" = "表示形式を変える条件付き書式（テキスト保存は効かせない）"
            "probe_layout/規則!A9" = "セルの中の CR（本文では改行と同じ文字にそろえる）"
            "probe_layout/規則!G19" = "結合で隠れたセルの値（テキスト保存は書き、Range.Find は当たらない）"
            # 数のセルの字は隣のセルにはみ出せず、列の幅は最大 255 文字分（全角は 2 文字分）なので、全角の 255・256 文字はどの列・どのシートでも収まらない
            "format_cases/書式の境目!C112" = "列の幅に収まらない数の字（漢数字の標準で桁を並べた全角の 255 文字。列の幅の上限を超えるので Range.Text は必ず # で、Range.Find は当たらない）"
            "format_cases/書式の境目!D112" = "列の幅に収まらない数の字（漢数字の標準で桁を並べた負号つきの全角の 256 文字。列の幅の上限を超えるので Range.Text は必ず # で、Range.Find は当たらない）"
        }

        function getFindMissReason {
            # セルによらない、当たらない理由。無ければ空文字
            param ($cell, [string]$text)
            # 日付にできない値など、表示できない値は列幅の数だけの # になる（Range.Text も # だけ）
            if ($text -match '^#+$') { return "表示できない値" }
            # 書式の * の埋めは、列幅に合わせて文字を繰り返す（テキスト保存は埋めず、Range.Find は埋めた字で探す）
            if (([string]$cell.NumberFormat -replace '"[^"]*"|\\.', '') -match '\*') { return "* の埋め" }
            return ""
        }
    }

    AfterAll {
        stopTestExcel $excel
    }

    It "<book>" -TestCases $bookCases {
        $source = Join-Path $sourceDir "$book.xlsx"
        Copy-Item -LiteralPath (Join-Path $answersDir "books\$book.xlsx") -Destination $source -Force
        # 読み取り専用・リンク更新なし（製品の extractWorkbook と同じ開き方）
        $wb = $excel.App.Workbooks.Open($source, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
        $unexplained = New-Object System.Collections.Generic.List[string]
        $missedKnown = New-Object System.Collections.Generic.List[string]
        try {
            foreach ($name in @(getAnswerNames "local" $book)) {
                $sheet = $wb.Worksheets.Item($name)
                try {
                    showAllCells $sheet
                    $lines = [System.IO.File]::ReadAllText((Join-Path $answersDir "local\$book\$name.tsv")).TrimEnd("`r", "`n") -split "`r`n"
                    for ($r = 0; $r -lt $lines.Count; $r++) {
                        $cells = splitTsvCells $lines[$r]
                        # 同じ行の同じ字は 1 回だけ探す（書式の総当たりのブックは、同じ字が多い）
                        $found = @{}
                        for ($c = 0; $c -lt $cells.Count; $c++) {
                            $text = $cells[$c].Replace(${cellNewLine}, "`n")
                            if ($text -eq "") { continue }
                            if (-not $found.ContainsKey($text)) { $found[$text] = findCellColumns $sheet ($r + 1) $text }
                            if ($found[$text].Contains($c + 1)) { continue }
                            $key = "$book/$name!$(toColumnName ($c + 1))$($r + 1)"
                            if ($knownMisses.ContainsKey($key)) { $missedKnown.Add($key); continue }
                            $cell = $sheet.Cells.Item($r + 1, $c + 1)
                            try {
                                $reason = getFindMissReason $cell $text
                            } finally {
                                releaseTestCom $cell
                            }
                            if ($reason -eq "") {
                                $shown = if ($text.Length -gt 20) { $text.Substring(0, 20) + "…" } else { $text }
                                $unexplained.Add("$key「$shown」")
                            }
                        }
                    }
                } finally {
                    releaseTestCom $sheet
                }
            }
        } finally {
            $wb.Close($false)
            releaseTestCom $wb
        }
        ($unexplained -join "`n") | Should -Be "" -Because "理由の分からない、Range.Find で当たらないセル"
        $expectedKnown = @($knownMisses.Keys | Where-Object { $_.StartsWith("$book/") } | Sort-Object)
        (@($missedKnown | Sort-Object) -join "|") | Should -Be ($expectedKnown -join "|") -Because "当たらないと分かっているセルの表"
    }
}
