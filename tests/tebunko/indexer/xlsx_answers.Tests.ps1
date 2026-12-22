# .xlsx の試験ブックと Excel の答え（tests\testdata\xlsx_answers\）のテスト。どのブックにどの答えがあるか・Range.Find で当たらないと分かっている
# セルはどれかは、期待の表 tests\testdata\xlsx_answers\manifest.tsv から取る（冊数をここに書き写さない）。
# 合成の試験ブックの山（corpus/。tebunko-perfdata に置く）は、tools\fetch_xlsx_corpus.ps1 で取ってきたものを読む。無ければ、手元では
# corpus/ のブックを飛ばし（知らせを 1 行出す）、CI では「山を取ってある」の It が失敗する（tests\helpers\xlsx_manifest.ps1 の assertXlsxCorpus）。
#   Io の Describe … 試験ブックと答えがそろっていること（CI で毎回流す）。置き場（tebunko と合成の山）ごとに、ブック・答えのフォルダと表が 1 対 1。
#   Office の Describe … 試験ブックを製品の Excel の道（extractWorkbook。Local を付けた Excel のテキスト保存 → formatTsv）で読み、
#     答え（local\）と同じ字になること。答え（local\）の字で Excel の検索（Range.Find）をすると、同じセルに当たること
#     （当たらないセルは、理由の分かるものだけ）。Excel の入った機械で
#     `.\tests\run.ps1 -Tag Office -Path tests\tebunko\indexer\xlsx_answers.Tests.ps1`。
#     Range.Find は既定で一部のブックだけ（下の localCases）。全部は環境変数 TEBUNKO_XLSX_FIND_ALL=1 を付けて流す（約 2 時間）。
# 答えの作り直しは tests\testdata\README.md の「Excel の答え」。
BeforeDiscovery {
    $answersDir = "$PSScriptRoot\..\..\testdata\xlsx_answers"
    . "$PSScriptRoot\..\..\helpers\xlsx_manifest.ps1"
    # 合成の試験ブックの山が無ければ、corpus/ の行を除く（無いことは「山を取ってある」の It が知らせる）
    $manifest = @(selectXlsxRows (readXlsxManifest $answersDir) (getXlsxCorpusState))
    # 答えのある試験ブック（kinds は、ある答えの種類。root はブックと答えのある置き場）
    $bookCases = @($manifest | Where-Object { $_.Answers.Count -gt 0 } | ForEach-Object { @{ book = $_.Name; path = $_.Book; root = $_.Root; kinds = $_.Answers; findMiss = $_.FindMiss } })
    $pathCases = @($bookCases | Where-Object { $_.kinds -contains "local" })
    # findmiss が * のブック（Local:=True のテキスト保存と画面の表示が、暦・言語の名前でわざと違うもの）は、Range.Find で確かめない。
    # Range.Find はブックごとに Excel を起こし直すので、全部で約 2 時間かかる。既定では、前からある試験ブック（maker が legacy）と、
    # 当たらないセル（findmiss）を持つブックと、合成のブックの軸の群の代表だけを確かめる。全部を確かめるときは、
    # 環境変数 TEBUNKO_XLSX_FIND_ALL を 1 にして流す
    $findAll = $env:TEBUNKO_XLSX_FIND_ALL -eq "1"
    $findable = @($manifest | Where-Object { $_.Answers -contains "local" -and $_.FindMiss -notcontains "*" })
    # 群の代表: dims の 1 つ目の ID の群（先頭の語）ごとに、名前がその群の語で始まるブック（val の群なら val_*）の manifest の順で最初の 1 冊。
    # 無ければ、その群の最初の 1 冊
    $representatives = @{}
    foreach ($row in @($findable | Where-Object { $_.Maker -ne "legacy" -and @($_.Dims).Count -gt 0 })) {
        $group = ($row.Dims[0] -split "\.")[0]
        $prefixed = $row.Name.StartsWith("${group}_")
        if (-not $representatives.ContainsKey($group) -or ($prefixed -and -not $representatives[$group].Prefixed)) {
            $representatives[$group] = @{ Name = $row.Name; Prefixed = $prefixed }
        }
    }
    $chosen = @($representatives.Values | ForEach-Object { $_.Name })
    $localCases = @($findable | Where-Object { $findAll -or $_.Maker -eq "legacy" -or @($_.FindMiss).Count -gt 0 -or $chosen -contains $_.Name } |
            ForEach-Object { @{ book = $_.Name; path = $_.Book; root = $_.Root; kinds = $_.Answers; findMiss = $_.FindMiss } })
    # 個人の情報の確かめは、答えの無いブックも含めて全部
    $allCases = @($manifest | ForEach-Object { @{ book = $_.Name; path = $_.Book; root = $_.Root } })
    # 置き場（tebunko と合成の山）ごとの、答えのあるブック（name → ある答えの種類）
    $placeCases = @(foreach ($place in @(getXlsxPlaces $manifest)) {
            $answers = @{}
            foreach ($row in $place.Rows) { $answers[$row.Name] = @($row.Answers) }
            @{ place = $place.Place; dir = $place.Dir; answers = $answers }
        })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "$PSScriptRoot\..\..\helpers\process.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"
    . "${scriptsDir}\shared\office\office_embedded.ps1"
    . "${scriptsDir}\shared\office\office_app.ps1"
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"
    . "$PSScriptRoot\..\..\helpers\xlsx_manifest.ps1"
    . "${testDataDir}\xlsx_answers_lib.ps1"

    function getAnswerNames {
        # 答えのフォルダ（<置き場>\<種類>\<ブック>）にあるシート名（<シート名>.tsv の名前の部分を、製品のインデックスのファイル名の符号化から
        # 戻したもの）を名前の順で返す。中身のあるシートが 1 つも無いブックは、答えのフォルダが無い
        param ([string]$kind, [string]$book, [string]$root)
        $dir = Join-Path $root "$kind\$book"
        if (-not (Test-Path -LiteralPath $dir)) { return @() }
        return @(Get-ChildItem -LiteralPath $dir -Filter *.tsv | ForEach-Object { decodeIndexPlace $_.BaseName } | Sort-Object)
    }

    function testAllowedExternalTarget {
        # 外を指す関係で、コミットしてよい先（tools\check_commit.ps1 と同じ: 例示用のドメインの URL・mailto・相対パス・C:\Users\test の下）
        param ([string]$target)
        if ($target -match '^(https?)://([^/:]+)' ) { return $Matches[2] -match '(^|\.)example\.(com|org|net)$' }
        if ($target -match '^mailto:[^@]+@(.+)$') { return $Matches[1] -match '(^|\.)example\.(com|org|net)$' }
        if ($target -match '^[A-Za-z][A-Za-z0-9+.-]+:' -and $target -notmatch '^[A-Za-z]:') { return $false }
        if ($target -match '^([A-Za-z]:|\\\\|/)') { return $target.StartsWith("C:\Users\test\") -or $target.StartsWith("/Users/test/") }
        return $true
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
            # 保護したシートは行と列の表示を変えられない（保護したまま確かめる）
            if ($sheet.ProtectContents) { return }
            $rows.Hidden = $false
            $columns.Hidden = $false
            # 使用範囲がとても広いシート（XFD 列までのまばらなシートなど）は、列の自動調整で Excel のメモリが数 GB に膨らむので調整しない
            # （そのようなシートの字は短く、既定の列幅で表示できる）
            if ([double]$used.Rows.Count * [double]$used.Columns.Count -le 1000000) { [void]$columns.AutoFit() }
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
    It "合成の試験ブックの山（tebunko-perfdata の xlsx_answers）を取ってある（無い手元では corpus/ のブックを飛ばす）" {
        assertXlsxCorpus
    }

    It "<book> は、manifest にある答え（<kinds>）が同じシートである" -TestCases $bookCases {
        param ($book, $root, $kinds)
        $first = @(getAnswerNames $kinds[0] $book $root)
        foreach ($kind in $kinds) { (@(getAnswerNames $kind $book $root) -join "|") | Should -Be ($first -join "|") -Because $kind }
    }

    It "置き場（<place>）の save\・local\・display\ のフォルダは、manifest でその答えがあるブックのものだけで、その答えがあるブックには必ずある" -TestCases $placeCases {
        param ($dir, $answers)
        # 中身のあるシートが無いブック（Excel が答えを書かない）は、manifest の answers を - にする
        foreach ($kind in @("save", "local", "display")) {
            $listed = @($answers.Keys | Where-Object { $answers[$_] -contains $kind })
            $folders = @(if (Test-Path -LiteralPath "$dir\$kind") { Get-ChildItem -LiteralPath "$dir\$kind" -Directory | ForEach-Object { $_.Name } })
            (@($folders | Where-Object { $listed -notcontains $_ }) -join "|") | Should -Be "" -Because "$kind の余分なフォルダ"
            (@($listed | Where-Object { $folders -notcontains $_ }) -join "|") | Should -Be "" -Because "$kind の足りないフォルダ"
        }
    }

    It "答えのファイル名は、シート名を製品のインデックスのファイル名（toIndexFileName）と同じ決まりで符号化したもの" {
        foreach ($name in @("a_b", 'x"y', "a<b>c|d", "100%", "普通の名前", "#値")) { getAnswerFileName $name | Should -BeExactly (toIndexFileName $name) -Because $name }
    }

    It "<book> に、作成者名・保存先のパス・プリンター名・外部へのリンクが残っていない" -TestCases $allCases {
        param ($path, $root)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $problems = New-Object System.Collections.Generic.List[string]
        $zip = [System.IO.Compression.ZipFile]::OpenRead((Join-Path $root $path))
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
                foreach ($m in [regex]::Matches($text, '<Relationship [^>]*TargetMode="External"[^>]*>')) {
                    $target = if ($m.Value -match 'Target="([^"]*)"') { [System.Net.WebUtility]::HtmlDecode($Matches[1]) } else { "" }
                    if (!(testAllowedExternalTarget $target)) { $problems.Add("${name}: 外部へのリンク") }
                }
            }
        } finally {
            $zip.Dispose()
        }
        ($problems -join ", ") | Should -Be ""
    }

    It "置き場（<place>）の答えは、製品の書く TSV と同じ形（BOM 付き UTF-8、末尾が CRLF）" -TestCases $placeCases {
        param ($dir)
        $bad = foreach ($file in @(Get-ChildItem -LiteralPath $dir -Recurse -Filter *.tsv)) {
            $bytes = [System.IO.File]::ReadAllBytes($file.FullName)
            $bom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
            $crlf = $bytes.Length -ge 2 -and $bytes[-2] -eq 13 -and $bytes[-1] -eq 10
            if (-not ($bom -and $crlf)) { $file.FullName.Substring($dir.Length) }
        }
        (@($bad) -join ", ") | Should -Be ""
    }
}

Describe "試験ブックを製品の Excel の道で読むと、Excel の答え（local）と同じ字になる" -Tag Office {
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

    It "<book>" -TestCases $pathCases {
        param ($book, $path, $root)
        $source = Join-Path $sourceDir ([System.IO.Path]::GetFileName($path))
        Copy-Item -LiteralPath (Join-Path $root $path) -Destination $source -Force
        [void](extractWorkbook $source)

        $names = @(getAnswerNames "local" $book $root)
        $expectedFiles = @($names | ForEach-Object { toIndexFileName $_ } | Sort-Object)
        # 図形・コメントなどの場所（名前の末尾が [shape] などのファイル）は、Excel の答えの外（6-3 の読み手の比べで確かめる）
        $sheetFiles = @(Get-ChildItem -LiteralPath $tmpDir -File | Where-Object { $_.Name -notmatch '\[[a-z_0-9]+\]\.tsv$' } | ForEach-Object { $_.Name } | Sort-Object)
        ($sheetFiles -join "|") | Should -Be ($expectedFiles -join "|")

        $differences = foreach ($name in $names) {
            $expected = [System.IO.File]::ReadAllText((Join-Path $root "local\$book\$(getAnswerFileName $name)"))
            $actual = [System.IO.File]::ReadAllText((Join-Path $tmpDir (toIndexFileName $name)))
            $difference = getFirstDifference $expected $actual
            if ($difference -ne "") { "${name}: $difference" }
        }
        (@($differences) -join "`n") | Should -Be ""
    }
}

Describe "答え（local）の字で Excel の検索（Range.Find）をすると、同じセルに当たる" -Tag Office {
    BeforeAll {
        # Excel はブックごとに起こし直す（1 本で全部のブックを開くと、手動計算のブックの計算の方法が次のブックに持ち越され、Excel のメモリも膨らむ）
        $sourceDir = Join-Path $TestDrive "find"
        [System.IO.Directory]::CreateDirectory($sourceDir) | Out-Null
        # 当たらないと分かっているセルは、manifest の findmiss（<シート>!<セル>。理由は manifest の説明）。
        # 表に無いセルが当たらなければ失敗し、表にあるセルが当たるようになっても失敗する（表が古くならないように）。
        # 例: わざと違う保存値（テキスト保存は計算し直した字、Range.Find は保存値）・表示形式を変える条件付き書式（テキスト保存は効かせない）・
        # セルの中の CR（本文では改行と同じ文字にそろえる）・結合で隠れたセルの値（テキスト保存は書き、Range.Find は当たらない）。
        # セルによらない理由は getFindMissReason にある

        function getFindMissReason {
            # セルによらない、当たらない理由。無ければ空文字
            param ($cell, [string]$text)
            # 日付にできない値など、表示できない値は列幅の数だけの # になる（Range.Text も # だけ）
            if ($text -match '^#+$') { return "表示できない値" }
            # 書式の * の埋めは、列幅に合わせて文字を繰り返す（テキスト保存は埋めず、Range.Find は埋めた字で探す）
            $format = ([string]$cell.NumberFormat) -replace '"[^"]*"|\\.', ''
            if ($format -match '\*') { return "* の埋め" }
            # 暦の指定（[$-<数字の形><暦><言語>] の暦が西暦（00・01・02・09〜0C）でない・B1・B2）のある日付は、テキスト保存は西暦、画面（Range.Find）はその暦で出す
            if ($format -match '\[\$-([0-9A-Fa-f]{5,8})\]' -and @(0, 1, 2, 9, 10, 11, 12) -notcontains [int](([Convert]::ToInt64($Matches[1], 16) -shr 16) -band 0xFF)) { return "暦の指定" }
            if ($format -cmatch '(^|[^A-Za-z])B[12]') { return "暦の指定" }
            # 仏暦の年（b・bb・bbbb）も、テキスト保存は西暦、画面は仏暦
            if (($format -replace '\[[^\]]*\]', '') -cmatch 'b') { return "暦の指定" }
            return ""
        }
    }

    It "<book>" -TestCases $localCases {
        param ($book, $path, $root, $findMiss)
        $knownMisses = @{}
        foreach ($cell in $findMiss) { $knownMisses["$book/$cell"] = $true }
        $source = Join-Path $sourceDir ([System.IO.Path]::GetFileName($path))
        Copy-Item -LiteralPath (Join-Path $root $path) -Destination $source -Force
        $excel = startTestExcel
        $unexplained = New-Object System.Collections.Generic.List[string]
        $missedKnown = New-Object System.Collections.Generic.List[string]
        try {
            # 読み取り専用・リンク更新なし（製品の extractWorkbook と同じ開き方）
            $wb = $excel.App.Workbooks.Open($source, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
            try {
                foreach ($name in @(getAnswerNames "local" $book $root)) {
                    $sheet = $wb.Worksheets.Item($name)
                    try {
                        showAllCells $sheet
                        $lines = [System.IO.File]::ReadAllText((Join-Path $root "local\$book\$(getAnswerFileName $name)")).TrimEnd("`r", "`n") -split "`r`n"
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
        } finally {
            stopTestExcel $excel
        }
        ($unexplained -join "`n") | Should -Be "" -Because "理由の分からない、Range.Find で当たらないセル"
        $expectedKnown = @($knownMisses.Keys | Where-Object { $_.StartsWith("$book/") } | Sort-Object)
        (@($missedKnown | Sort-Object) -join "|") | Should -Be ($expectedKnown -join "|") -Because "当たらないと分かっているセルの表"
    }
}
