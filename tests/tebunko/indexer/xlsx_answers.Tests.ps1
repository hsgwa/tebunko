# .xlsx の試験ブックと Excel の答え（tests\testdata\xlsx_answers\）のテスト。
#   Io の Describe … 試験ブックと答えがそろっていること（CI で毎回流す）。
#   Office の Describe … 試験ブックを今の製品の経路（extractWorkbook。Excel のテキスト保存 → formatTsv）で読み、
#     答え（save\）と同じ字になること。Excel の入った機械で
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
}

Describe "試験ブックと Excel の答えがそろっている" -Tag Io {
    It "<book> は、今の製品の経路の答え（save）と画面の表示の答え（display）が同じシートである" -TestCases $bookCases {
        $save = @(getAnswerNames "save" $book)
        $save.Count | Should -BeGreaterThan 0
        ($save -join "|") | Should -Be (@(getAnswerNames "display" $book) -join "|")
    }

    It "save\・display\ のフォルダは、試験ブックと 1 対 1 に対応する" {
        $bookNames = @(Get-ChildItem -LiteralPath "$answersDir\books" -Filter *.xlsx | ForEach-Object { $_.BaseName } | Sort-Object)
        foreach ($kind in @("save", "display")) {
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
        if (-not ("TebunkoXlsxAnswersTestNative" -as [type])) {
            Add-Type -Namespace "" -Name TebunkoXlsxAnswersTestNative -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
        }
        # 自分で Excel を起こして getApp の代わりに渡す（製品の Office の見張り・後始末とは切り離し、終わりに起こした Process だけを止める）
        $excelApp = New-Object -ComObject Excel.Application
        $excelProcessId = [uint32]0
        [void][TebunkoXlsxAnswersTestNative]::GetWindowThreadProcessId([IntPtr]$excelApp.Hwnd, [ref]$excelProcessId)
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
