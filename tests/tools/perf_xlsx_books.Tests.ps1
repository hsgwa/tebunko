# .xlsx の C# の読み手を本物のブックの標本で測る道具（tools\perf\measure_xlsx_books.ps1）と、そのまとめ（ingest_common.ps1 の
# getMsStats・getXlsxReadOptions・getXlsxBookReadSummary・formatXlsxBookReadMarkdown）のテスト
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\tools\perf\ingest_common.ps1"
    function script:newRow([double]$xlsx, [bool]$done = $true, [string]$reason = "", [bool]$objects = $false, $objectMs = $null, $docxMs = $null, [long]$cells = 10) {
        return @{ XlsxMs = $xlsx; Done = $done; Reason = $reason; NeedsObjectReader = $objects; ObjectMs = $objectMs; DocxMs = $docxMs; Cells = $cells }
    }
}

Describe "getMsStats（ms の統計）" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "奇数の件数は真ん中の値が中央値"; values = @(3.0, 1.0, 2.0); median = 2.0; mean = 2.0; p95 = 3.0; max = 3.0; sum = 6.0 }
        @{ name = "偶数の件数は真ん中の 2 つの平均が中央値"; values = @(4.0, 1.0, 2.0, 3.0); median = 2.5; mean = 2.5; p95 = 4.0; max = 4.0; sum = 10.0 }
        @{ name = "95 パーセンタイルは小さい方から 95% の位置の値"; values = [double[]](1..20); median = 10.5; mean = 10.5; p95 = 19.0; max = 20.0; sum = 210.0 }
    ) {
        param ($values, $median, $mean, $p95, $max, $sum)
        $s = getMsStats $values
        $s.Count | Should -Be $values.Count
        $s.Median | Should -Be $median
        $s.Mean | Should -Be $mean
        $s.P95 | Should -Be $p95
        $s.Max | Should -Be $max
        $s.Sum | Should -Be $sum
    }

    It "値が無ければ null" {
        getMsStats @() | Should -BeNullOrEmpty
    }
}

Describe "getXlsxReadOptions（測る版の readNativeXlsx に合わせて、取り込みと同じ字の型で読む引数を決める）" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "地域の設定の名前だけを受け取る版は、画面の表示の字の型で読み、名前を渡す"; parameters = @("core", "path", "dateFormat", "cultureName", "textMaxChars"); display = $true; keys = "cultureName" }
        @{ label = "字の型を選べる版は、-display も付ける"; parameters = @("core", "path", "dateFormat", "display", "cultureName"); display = $true; keys = "cultureName|display" }
        @{ label = "地域の設定の名前を受け取らない前の版は、何も足さない"; parameters = @("core", "path", "dateFormat"); display = $false; keys = "" }
    ) {
        param ($parameters, $display, $keys)
        $r = getXlsxReadOptions $parameters "ja-JP"
        $r.Display | Should -Be $display
        (@($r.Options.Keys | Sort-Object) -join "|") | Should -Be $keys
        if ($display) { $r.Options["cultureName"] | Should -Be "ja-JP" }
    }
}

Describe "getXlsxBookReadSummary（1 冊ごとの行を標本 1 つの値にまとめる）" -Tag Unit {
    It "Excel に回す冊を理由の種類ごとに数え、図形などの読み手が要る冊は C# で読めた冊だけで数える" {
        $rows = @(
            (newRow 10 -objects $true -objectMs 6 -docxMs 5 -cells 100)
            (newRow 20 -docxMs 10 -cells 50)
            (newRow 2 -done $false -reason "strict")
            (newRow 4 -done $false -reason "XmlException: 壊れている")
            (newRow 4 -done $false -reason "XmlException: 別の文言" -objects $true)
        )
        $s = getXlsxBookReadSummary $rows
        $s.Books | Should -Be 5
        $s.Done | Should -Be 2
        $s.Rerouted | Should -Be 3
        $s.RerouteRate | Should -Be 0.6
        $s.Reasons["strict"] | Should -Be 1
        $s.Reasons["XmlException"] | Should -Be 2
        $s.ObjectReaderBooks | Should -Be 1
        $s.ObjectReaderRate | Should -Be 0.2
        $s.Cells | Should -Be 150
        $s.XlsxMs.Sum | Should -Be 40
        $s.ObjectMs.Count | Should -Be 1
        # 1 冊あたりの合計は（.xlsx の読みの合計 + 図形などの読みの合計）÷ 冊数
        $s.PerBookMs | Should -Be 9.2
        # .xlsx ÷ .docx は、.docx も読んだ冊だけで比べる（(10 + 20) ÷ (5 + 10)）
        $s.XlsxToDocx | Should -Be 2
        $s.DocxMs.Mean | Should -Be 7.5
    }

    It "図形などの読み手・.docx の読みが無ければ、その値は null で、1 冊あたりの合計は .xlsx の読みだけ" {
        $s = getXlsxBookReadSummary @((newRow 3), (newRow 5))
        $s.ObjectMs | Should -BeNullOrEmpty
        $s.DocxMs | Should -BeNullOrEmpty
        $s.XlsxToDocx | Should -BeNullOrEmpty
        $s.PerBookMs | Should -Be 4
        $s.Reasons.Count | Should -Be 0
    }

    It "読んだ冊が無ければ止める" {
        { getXlsxBookReadSummary @() } | Should -Throw "*ありません*"
    }
}

Describe "formatXlsxBookReadMarkdown（Summary の節）" -Tag Unit {
    It "標本ごとに 1 行を出し、回す理由と、1 冊あたりの合計を全体の冊数に伸ばした時間を並べる" {
        $s = getXlsxBookReadSummary @(
            (newRow 30 -docxMs 15)
            (newRow 2 -done $false -reason "strict")
        )
        $md = formatXlsxBookReadMarkdown @($s) 1000
        $md | Should -Match "## \.xlsx の C# の読み手"
        $md | Should -Match ([regex]::Escape("| 2 | 1 | 1（50.0 %） | strict 1 | 0（0.0 %） |"))
        # 1 冊あたり 16 ms × 1,000 冊 = 16 秒 = 0.0044 時間
        $md | Should -Match ([regex]::Escape("| 16.00 | 15.00 | 2.00 | 0.00 時間 |"))
    }

    It "値の無い列は — にする" {
        $md = formatXlsxBookReadMarkdown @((getXlsxBookReadSummary @((newRow 3)))) 54000
        $md | Should -Match ([regex]::Escape("| — | 3.00 | — | — |"))
    }
}

Describe "measure_xlsx_books.ps1" -Tag Io {
    BeforeAll {
        $script:measure = "$PSScriptRoot\..\..\tools\perf\measure_xlsx_books.ps1"
        $script:tool = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
        $answers = "$PSScriptRoot\..\testdata\xlsx_answers"
        # 標本の形（<標本>\xlsx・<標本>\docx。フォルダに入ったブック）。.docx は 1 冊ぶんだけ置く
        $script:sample = Join-Path $TestDrive "sample-2"
        $xlsxDir = Join-Path $script:sample "xlsx\部署0\年度0"
        $docxDir = Join-Path $script:sample "docx\部署0\年度0"
        [void][System.IO.Directory]::CreateDirectory($xlsxDir)
        [void][System.IO.Directory]::CreateDirectory($docxDir)
        Copy-Item -LiteralPath "$answers\books\calc_excel.xlsx" -Destination (Join-Path $xlsxDir "資料1.xlsx")
        Copy-Item -LiteralPath "$answers\reroute\strict.xlsx" -Destination (Join-Path $xlsxDir "資料2.xlsx")
        Copy-Item -LiteralPath "$PSScriptRoot\..\testdata\office\Word\基本.docx" -Destination (Join-Path $docxDir "資料1.docx")
    }

    It "DLL があれば、標本の .xlsx を 1 冊ずつ読み、回す冊と理由・.docx との比を JSON と Markdown に書く（名前は書かない）" -Skip:(!$dllPlaced) {
        $out = Join-Path $TestDrive "out-dll"
        # 読み手は取り込みと同じ画面の表示の字の型で読み、地域の設定が ja-JP でなければ全部を Excel に回すので、ja-JP で読ませる（CI の実行機は en-US）
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:measure -Tool $script:tool -Samples $script:sample -Out $out -Culture ja-JP | Out-Null
        $LASTEXITCODE | Should -Be 0
        $r = [System.IO.File]::ReadAllText((Join-Path $out "xlsx_books.json"), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        $r.Native | Should -Be "loaded"
        $r.Display | Should -BeTrue
        $r.Culture | Should -Be "ja-JP"
        $s = @($r.Samples)[0]
        $s.Books | Should -Be 2
        $s.Done | Should -Be 1
        $s.Reasons.strict | Should -Be 1
        $s.DocxMs.Count | Should -Be 1
        $s.XlsxToDocx | Should -BeGreaterThan 0
        $text = [System.IO.File]::ReadAllText((Join-Path $out "xlsx_books.md"), [System.Text.Encoding]::UTF8) + [System.IO.File]::ReadAllText((Join-Path $out "xlsx_books.json"), [System.Text.Encoding]::UTF8)
        $text | Should -Not -Match "資料|部署"
    }

    It "DLL があっても、地域の設定が ja-JP でなく全部の冊が Excel に回るなら（<culture>）、結果を書かずに止める" -Skip:(!$dllPlaced) -TestCases @(
        @{ culture = "en-US" }
    ) {
        param ($culture)
        $out = Join-Path $TestDrive "out-$culture"
        # 子のプロセスの標準エラー（止めた理由）を、このプロセスの例外にしない
        $ErrorActionPreference = "Continue"
        $message = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:measure -Tool $script:tool -Samples $script:sample -Out $out -Culture $culture 2>&1 | Out-String)
        $LASTEXITCODE | Should -Not -Be 0
        # 止めた理由（子のプロセスの文字コードで日本語が崩れうるので、ASCII の所だけを見る）
        $message | Should -Match ([regex]::Escape("-Culture ja-JP"))
        Test-Path -LiteralPath (Join-Path $out "xlsx_books.json") | Should -BeFalse
    }

    It "DLL が無ければ、理由を出して止める" -Skip:($dllPlaced) {
        $out = Join-Path $TestDrive "out-nodll"
        # 子のプロセスの標準エラー（止めた理由）を、このプロセスの例外にしない
        $ErrorActionPreference = "Continue"
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script:measure -Tool $script:tool -Samples $script:sample -Out $out 2>&1 | Out-Null
        $LASTEXITCODE | Should -Not -Be 0
        Test-Path -LiteralPath (Join-Path $out "xlsx_books.json") | Should -BeFalse
    }
}
