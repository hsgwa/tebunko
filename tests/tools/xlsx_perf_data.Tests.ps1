# 性能の計測で使うブック（tools\perf\xlsx_data.ps1。Office を使わず ZIP から作る）が読める形になっていることと、それを測る tools\perf\measure_xlsx.ps1 が動くこと、
# 取り込みのメモリのピークを測る大きいブック（newXlsxBigBook）とその置き場を作る tools\perf\new_xlsx_big_data.ps1、それを流す perf.yml の入力 xlsx_big と段を確かめる
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\tools\perf\xlsx_data.ps1"
    . "$PSScriptRoot\..\..\scripts\tebunko\indexer\indexer_lib.ps1"
}

Describe "newXlsxPerfBook" -Tag Io {
    It "<sheets> 個の <sheet> が同じシートの部品を指し、ヘッダーとフッターを読める" -TestCases @(
        @{ sheets = 1 }
        @{ sheets = 5 }
    ) {
        $path = Join-Path $TestDrive "book$sheets.xlsx"
        newXlsxPerfBook $path $sheets 20
        $failures = New-Object System.Collections.Generic.List[string]
        $units = readXlsxObjectUnits $path $failures
        $failures.Count | Should -Be 0
        $units.Count | Should -Be $sheets
        @($units["Sheet1[ヘッダー・フッター]"]) | Should -Be @("Perf Header", "Perf Footer")
    }

    It "<name> は止める" -TestCases @(
        @{ name = "sheets が 0"; sheets = 0; rows = 1; message = "*sheets*" }
        @{ name = "rows が負"; sheets = 1; rows = -1; message = "*rows*" }
    ) {
        { newXlsxPerfBook (Join-Path $TestDrive "x.xlsx") $sheets $rows } | Should -Throw $message
    }
}

Describe "measure_xlsx.ps1" -Tag Io {
    It "小さなブックで最後まで動き、読んだ場所の数と失敗の数と段階ごとの記録を JSON に書く" {
        $script = "$PSScriptRoot\..\..\tools\perf\measure_xlsx.ps1"
        $tool = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
        $out = Join-Path $TestDrive "xlsx.json"
        & $script -Tool $tool -Work (Join-Path $TestDrive "work") -Out $out -Rows 50 -ManySheets 3 -ManyRows 20 -Repeat 2 -SampleMs 20 6>$null | Out-Null
        $r = [System.IO.File]::ReadAllText($out) | ConvertFrom-Json
        @($r.Normal).Count | Should -Be 2
        $r.Normal[0].Units | Should -Be 1
        $r.Normal[0].Lines | Should -Be 2
        $r.Many.Lines | Should -Be 6
        $r.Many.Units | Should -Be 3
        $r.Normal[0].Failures | Should -Be 0
        $r.Normal[1].Failures | Should -Be 0
        $r.Many.Failures | Should -Be 0
        $phases = @($r.Samples | ForEach-Object { $_.Phase })
        $phases | Should -Contain "普通のブック"
        $phases | Should -Contain "同じ部品を指すブック"
    }
}

Describe "newXlsxBigBook（取り込みのメモリのピークを測る大きいブック）" -Tag Io {
    It "<kind> のブックは、どのシートの部品も partBytes を超えない所まで行を持ち、全部の部品の大きさの合計を返す" -TestCases @(
        @{ kind = "numbers"; cellsPerRow = 10 }
        @{ kind = "strings"; cellsPerRow = 8 }
    ) {
        param ($kind, $cellsPerRow)
        $path = Join-Path $TestDrive "big-$kind.xlsx"
        $book = newXlsxBigBook $path $kind 3 65536
        $book.PartBytes | Should -BeLessOrEqual 65536
        # 行は 1 つ 400 バイトより短いので、もう 1 行足すと超える所まで埋まっている
        $book.PartBytes | Should -BeGreaterThan (65536 - 400)
        $book.Cells | Should -Be ($book.Rows * $cellsPerRow * 3)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            $sheetSizes = @($zip.Entries | Where-Object { $_.FullName -like "xl/worksheets/sheet*.xml" } | ForEach-Object { $_.Length })
            $total = 0L
            foreach ($entry in $zip.Entries) { $total += $entry.Length }
            $names = @($zip.Entries | ForEach-Object { $_.FullName })
        } finally {
            $zip.Dispose()
        }
        $sheetSizes.Count | Should -Be 3
        @($sheetSizes | Select-Object -Unique) | Should -Be @($book.PartBytes)
        $book.TotalBytes | Should -Be $total
        ($names -contains "xl/sharedStrings.xml") | Should -Be ($kind -eq "strings")
    }

    It "C# の部品の読み手は <kind> のブックを Excel に回さずに読み、全部のセルの字を出す" -Skip:(!$dllPlaced) -TestCases @(
        @{ kind = "numbers"; samples = @("2,018", "4.00%", "0.50") }
        @{ kind = "strings"; samples = @("取引先 00000 東京都千代田区丸の内 1 丁目 第 1 営業部 備考", "取引先 00007 東京都千代田区丸の内 8 丁目 第 8 営業部 備考") }
    ) {
        param ($kind, $samples)
        $path = Join-Path $TestDrive "read-$kind.xlsx"
        $book = newXlsxBigBook $path $kind 2 32768
        $limits = getXlsxNativeReadLimits
        # 取り込みと同じ画面の表示の字の型で、地域の設定を ja-JP の既定の形として読む
        $japanese = [System.Globalization.CultureInfo]::new("ja-JP", $false)
        $native = readNativeXlsx (getNativeCore) $path $limits.PartMaxBytes $limits.TotalMaxBytes $script:xmlMaxDepth $japanese.DateTimeFormat -display -cultureName $japanese.Name
        getXlsxNativeRoute $native | Should -BeNullOrEmpty
        $native.Cells | Should -Be $book.Cells
        @($native.Sheets).Count | Should -Be 2
        foreach ($sample in $samples) { $native.Sheets[0].Text.Contains($sample) | Should -BeTrue -Because $sample }
    }

    It "textChars を渡すと、<kind> のブックは読んだ字の量の見積もりが超えない所で行を止める" -TestCases @(
        @{ kind = "numbers" }
        @{ kind = "strings" }
    ) {
        param ($kind)
        $full = newXlsxBigBook (Join-Path $TestDrive "full-$kind.xlsx") $kind 2 (1MB)
        $capped = newXlsxBigBook (Join-Path $TestDrive "capped-$kind.xlsx") $kind 2 (1MB) -textChars 20000
        $capped.Rows | Should -BeGreaterThan 0
        $capped.Rows | Should -BeLessThan $full.Rows
    }

    It "C# の部品の読み手が <kind> のブックから読んだ字（TSV と行の区切り）は、textChars を超えない" -Skip:(!$dllPlaced) -TestCases @(
        @{ kind = "numbers" }
        @{ kind = "strings" }
    ) {
        param ($kind)
        $path = Join-Path $TestDrive "text-$kind.xlsx"
        [void](newXlsxBigBook $path $kind 2 (1MB) -textChars 20000)
        $limits = getXlsxNativeReadLimits
        # 取り込みと同じ画面の表示の字の型で、地域の設定を ja-JP の既定の形として読む
        $japanese = [System.Globalization.CultureInfo]::new("ja-JP", $false)
        $native = readNativeXlsx (getNativeCore) $path $limits.PartMaxBytes $limits.TotalMaxBytes $script:xmlMaxDepth $japanese.DateTimeFormat -display -cultureName $japanese.Name
        getXlsxNativeRoute $native | Should -BeNullOrEmpty
        $chars = 0
        foreach ($sheet in $native.Sheets) { $chars += $sheet.Text.Length + 2 }
        $chars | Should -BeLessOrEqual 20000
    }

    It "<name> は止める" -TestCases @(
        @{ name = "kind が numbers・strings でない"; kind = "dates"; sheets = 1; partBytes = 65536; words = 10; message = "*kind*" }
        @{ name = "sheets が 0"; kind = "numbers"; sheets = 0; partBytes = 65536; words = 10; message = "*sheets*" }
        @{ name = "words が 0"; kind = "strings"; sheets = 1; partBytes = 65536; words = 0; message = "*words*" }
        @{ name = "partBytes に行が 1 つも入らない"; kind = "numbers"; sheets = 1; partBytes = 300; words = 10; message = "*partBytes*" }
    ) {
        param ($kind, $sheets, $partBytes, $words, $message)
        { newXlsxBigBook (Join-Path $TestDrive "x.xlsx") $kind $sheets $partBytes $words } | Should -Throw $message
    }
}

Describe "new_xlsx_big_data.ps1（大きい .xlsx の置き場）" -Tag Io {
    BeforeAll {
        $script:newBig = Join-Path $PSScriptRoot "..\..\tools\perf\new_xlsx_big_data.ps1"
        function script:readBigJson([string]$dest) { [System.IO.File]::ReadAllText((Join-Path $dest "xlsx_big.json"), [System.Text.Encoding]::UTF8) | ConvertFrom-Json }
    }

    It "上限の Ratio 倍を超えない大きさで、形ごとに Books 冊のブックを作り、作りを xlsx_big.json と xlsx_big.md に書く" {
        $dest = Join-Path $TestDrive "big"
        # 共有文字列の部品（1 種類 約 90 バイト）が合計の上限に効かないよう、種類を減らす
        & $script:newBig -Dest $dest -Books 2 -Ratio 0.9 -Words 20 -PartMaxBytes 65536 -TotalMaxBytes 200000 6>$null
        $info = readBigJson $dest
        $info.PartMaxBytes | Should -Be 65536
        $info.TotalMaxBytes | Should -Be 200000
        @($info.Kinds | ForEach-Object { $_.Kind }) | Should -Be @("numbers", "strings")
        foreach ($k in $info.Kinds) {
            # シートの数は 合計の上限 ÷ 部品の上限 の切り捨て
            $k.Sheets | Should -Be 3
            $k.SheetPartBytes | Should -BeLessOrEqual ([Math]::Floor(65536 * 0.9))
            $k.TotalBytes | Should -BeLessOrEqual 200000
            $files = @(Get-ChildItem -LiteralPath (Join-Path $dest $k.Kind) -Filter "*.xlsx" | ForEach-Object { $_.Name })
            $files | Should -Be @("大きいブック01.xlsx", "大きいブック02.xlsx")
            # 2 冊目は 1 冊目の写し
            (Get-FileHash -LiteralPath (Join-Path $dest "$($k.Kind)\大きいブック02.xlsx")).Hash | Should -Be (Get-FileHash -LiteralPath (Join-Path $dest "$($k.Kind)\大きいブック01.xlsx")).Hash
        }
        $md = [System.IO.File]::ReadAllText((Join-Path $dest "xlsx_big.md"), [System.Text.Encoding]::UTF8)
        $md | Should -Match "(?m)^## 大きい \.xlsx の取り込み$"
        $md | Should -Match "(?m)^\| numbers（数値だけ） \| 3 \| "
        $md | Should -Match "(?m)^\| strings（共有文字列を繰り返し指す） \| 3 \| "
    }

    It "上限を渡さなければ、測る tebunko の getXlsxNativeReadLimits から決める" {
        $tool = Join-Path $TestDrive "tool"
        [void][System.IO.Directory]::CreateDirectory((Join-Path $tool "scripts\tebunko\indexer"))
        [System.IO.File]::WriteAllText((Join-Path $tool "scripts\tebunko\lib.ps1"), "")
        [System.IO.File]::WriteAllText((Join-Path $tool "scripts\tebunko\indexer\indexer_lib.ps1"), 'function getXlsxNativeReadLimits { return @{ PartMaxBytes = 40000; TotalMaxBytes = 90000 } }')
        $dest = Join-Path $TestDrive "from-tool"
        & $script:newBig -Dest $dest -Tool $tool -Books 1 -Words 20 6>$null
        $info = readBigJson $dest
        $info.PartMaxBytes | Should -Be 40000
        $info.TotalMaxBytes | Should -Be 90000
        # 字の量の上限を持たない版は、上限なし
        $info.TextMaxChars | Should -Be 0
        foreach ($k in $info.Kinds) {
            $k.Sheets | Should -Be 2
            $k.SheetPartBytes | Should -BeLessOrEqual 36000
        }
    }

    It "測る tebunko が字の量の上限（TextMaxChars）を持てば、それの Ratio 倍に収め、作りに書く" {
        $tool = Join-Path $TestDrive "tool-text"
        [void][System.IO.Directory]::CreateDirectory((Join-Path $tool "scripts\tebunko\indexer"))
        [System.IO.File]::WriteAllText((Join-Path $tool "scripts\tebunko\lib.ps1"), "")
        [System.IO.File]::WriteAllText((Join-Path $tool "scripts\tebunko\indexer\indexer_lib.ps1"), 'function getXlsxNativeReadLimits { return @{ PartMaxBytes = 40000; TotalMaxBytes = 90000; TextMaxChars = 30000 } }')
        $dest = Join-Path $TestDrive "from-tool-text"
        & $script:newBig -Dest $dest -Tool $tool -Books 1 -Words 20 6>$null
        $info = readBigJson $dest
        $info.TextMaxChars | Should -Be 30000
        $numbers = @($info.Kinds | Where-Object { $_.Kind -eq "numbers" })[0]
        $strings = @($info.Kinds | Where-Object { $_.Kind -eq "strings" })[0]
        # 共有文字列を繰り返し指す形は、1 行の字が多いので、字の量の上限で行が先に決まる
        $strings.RowsPerSheet | Should -BeLessThan $numbers.RowsPerSheet
        [System.IO.File]::ReadAllText((Join-Path $dest "xlsx_big.md"), [System.Text.Encoding]::UTF8) | Should -Match "1 冊の読んだ字 30,000 字"
    }

    It "前に作った置き場（xlsx_big.json がある）は作り直し、そうでないフォルダの同じ名前のフォルダは消さずに止める" {
        $dest = Join-Path $TestDrive "again"
        & $script:newBig -Dest $dest -Books 2 -Words 20 -PartMaxBytes 65536 -TotalMaxBytes 200000 6>$null
        & $script:newBig -Dest $dest -Books 1 -Words 20 -PartMaxBytes 65536 -TotalMaxBytes 200000 6>$null
        @(Get-ChildItem -LiteralPath (Join-Path $dest "numbers") -Filter "*.xlsx").Count | Should -Be 1
        $other = Join-Path $TestDrive "other"
        [void][System.IO.Directory]::CreateDirectory((Join-Path $other "numbers"))
        [System.IO.File]::WriteAllText((Join-Path $other "numbers\keep.txt"), "x")
        { & $script:newBig -Dest $other -Books 1 -Words 20 -PartMaxBytes 65536 -TotalMaxBytes 200000 6>$null } | Should -Throw "*xlsx_big.json*"
        [System.IO.File]::Exists((Join-Path $other "numbers\keep.txt")) | Should -BeTrue
    }

    It "<name> は止める" -TestCases @(
        @{ name = "Books が 0"; extra = @{ Books = 0; PartMaxBytes = 65536; TotalMaxBytes = 200000 }; message = "*-Books*" }
        @{ name = "Ratio が 0"; extra = @{ Ratio = 0; PartMaxBytes = 65536; TotalMaxBytes = 200000 }; message = "*-Ratio*" }
        @{ name = "Ratio が 1 より大きい"; extra = @{ Ratio = 1.5; PartMaxBytes = 65536; TotalMaxBytes = 200000 }; message = "*-Ratio*" }
        @{ name = "上限が片方だけ"; extra = @{ PartMaxBytes = 65536 }; message = "*-TotalMaxBytes*" }
    ) {
        param ($extra, $message)
        { & $script:newBig -Dest (Join-Path $TestDrive "stop") @extra 6>$null } | Should -Throw $message
    }
}

Describe "perf.yml の大きい .xlsx の入力と段" -Tag Unit {
    BeforeAll {
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "..\..\.github\workflows\perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
        function script:stepNamed([string]$name) {
            $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
            $found = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: $([regex]::Escape($name))\n" })
            $found.Count | Should -Be 1 -Because "段 $name がある"
            return $found[0]
        }
    }

    It "入力 xlsx_big は既定 0 の選択肢 0・1 で、同じ入力の run だけを順番待ちにする" {
        $m = [regex]::Match($script:yml, "(?ms)^      xlsx_big:\n(.*?)(?=^      [a-z_]+:\n)")
        $m.Success | Should -BeTrue
        $m.Groups[1].Value | Should -Match '(?m)^        type: choice$'
        $m.Groups[1].Value | Should -Match '(?m)^        default: "0"$'
        $m.Groups[1].Value | Should -Match ('(?m)^        options: ' + [regex]::Escape('["0", "1"]') + '$')
        $script:yml | Should -Match ([regex]::Escape('-${{ inputs.xlsx_big }}'))
    }

    It "段「<step>」は xlsx_big が 1 で base_ref が空のときだけ動く" -TestCases @(
        @{ step = "大きい .xlsx を作る" }
        @{ step = "大きい .xlsx の取り込みを測る" }
    ) {
        param ($step)
        $if = [regex]::Match((stepNamed $step), "(?m)^        if: (.*)$")
        $if.Groups[1].Value | Should -Be "`${{ inputs.xlsx_big == '1' && inputs.base_ref == '' }}"
    }

    It "作る段は DLL が無ければ止め、測る ref の上限で new_xlsx_big_data.ps1 を別のプロセスで動かす" {
        $make = stepNamed "大きい .xlsx を作る"
        $make | Should -Match ([regex]::Escape('throw "xlsx_big=1 needs native=1 or both."'))
        $make | Should -Match ([regex]::Escape('-File .\tool\tools\perf\new_xlsx_big_data.ps1 -Dest (Join-Path $work "xlsx-big") -Tool target'))
    }

    It "測る段は形ごとに measure_perf.ps1 -Office で 1 回取り込み、指標の名前を xlsx_big_<形>_ingest_ に変え、C# で読まなかったブックがあれば止める" {
        $measure = stepNamed "大きい .xlsx の取り込みを測る"
        $measure | Should -Match ([regex]::Escape('& .\tool\tools\measure_perf.ps1 -Office (Join-Path $data $k.Kind) -Repeat 1 -Threads ([int]$env:THREADS)'))
        $measure | Should -Match ([regex]::Escape('$name = "xlsx-big-" + $k.Kind'))
        $measure | Should -Match ([regex]::Escape('$prefix = $name.Replace("-", "_") + "_ingest_"'))
        $measure | Should -Match ([regex]::Escape('PSObject.Properties["C#"]'))
        # 形ごとに測り終えてから止める（ほかの形の数字を残す）
        $measure | Should -Match ([regex]::Escape('if ($read -ne [int]$k.Books) { $problems.Add('))
        $measure | Should -Match ([regex]::Escape('if ($problems.Count -gt 0) { throw ($problems -join " ") }'))
    }

    It "Summary に、作ったブックの作り（xlsx_big.md）と形ごとの取り込みの節（xlsx-big-<形>）を足す" {
        $summary = stepNamed "結果を Summary に書き出す"
        $summary | Should -Match '"xlsx_big\.md"'
        $summary | Should -Match ([regex]::Escape('-Filter "xlsx-big-*"'))
    }
}
