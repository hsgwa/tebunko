# 取り込みの標本（tools\perf\new_book_sample.ps1・ingest_common.ps1 の selectBookSampleFolders）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\tools\perf\ingest_common.ps1"
}

Describe "selectBookSampleFolders（標本のフォルダの選び方）" -Tag Unit {
    BeforeAll {
        function newFolders([int[]]$counts) {
            $i = 0
            return @($counts | ForEach-Object { $i++; @{ Name = "f$i"; Count = $_ } })
        }
    }

    It "<name>" -TestCases @(
        @{ name = "1 つで足りれば、真ん中のフォルダを 1 つ選ぶ"; counts = @(10, 10, 10, 10, 10); target = 5; expected = @("f3") }
        @{ name = "合計が目標に届く最小の数のフォルダを、等間隔に選ぶ"; counts = @(10, 10, 10, 10, 10, 10); target = 25; expected = @("f2", "f4", "f6") }
        @{ name = "選んだフォルダの冊数で数える（少ないフォルダに当たれば数を増やす）"; counts = @(1, 100, 1, 1); target = 2; expected = @("f2", "f4") }
        @{ name = "全部でも足りなければ、全部を選ぶ"; counts = @(3, 4); target = 100; expected = @("f1", "f2") }
    ) {
        param ($counts, $target, $expected)
        $picked = selectBookSampleFolders (newFolders $counts) $target
        $picked | Should -Be $expected
    }

    It "フォルダはまるごと取り、同じ引数からは同じフォルダを選ぶ" {
        $folders = newFolders @(1..520 | ForEach-Object { 90 + ($_ % 30) })
        $a = selectBookSampleFolders $folders 2000
        $b = selectBookSampleFolders $folders 2000
        $a | Should -Be $b
        $sum = ($folders | Where-Object { $a -contains $_.Name } | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum
        $sum | Should -BeGreaterOrEqual 2000
    }

    It "<name>は失敗にする" -TestCases @(
        @{ name = "冊数が 0"; folders = @(@{ Name = "a"; Count = 1 }); target = 0; message = "*1 以上*" }
        @{ name = "フォルダが無い"; folders = @(); target = 1; message = "*ありません*" }
    ) {
        param ($folders, $target, $message)
        { selectBookSampleFolders $folders $target } | Should -Throw $message
    }
}

Describe "new_book_sample.ps1" -Tag Io {
    BeforeAll {
        $script = "$PSScriptRoot\..\..\tools\perf\new_book_sample.ps1"
        # perfdata の new_books.ps1 の代わり: -Source の下のブックのフォルダごとに、-Dest に同じ形で <名前>.<形式> を作る
        $fakeNewBooks = Join-Path $TestDrive "new_books.ps1"
        [System.IO.File]::WriteAllText($fakeNewBooks, @'
param ([string]$Source, [string]$Dest, [string]$Format = "xlsx")
foreach ($book in [System.IO.Directory]::GetDirectories($Source, "*.xlsx", "AllDirectories")) {
    $rel = [System.IO.Path]::ChangeExtension($book.Substring($Source.Length + 1), ".$Format")
    $target = Join-Path $Dest $rel
    [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($target))
    [System.IO.File]::WriteAllText($target, $Format)
}
'@, (New-Object System.Text.UTF8Encoding($true)))
        $index = Join-Path $TestDrive "index"
        $layout = [ordered]@{ "部署0\年度0" = 3; "部署0\年度1" = 2; "部署1\年度0" = 4; "部署1\年度1" = 1; "大きい" = 1 }
        foreach ($folder in $layout.Keys) {
            for ($i = 1; $i -le $layout[$folder]; $i++) {
                $book = Join-Path $index "$folder\資料$i.xlsx"
                [void][System.IO.Directory]::CreateDirectory($book)
                [System.IO.File]::WriteAllText((Join-Path $book "シート1.tsv"), "1`tあ`r`n")
            }
        }
    }

    It "フォルダをまるごと選んで、形式ごとに同じ形で作り、選んだものを sample.json に書く（大きいは外す）" {
        $dest = Join-Path $TestDrive "sample"
        & $script -Index $index -NewBooks $fakeNewBooks -Dest $dest -Books 5 6>$null | Out-Null
        $sample = Get-Content -LiteralPath (Join-Path $dest "sample.json") -Raw -Encoding UTF8 | ConvertFrom-Json
        # 名前の順 部署0\年度0(3)・部署0\年度1(2)・部署1\年度0(4)・部署1\年度1(1) から等間隔に選ぶ。1 つ（4 冊）・2 つ（3 冊）では 5 冊に届かず、3 つ（8 冊）
        @($sample.Folders | ForEach-Object { $_.Name }) | Should -Be @("部署0\年度0", "部署1\年度0", "部署1\年度1")
        $sample.Books | Should -Be 8
        $sample.Target | Should -Be 5
        $sample.AllBooks | Should -Be 10
        $sample.AllFolders | Should -Be 4
        $sample.ExcludedBooks | Should -Be 1
        # シートは 1 冊 1 枚（TSV 1 つ = UTF-8 BOM なしの "1<TAB>あ<CR><LF>" で 7 バイト）
        $tsvBytes = [System.Text.Encoding]::UTF8.GetByteCount("1`tあ`r`n")
        $sample.Sheets | Should -Be 8
        $sample.AllSheets | Should -Be 10
        $sample.TsvBytes | Should -Be (8 * $tsvBytes)
        $sample.AllTsvBytes | Should -Be (10 * $tsvBytes)
        @($sample.Folders)[0].Sheets | Should -Be 3
        foreach ($format in @("xlsx", "docx")) {
            $files = @([System.IO.Directory]::GetFiles((Join-Path $dest $format), "*.$format", "AllDirectories") | ForEach-Object { $_.Substring((Join-Path $dest $format).Length + 1) } | Sort-Object)
            $files.Count | Should -Be 8
            $files[0] | Should -Be "部署0\年度0\資料1.$format"
            @($files | Where-Object { $_.StartsWith("部署0\年度1") -or $_.StartsWith("大きい") }).Count | Should -Be 0
        }
    }

    It "<name>は失敗にする" -TestCases @(
        @{ name = "置き場所が空でないとき"; prepare = { param($d) [void][System.IO.Directory]::CreateDirectory($d); [System.IO.File]::WriteAllText("$d\x.txt", "x") }; formats = @("xlsx"); message = "*空ではありません*" }
        @{ name = "知らない形式"; prepare = { param($d) }; formats = @("pptx"); message = "*知らない形式*" }
    ) {
        param ($prepare, $formats, $message)
        $dest = Join-Path $TestDrive ("bad-" + [guid]::NewGuid().ToString("N"))
        & $prepare $dest
        { & $script -Index $index -NewBooks $fakeNewBooks -Dest $dest -Books 1 -Formats $formats 6>$null } | Should -Throw $message
    }

    It "データのフォルダの直下にブックがあれば止める（フォルダをまるごと取れないため）" {
        $flat = Join-Path $TestDrive "flat"
        [void][System.IO.Directory]::CreateDirectory((Join-Path $flat "資料1.xlsx"))
        [System.IO.File]::WriteAllText((Join-Path $flat "資料1.xlsx\シート1.tsv"), "1`r`n")
        { & $script -Index $flat -NewBooks $fakeNewBooks -Dest (Join-Path $TestDrive "flat-out") -Books 1 6>$null } | Should -Throw "*直下にブック*"
    }
}

Describe "perf.yml の本物のブックの入力と段" -Tag Unit {
    BeforeAll {
        $script:workflows = Join-Path $PSScriptRoot "..\..\.github\workflows"
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $script:workflows "perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
        function script:inputBlock([string]$name) {
            $m = [regex]::Match($script:yml, "(?ms)^      ${name}:\n(.*?)(?=^      [a-z_]+:\n|^permissions:)")
            $m.Success | Should -BeTrue -Because "入力 $name がある"
            return $m.Groups[1].Value
        }
        function script:stepNamed([string]$name) {
            $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
            $found = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: $([regex]::Escape($name))\n" })
            $found.Count | Should -Be 1 -Because "段 $name がある"
            return $found[0]
        }
    }

    It "入力 books は 0 が既定の選択肢" {
        $books = inputBlock "books"
        $books | Should -Match '(?m)^        type: choice$'
        $books | Should -Match '(?m)^        default: "0"$'
        $books | Should -Match '(?m)^        options: \["0", '
    }

    It "段「<step>」は books が 0 でないときだけ、base_ref の条件 <condition> で動く" -TestCases @(
        @{ step = "本物のブックの標本を作る"; condition = "&& (inputs.base_ref == '' || inputs.native == 'compare')" }
        @{ step = "本物のブックの取り込みを測る"; condition = "&& inputs.base_ref == ''" }
        @{ step = "本物のブックの取り込みを、前の版・DLL なし・DLL ありで交互に測る（入力 native が compare のとき）"; condition = "&& inputs.base_ref != '' && inputs.native == 'compare'" }
    ) {
        param ($step, $condition)
        $if = [regex]::Match((stepNamed $step), "(?m)^        if: (.*)$")
        $if.Success | Should -BeTrue
        $if.Groups[1].Value | Should -Match "inputs\.books != '0'"
        $if.Groups[1].Value.Contains($condition) | Should -BeTrue -Because $if.Groups[1].Value
    }

    It "入力 native が compare のときは、前の版・ref の DLL なし・DLL ありの 3 つを book_compare.ps1 で交互に取り込み、検索の前と後の比べはしない" {
        (inputBlock "native") | Should -Match '(?m)^        options: \["0", "1", "both", "compare"\]$'
        $compare = stepNamed "本物のブックの取り込みを、前の版・DLL なし・DLL ありで交互に測る（入力 native が compare のとき）"
        $compare | Should -Match ([regex]::Escape('& ".\target-dll\scripts\native\build.ps1"'))
        $compare | Should -Match 'book_compare\.ps1 -Sample'
        $compare | Should -Match '"base="'
        $before = [regex]::Match((stepNamed "前と後を比べて測る"), "(?m)^        if: (.*)$").Groups[1].Value
        $before.Contains("inputs.native != 'compare'") | Should -BeTrue
    }

    It "標本は scale 1 のデータから作り、.xlsx は 1 フォルダだけ作る" {
        $make = stepNamed "本物のブックの標本を作る"
        $make | Should -Match "new_index\.ps1 -Dest \`$all -Scale 1"
        $make | Should -Match "-Books 1 -Formats xlsx"
        # 冊数ごと（, で並べた入力）に .docx の標本を作る
        $make | Should -Match "foreach \(\`$n in \`$env:BOOKS\.Split\(`",`"\)\)"
        $make | Should -Match "-Books \(\[int\]\`$n\) -Formats \`$formats"
        $make | Should -Match ([regex]::Escape('$formats = @("docx")'))
    }

    It "入力 <name> は既定 <default> の選択肢 <options>" -TestCases @(
        @{ name = "threads"; default = "2"; options = '["2", "3"]' }
        @{ name = "xlsx_books"; default = "0"; options = '["0", "1"]' }
    ) {
        param ($name, $default, $options)
        $block = inputBlock $name
        $block | Should -Match '(?m)^        type: choice$'
        $block | Should -Match "(?m)^        default: `"$default`"$"
        $block | Should -Match ("(?m)^        options: " + [regex]::Escape($options) + '$')
    }

    It "入力 threads は、取り込み（ingest・books）の読み取りのスレッドの数として measure_perf.ps1 に渡す" {
        (stepNamed "計測する") | Should -Match ([regex]::Escape('$office.Threads = [int]$env:THREADS'))
        (stepNamed "本物のブックの取り込みを測る") | Should -Match ([regex]::Escape('-Threads ([int]$env:THREADS)'))
        $script:yml | Should -Match ([regex]::Escape('-${{ inputs.threads }}-${{ inputs.xlsx_books }}'))
    }

    It "入力 xlsx_books が 1 なら、標本ごとに .xlsx も作り（DLL が無ければ止める）、measure_xlsx_books.ps1 で読み、xlsx_books.md を Summary に足す" {
        $make = stepNamed "本物のブックの標本を作る"
        $make | Should -Match ([regex]::Escape('$formats += "xlsx"'))
        $make | Should -Match ([regex]::Escape('throw "xlsx_books=1 needs native=1 or both."'))
        $measure = stepNamed "本物のブックの取り込みを測る"
        $measure | Should -Match ([regex]::Escape('if ($env:XLSX_BOOKS -eq "1")'))
        $measure | Should -Match 'measure_xlsx_books\.ps1 -Tool target -Samples \$samples'
        (stepNamed "結果を Summary に書き出す") | Should -Match '"xlsx_books\.md"'
    }

    It "データを作った後・測る前に、実行機の地域の設定を ja-JP にし、新しいプロセスで確かめる（.xlsx の C# の読み手は ja-JP のときだけ読む）" {
        $name = "地域の設定を利用者の PC と同じ日本語（ja-JP）にする（実行機の上だけ）"
        $step = stepNamed $name
        $step | Should -Not -Match "(?m)^        if: " -Because "どの計測も、利用者の PC と同じ地域の設定で測る"
        $run = [regex]::Match($step, "(?ms)^        run: \|\n(.*)$").Groups[1].Value
        $run | Should -Match '(?m)^          Set-Culture ja-JP$'
        $run | Should -Match ([regex]::Escape('if ($name -ne "ja-JP") { throw'))
        $run | Should -Not -Match "[^\x00-\x7F]" -Because "run は ASCII だけ"
        $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
        $names = @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: " } | ForEach-Object { [regex]::Match($_, "^      - name: (.*)").Groups[1].Value })
        $index = [array]::IndexOf($names, $name)
        foreach ($data in @("データを生成する", "取り込みのデータを生成する", "本物のブックの標本を作る", "大きい .xlsx を作る", "散らばる語のデータを生成する")) {
            $index | Should -BeGreaterThan ([array]::IndexOf($names, $data)) -Because "データ（$data）の中身を変えない"
        }
        foreach ($measure in @("計測する", "前と後を比べて測る", "本物のブックの取り込みを測る", "大きい .xlsx の取り込みを測る")) {
            $index | Should -BeLessThan ([array]::IndexOf($names, $measure)) -Because "$measure より前"
        }
    }

    It "取り込みの metrics.csv の指標の名前を、結果の名前から作った books_<冊数>_docx_ingest_・books_xlsx_ingest_ に変える" {
        $measure = stepNamed "本物のブックの取り込みを測る"
        $measure | Should -Match ([regex]::Escape('$measured.Add(@("docx", "books\sample-$n", "books-$n-docx"))'))
        $measure | Should -Match ([regex]::Escape('$measured.Add(@("xlsx", "books\sample-xlsx", "books-xlsx"))'))
        $measure | Should -Match ([regex]::Escape('$prefix = $name.Replace("-", "_") + "_ingest_"'))
        $measure.Contains('.Replace('',"ingest_'', ",`"$prefix")') | Should -BeTrue
    }

    It "3 つのワークフローの PERFDATA_SHA は同じ値" {
        $shas = foreach ($name in @("perf.yml", "perf-check.yml", "gram.yml")) {
            $text = [System.IO.File]::ReadAllText((Join-Path $script:workflows $name), [System.Text.Encoding]::UTF8)
            $m = [regex]::Match($text, "(?m)^  PERFDATA_SHA: ([0-9a-f]{40})\s*$")
            $m.Success | Should -BeTrue -Because "$name に PERFDATA_SHA がある"
            $m.Groups[1].Value
        }
        @($shas | Select-Object -Unique).Count | Should -Be 1
    }
}

Describe "newBookSampleEstimate・getBookSampleSpread・formatBookEstimateMarkdown（標本から全体への見積もり）" -Tag Unit {
    BeforeAll {
        function newRun([int]$files, [double]$seconds, [double]$ingestSeconds, [bool]$timings = $true, [int]$failed = 0, [double]$peak = 300) {
            $json = [ordered]@{
                Total = $files; Done = $files - $failed; Failed = $failed; Seconds = $seconds; IngestSeconds = $ingestSeconds; PeakWorkingSetMB = $peak
                Resources = @(@{ Phase = "準備"; CpuSeconds = 1.0 }, @{ Phase = "取り込み"; CpuSeconds = $files * 0.5 })
            }
            if ($timings) {
                $json.Stages = @{ Startup = 1.0; Crawl = $files * 0.002; Ingest = $files * 1.2; IngestWait = $files * 1.0; IngestFlush = $files * 0.1; FinishFlush = 2.0; Gram = $files * 0.004; StartupFlush = 0 }
                $json.Kinds = @{ ".docx" = @{ ExtractSeconds = $files * 0.8; CopySeconds = $files * 0.05; PublishSeconds = $files * 0.05 } }
            }
            # 本物と同じく JSON を通した形（PSCustomObject）にする
            return ($json | ConvertTo-Json -Depth 5 | ConvertFrom-Json)
        }
        function newSample([int]$books, [double]$tsvMB = 0) {
            $sample = [ordered]@{ Books = $books; Folders = @(@{ Name = "a"; Books = $books - 1 }, @{ Name = "b"; Books = 1 }) }
            if ($tsvMB -gt 0) { $sample.TsvBytes = [long]($tsvMB * 1MB) }
            return ($sample | ConvertTo-Json -Depth 4 | ConvertFrom-Json)
        }
    }

    It "1 件あたりの値を、取り込んだファイルの数で割って出し、全体の件数に伸ばす" {
        $e = newBookSampleEstimate (newSample 200) (newRun 200 300 250) 54000
        $e.Books | Should -Be 200
        $e.Folders | Should -Be 2
        $e.PerFileMs.WallMs | Should -Be 1500
        $e.PerFileMs.IngestMs | Should -Be 1250
        $e.PerFileMs.CpuMs | Should -Be 505
        [Math]::Round($e.PerFileMs.WorkerMs, 6) | Should -Be 900
        $e.PerFileMs.FlushMs | Should -Be 110
        [Math]::Round($e.PerFileMs.PublishMs, 6) | Should -Be 50
        [Math]::Round($e.PerFileMs.CommanderMs, 6) | Should -Be 200
        [Math]::Round($e.PerFileMs.CrawlMs, 6) | Should -Be 2
        $e.PerFileMs.FinishFlushMs | Should -Be 10
        [Math]::Round($e.PerFileMs.GramMs, 6) | Should -Be 4
        $e.PeakWorkingSetMB | Should -Be 300
        $e.EstimateHours | Should -Be 22.5
        # TSV の大きさが無い sample.json では、1 MB あたりの値は出さない
        $e.PerMBSeconds.WallSeconds | Should -BeNullOrEmpty
    }

    It "1 MB あたりの値を、標本の TSV の大きさで割って出す" {
        $e = newBookSampleEstimate (newSample 200 100) (newRun 200 300 250) 54000
        $e.TsvMB | Should -Be 100
        $e.PerMBSeconds.WallSeconds | Should -Be 3
        [Math]::Round($e.PerMBSeconds.CpuSeconds, 6) | Should -Be 1.01
    }

    It "司令のスレッドの CPU（CommanderCpuSeconds）を 1 件あたりにする。無い版では空" {
        $run = newRun 200 300 250
        $run | Add-Member -NotePropertyName CommanderCpuSeconds -NotePropertyValue 4.0
        (newBookSampleEstimate (newSample 200) $run 54000).PerFileMs.CommanderCpuMs | Should -Be 20
        (newBookSampleEstimate (newSample 200) (newRun 200 300 250) 54000).PerFileMs.CommanderCpuMs | Should -BeNullOrEmpty
    }

    It "結果待ち（IngestWait）の無い版では、司令の値だけを空にする" {
        $run = newRun 200 300 250
        $run.Stages.PSObject.Properties.Remove("IngestWait")
        $e = newBookSampleEstimate (newSample 200) $run 54000
        $e.PerFileMs.CommanderMs | Should -BeNullOrEmpty
        $e.PerFileMs.FlushMs | Should -Be 110
    }

    It "StageTimings の無い版では、StageTimings から出す値を空にする" {
        $e = newBookSampleEstimate (newSample 200) (newRun 200 300 250 $false) 54000
        foreach ($name in @("WorkerMs", "FlushMs", "PublishMs", "CommanderMs", "CrawlMs", "FinishFlushMs", "GramMs")) { $e.PerFileMs[$name] | Should -BeNullOrEmpty -Because $name }
        $e.PerFileMs.WallMs | Should -Be 1500
    }

    It "<name>は止める" -TestCases @(
        @{ name = "取り込んだファイルが無いとき"; books = 0; run = { newRun 0 1 1 }; message = "*ありません*" }
        @{ name = "取り込んだ数が標本の冊数と違うとき"; books = 200; run = { newRun 199 1 1 }; message = "*合いません*" }
        @{ name = "失敗したファイルがあるとき"; books = 200; run = { newRun 200 1 1 $true 3 }; message = "*失敗*" }
    ) {
        param ($books, $run, $message)
        { newBookSampleEstimate (newSample $books) (& $run) 54000 } | Should -Throw $message
    }

    It "揺れは (最大 - 最小) ÷ 中央値で、2 つそろわない値は空にする" {
        $a = newBookSampleEstimate (newSample 100) (newRun 100 100 80 $true 0 300) 54000
        $b = newBookSampleEstimate (newSample 100) (newRun 100 120 80 $false 0 330) 54000
        $c = newBookSampleEstimate (newSample 100) (newRun 100 110 80 $false 0 360) 54000
        $spread = getBookSampleSpread @($a, $b, $c)
        # 全体 1,000・1,200・1,100 ms／件 → (1,200 - 1,000) ÷ 1,100
        [Math]::Round($spread.WallMs, 4) | Should -Be ([Math]::Round(200 / 1100, 4))
        $spread.IngestMs | Should -Be 0
        $spread.WorkerMs | Should -BeNullOrEmpty
        # 固定の分が乗る値は揺れを出さない
        $spread.Contains("CrawlMs") | Should -BeFalse
        [Math]::Round($spread.PeakWorkingSetMB, 4) | Should -Be ([Math]::Round(60 / 330, 4))
    }

    It "Summary の節に、標本ごとの行と揺れの行を書く" {
        $a = newBookSampleEstimate (newSample 100 50) (newRun 100 100 80) 54000
        $b = newBookSampleEstimate (newSample 200 100) (newRun 200 220 160) 54000
        $spread = getBookSampleSpread @($a, $b)
        # 1 MB あたりの全体 2.0・2.2 秒 → 0.2 ÷ 2.1
        [Math]::Round($spread["PerMB.WallSeconds"], 4) | Should -Be ([Math]::Round(0.2 / 2.1, 4))
        $md = formatBookEstimateMarkdown @($a, $b) $spread
        $md | Should -Match "## 取り込みの標本から全体への見積もり"
        $md | Should -Match "54,000 件に伸ばした時間"
        $md | Should -Match "gram 索引（ms／件）"
        $md | Should -Match "\| 200 \| 2 \| 200 \| 0 \| 220\.0 \| 100\.0 \| 1,100\.0 \|"
        # 10 ms 未満は小数 2 桁（クロール 2 ms・gram 索引 4 ms）、1 MB あたりは小数 2 桁
        $md | Should -Match "\| 2\.00 \| 10\.0 \| 4\.00 \| 2\.20 \| 1\.01 \|"
        $md | Should -Match "（出さない）"
        $md | Should -Match "\| 300\.0 \| 16\.5 時間 \|"
        $md | Should -Match "\| 揺れ"
        $md | Should -Match "9\.5 ?%"
        # 列の数は見出しと区切りと各行で同じ
        $rows = @($md -split "\r?\n" | Where-Object { $_.StartsWith("|") })
        $counts = @($rows | ForEach-Object { ($_.ToCharArray() | Where-Object { $_ -eq "|" }).Count } | Select-Object -Unique)
        $counts.Count | Should -Be 1
    }

    It "測った条件の断り書きを、入力 defender に合わせる（<name>）" -TestCases @(
        @{ name = "既定は Defender なし"; extra = @(); expected = "Defender なし（入力 defender = 0）・冷えていない"; notExpected = "Defender あり" }
        @{ name = "Defender あり"; extra = @($true); expected = "Defender あり（入力 defender = 1。"; notExpected = "Defender なし" }
    ) {
        param ($extra, $expected, $notExpected)
        $a = newBookSampleEstimate (newSample 100) (newRun 100 100 80) 54000
        $md = formatBookEstimateMarkdown @($a) (getBookSampleSpread @($a)) @extra
        $md.Contains($expected) | Should -BeTrue
        $md.Contains($notExpected) | Should -BeFalse
    }
}

Describe "book_estimate.ps1" -Tag Io {
    BeforeAll {
        $script:estimate = "$PSScriptRoot\..\..\tools\perf\book_estimate.ps1"
        function writeJson([string]$path, $value) { [System.IO.File]::WriteAllText($path, ($value | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false))) }
        function newPair([string]$dir, [int]$books, [double]$seconds) {
            [void][System.IO.Directory]::CreateDirectory($dir)
            writeJson "$dir\sample.json" ([ordered]@{ Books = $books; Folders = @(@{ Name = "a"; Books = $books }) })
            writeJson "$dir\ingest=1.json" ([ordered]@{ Total = $books; Done = $books; Failed = 0; Seconds = $seconds; IngestSeconds = $seconds; PeakWorkingSetMB = 200; Resources = @(@{ CpuSeconds = $seconds }) })
            return "$dir\sample.json=$dir\ingest=1.json"
        }
    }

    It "-Runs の「sample.json=取り込みの JSON」を最初の = で分けて読み、books.md と books.json を書く" {
        $runs = @((newPair (Join-Path $TestDrive "s100") 100 60), (newPair (Join-Path $TestDrive "s200") 200 130))
        $out = Join-Path $TestDrive "out"
        & $script:estimate -Runs $runs -Out $out -Population 1000
        $md = [System.IO.File]::ReadAllText((Join-Path $out "books.md"), [System.Text.Encoding]::UTF8)
        $md | Should -Match "1,000 件に伸ばした時間"
        $md | Should -Match "\| 100 \| 1 \| 100 \| 0 \| 60\.0 \| — \| 600\.0 \|"
        $json = [System.IO.File]::ReadAllText((Join-Path $out "books.json"), [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        $json.Population | Should -Be 1000
        @($json.Samples).Count | Should -Be 2
        @($json.Samples)[1].PerFileMs.WallMs | Should -Be 650
        [Math]::Round($json.Spread.WallMs, 4) | Should -Be ([Math]::Round(50 / 625, 4))
        $md.Contains("Defender なし（入力 defender = 0）") | Should -BeTrue
    }

    It "-Defender 1 なら、books.md の断り書きを Defender ありにする" {
        $out = Join-Path $TestDrive "out-defender"
        & $script:estimate -Runs @((newPair (Join-Path $TestDrive "d100") 100 60)) -Out $out -Defender 1
        $md = [System.IO.File]::ReadAllText((Join-Path $out "books.md"), [System.Text.Encoding]::UTF8)
        $md.Contains("Defender あり（入力 defender = 1。") | Should -BeTrue
        $md.Contains("Defender なし") | Should -BeFalse
    }

    It "= の無い -Runs は止める" {
        { & $script:estimate -Runs @("only-one-path") -Out (Join-Path $TestDrive "bad") } | Should -Throw "*sample.json のパス*"
    }
}

Describe "formatNativeReads（どの経路で読んだか）" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "辞書の件数を並べる"; native = "loaded"; reads = ([ordered]@{ "C#" = 525; embed = 2 }); expected = "C# の部品: loaded（Word・PowerPoint の文書: C# 525・embed 2。C# は C# の部品で読んだ件数、ほかは読み直しの理由）" }
        @{ name = "JSON を読んだもの（PSCustomObject）も同じ"; native = "loaded"; reads = ([pscustomobject]@{ "C#" = 3 }); expected = "C# の部品: loaded（Word・PowerPoint の文書: C# 3。C# は C# の部品で読んだ件数、ほかは読み直しの理由）" }
        @{ name = "件数が無ければ理由だけ"; native = "no-dll"; reads = $null; expected = "C# の部品: no-dll" }
    ) {
        param ($name, $native, $reads, $expected)
        formatNativeReads $native $reads | Should -Be $expected
    }

    It "Excel のブックの件数（<name>）は、Word・PowerPoint の後ろに分けて書く" -TestCases @(
        @{ name = "両方"; reads = ([ordered]@{ "C#" = 2 }); xlsxReads = ([ordered]@{ "C#" = 95; "show-formulas" = 1 }); expected = "C# の部品: loaded（Word・PowerPoint の文書: C# 2。C# は C# の部品で読んだ件数、ほかは読み直しの理由）（Excel のブック: C# 95・show-formulas 1。C# は C# の部品で読んだ件数、ほかは Excel に回した理由）" }
        @{ name = "Excel のブックだけ（JSON を読んだもの）"; reads = $null; xlsxReads = ([pscustomobject]@{ "C#" = 100 }); expected = "C# の部品: loaded（Excel のブック: C# 100。C# は C# の部品で読んだ件数、ほかは Excel に回した理由）" }
    ) {
        param ($name, $reads, $xlsxReads, $expected)
        formatNativeReads "loaded" $reads $xlsxReads | Should -Be $expected
    }
}
