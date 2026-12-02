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

    It "段「<step>」は books が 0 でなく、base_ref が空のときだけ動く" -TestCases @(
        @{ step = "本物のブックの標本を作る" }
        @{ step = "本物のブックの取り込みを測る" }
    ) {
        param ($step)
        $if = [regex]::Match((stepNamed $step), "(?m)^        if: (.*)$")
        $if.Success | Should -BeTrue
        $if.Groups[1].Value | Should -Match "inputs\.books != '0'"
        $if.Groups[1].Value | Should -Match "&& inputs\.base_ref == ''"
    }

    It "標本は scale 1 のデータから作り、.xlsx は 1 フォルダだけ作る" {
        $make = stepNamed "本物のブックの標本を作る"
        $make | Should -Match "new_index\.ps1 -Dest \`$all -Scale 1"
        $make | Should -Match "-Books 1 -Formats xlsx"
        $make | Should -Match "-Books \(\[int\]\`$env:BOOKS\) -Formats docx"
    }

    It "取り込みの metrics.csv の指標の名前を books_<形式>_ingest_ に変える" {
        $measure = stepNamed "本物のブックの取り込みを測る"
        $measure.Contains('.Replace('',"ingest_'', ",`"books_${format}_ingest_")') | Should -BeTrue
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
