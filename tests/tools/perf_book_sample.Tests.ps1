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
}

Describe "newBookSampleEstimate・getBookSampleSpread・formatBookEstimateMarkdown（標本から全体への見積もり）" -Tag Unit {
    BeforeAll {
        function newRun([int]$files, [double]$seconds, [double]$ingestSeconds, [bool]$timings = $true) {
            $json = [ordered]@{
                Total = $files; Done = $files; Failed = 0; Seconds = $seconds; IngestSeconds = $ingestSeconds
                Resources = @(@{ Phase = "準備"; CpuSeconds = 1.0 }, @{ Phase = "取り込み"; CpuSeconds = $files * 0.5 })
            }
            if ($timings) {
                $json.Stages = @{ Startup = 1.0; IngestFlush = $files * 0.1; FinishFlush = 2.0; StartupFlush = 0 }
                $json.Kinds = @{ ".docx" = @{ ExtractSeconds = $files * 0.8; CopySeconds = $files * 0.05; PublishSeconds = $files * 0.05 } }
            }
            # 本物と同じく JSON を通した形（PSCustomObject）にする
            return ($json | ConvertTo-Json -Depth 5 | ConvertFrom-Json)
        }
        $sample = '{ "Books": 200, "Folders": [ { "Name": "a", "Books": 100 }, { "Name": "b", "Books": 100 } ] }' | ConvertFrom-Json
    }

    It "1 件あたりの値を、取り込んだファイルの数で割って出し、全体の件数に伸ばす" {
        $e = newBookSampleEstimate $sample (newRun 200 300 250) 54000
        $e.Books | Should -Be 200
        $e.Folders | Should -Be 2
        $e.PerFileMs.WallMs | Should -Be 1500
        $e.PerFileMs.IngestMs | Should -Be 1250
        $e.PerFileMs.CpuMs | Should -Be 505
        $e.PerFileMs.WorkerMs | Should -BeGreaterThan 899.99
        $e.PerFileMs.WorkerMs | Should -BeLessThan 900.01
        $e.PerFileMs.FlushMs | Should -Be 110
        $e.EstimateHours | Should -Be 22.5
    }

    It "StageTimings の無い版では、ワーカーとまとめを空にする" {
        $e = newBookSampleEstimate $sample (newRun 200 300 250 $false) 54000
        $e.PerFileMs.WorkerMs | Should -BeNullOrEmpty
        $e.PerFileMs.FlushMs | Should -BeNullOrEmpty
        $e.PerFileMs.WallMs | Should -Be 1500
    }

    It "取り込んだファイルが無ければ失敗にする" {
        { newBookSampleEstimate $sample (newRun 0 1 1) 54000 } | Should -Throw "*ありません*"
    }

    It "揺れは (最大 - 最小) ÷ 中央値で、2 つそろわない値は空にする" {
        $a = newBookSampleEstimate $sample (newRun 100 100 80) 54000
        $b = newBookSampleEstimate $sample (newRun 100 120 80 $false) 54000
        $c = newBookSampleEstimate $sample (newRun 100 110 80 $false) 54000
        $spread = getBookSampleSpread @($a, $b, $c)
        # 全体 1,000・1,200・1,100 ms／件 → (1,200 - 1,000) ÷ 1,100
        [Math]::Round($spread.WallMs, 4) | Should -Be ([Math]::Round(200 / 1100, 4))
        $spread.IngestMs | Should -Be 0
        $spread.WorkerMs | Should -BeNullOrEmpty
    }

    It "Summary の節に、標本ごとの行と揺れの行を書く" {
        $a = newBookSampleEstimate $sample (newRun 100 100 80) 54000
        $b = newBookSampleEstimate $sample (newRun 200 220 160) 54000
        $md = formatBookEstimateMarkdown @($a, $b) (getBookSampleSpread @($a, $b))
        $md | Should -Match "## 取り込みの標本から全体への見積もり"
        $md | Should -Match "54,000 件に伸ばした時間"
        $md | Should -Match "\| 200 \| 2 \| 200 \| 0 \| 220\.0 \| 1,100\.0 \|"
        $md | Should -Match "\| 揺れ"
        $md | Should -Match "9\.5 ?%"
    }
}
