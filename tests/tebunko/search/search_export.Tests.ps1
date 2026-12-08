# 結果のファイル出力（tebunko\search\search_export.ps1）のテスト。
# 件数の上限で表を小さくした検索の「表 + 溢れ」を出力したファイルが、上限なしの結果を出力したファイルと同じになることを確かめる
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newExportWorkspace {
        param ([string]$name)
        $work = Join-Path $TestDrive $name
        [void][System.IO.Directory]::CreateDirectory($work)
        return [Workspace]::new($work)
    }

    function script:newSource {
        # 検索の要求の代わり（invokeSearchExport が読む欄だけ）。上限を超えた分は、この条件と本文インデックスのファイルの一覧で照合し直す
        param ($own, $result, [string]$word = "多い")
        return @{
            WorkDir = $own.Dir; Word = $word; SimpleMatch = $true; CaseSensitive = $false; FileFilter = ""; IncludeShapes = $true; IncludeComments = $true
            Limit = @($result.Hits).Count; ContentIndexFiles = $script:exportContentIndexFiles
            Truncated = [bool]$result.Truncated; CountTimeout = $false; Cancelled = $false
        }
    }

    function script:getReferenceRows {
        # 上限なしの結果を、形式ごとの列（toResultCells）にした期待値。見出しの行から始まる
        param ([string]$format, $hits)
        $rows = @($hits | ForEach-Object { , (toResultCells $_.RelDir $_.Book $_.Location ([int]$_.LineNumber) $_.Line $format) })
        if ($format -eq "xlsx") {
            $header = @("ファイル名", "場所", "種別", "行", "該当行")
        } else {
            $columns = 0
            foreach ($row in $rows) { $columns = [math]::Max($columns, $row.Count - 4) }
            $header = (toResultHeader $columns).Split("`t")
        }
        return @(, $header) + $rows
    }

    function script:readExportRows {
        # 書いたファイルを行（セルの配列）に読み戻す。csv・tsv は囲みの要らない値だけのテストデータなので、区切りで分けるだけ
        param ([string]$path, [string]$format)
        if ($format -eq "xlsx") {
            $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
            try {
                $reader = New-Object System.IO.StreamReader($zip.GetEntry("xl/worksheets/sheet1.xml").Open(), [System.Text.Encoding]::UTF8)
                $xml = [xml]$reader.ReadToEnd()
                $reader.Dispose()
            } finally {
                $zip.Dispose()
            }
            return @($xml.worksheet.sheetData.row | ForEach-Object { , @($_.c | ForEach-Object { $_.is.t.InnerText }) })
        }
        $delimiter = if ($format -eq "tsv") { "`t" } else { "," }
        $text = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8).TrimStart([char]0xFEFF)
        $lines = $text.Split(@("`r`n"), [System.StringSplitOptions]::None)
        return @($lines[0..($lines.Count - 2)] | ForEach-Object { , $_.Split($delimiter) })
    }

    function script:newExportParts {
        # 1 件ずつのヒットを、画面の getExportHits と同じ形（ファイルごとに @{ Runs; Order }）にする。
        # reverse なら、ファイルの中を逆の順に書く番号（Order）を付ける。@{ Parts; Hits（同じ順の 1 件ずつの値）}
        param ($hits, [bool]$reverse)
        $parts = New-Object System.Collections.Generic.List[object]
        $expected = New-Object System.Collections.Generic.List[object]
        $groups = @($hits | Group-Object { "$($_.RelDir)\$($_.Book)" })
        foreach ($group in $groups) {
            $runs = New-Object System.Collections.Generic.List[object]
            foreach ($hit in $group.Group) {
                if ($runs.Count -eq 0 -or $runs[$runs.Count - 1].Location -cne $hit.Location) {
                    $runs.Add(@{ Root = $hit.Root; RelPath = $hit.RelPath; RelDir = $hit.RelDir; FileName = $hit.FileName; Book = $hit.Book; Location = $hit.Location
                        LineNumbers = New-Object System.Collections.Generic.List[int]; Lines = New-Object System.Collections.Generic.List[string] })
                }
                $runs[$runs.Count - 1].LineNumbers.Add([int]$hit.LineNumber)
                $runs[$runs.Count - 1].Lines.Add($hit.Line)
            }
            $order = $null
            $inFile = @($group.Group)
            if ($reverse) {
                $order = [int[]]@(($inFile.Count - 1)..0)
                [array]::Reverse($inFile)
            }
            $parts.Add(@{ Runs = $runs.ToArray(); Order = $order })
            $expected.AddRange([object[]]$inFile)
        }
        return @{ Parts = $parts.ToArray(); Hits = $expected.ToArray() }
    }

    function script:assertSameRows {
        param ($actual, $expected)
        $actual.Count | Should -Be $expected.Count
        for ($i = 0; $i -lt $expected.Count; $i++) {
            ($actual[$i] -join [char]1) | Should -Be ($expected[$i] -join [char]1)
        }
    }
}

Describe "結果のファイル出力" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "ex_tsv"
        for ($i = 0; $i -lt 6; $i++) {
            $lines = @("多い $i", "x", "多い 多い $i", "同じ行に多い 多い 多い")
            if ($i -ge 4) { $lines += "後ろだけ $i" }
            newTsv "$tsvRoot\d$i\book$i.xlsx\S.tsv" $lines
        }
        $contentIndexFiles = newContentIndexFiles $tsvRoot (Join-Path $TestDrive "ex_content_index")
        $script:exportContentIndexFiles = $contentIndexFiles
    }

    Context "上限を超えた分も書く" {
        It "上限 <Limit>・<Mode>・<Filter>・<Format>: 表 + 溢れの出力が、上限なしの出力と同じになる" -ForEach @(
            @{ Limit = 1; Mode = "single"; Filter = ""; Format = "xlsx" }
            @{ Limit = 5; Mode = "parallel"; Filter = ""; Format = "csv" }
            @{ Limit = 7; Mode = "parallel"; Filter = ""; Format = "tsv" }
            @{ Limit = 12; Mode = "single"; Filter = ""; Format = "xlsx" }
            @{ Limit = 100; Mode = "single"; Filter = ""; Format = "csv" }
            @{ Limit = 5; Mode = "parallel"; Filter = "book3"; Format = "tsv" }
            @{ Limit = 5; Mode = "single"; Filter = "BOOK4"; Format = "xlsx" }
            @{ Limit = 5; Mode = "single"; Filter = "存在しない"; Format = "csv" }
        ) {
            $own = newExportWorkspace "w-$Limit-$Mode-$Filter-$Format"
            $workers = if ($Mode -eq "single") { 1 } else { 3 }
            $all = searchContentIndex "多い" $contentIndexFiles $true 0 -workerCount $workers -taskBytes 1
            $expectedHits = @($all.Hits | Where-Object { testHitFilter $_.Book $Filter })
            $result = searchContentIndex "多い" $contentIndexFiles $true $Limit -workerCount $workers -taskBytes 1 -checkEvery 1
            $shown = @($result.Hits | Where-Object { testHitFilter $_.Book $Filter })
            $out = Join-Path $own.Dir "out.$Format"
            $request = newExportRequest (newSource $own $result) $out $shown $Filter "多い" $Format

            invokeSearchExport $request

            $request.Outcome | Should -Be "Done"
            $request.Finished | Should -BeTrue
            $request.Written | Should -Be $expectedHits.Count
            $request.Scope | Should -Be $(if ($result.Truncated) { "Overflow" } else { "All" })
            assertSameRows (readExportRows $out $Format) (getReferenceRows $Format $expectedHits)
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            @(Get-ChildItem -LiteralPath (Join-Path (getSearchOverflowPidDir $own.TmpRoot) "export") -ErrorAction SilentlyContinue).Count | Should -Be 0
        }

        It "ファイルごとのまとまりで渡しても（<Name>）、1 件ずつの値をその順に渡したときと同じ行で書き、溢れも続ける" -ForEach @(
            @{ Name = "見つかった順"; Reverse = $false }
            @{ Name = "並べ替えた順（Order）"; Reverse = $true }
        ) {
            $own = newExportWorkspace "w-parts-$Reverse"
            $result = searchContentIndex "多い" $contentIndexFiles $true 7 -workerCount 1
            $parts = newExportParts $result.Hits $Reverse
            $out = Join-Path $own.Dir "parts.csv"
            $request = newExportRequest (newSource $own $result) $out $parts.Parts "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            $expectedOut = Join-Path $own.Dir "hits.csv"
            $expectedRequest = newExportRequest (newSource $own $result) $expectedOut $parts.Hits "" "多い" "csv"
            invokeSearchExport $expectedRequest

            $request.Written | Should -Be $expectedRequest.Written
            $request.Scope | Should -Be "Overflow"
            assertSameRows (readExportRows $out "csv") (readExportRows $expectedOut "csv")
            # 並べ替えた順のときは、見つかった順と違う順で書いている（Order を当てている）
            ($parts.Hits[0].Line -eq $result.Hits[0].Line) | Should -Be (!$Reverse)
        }

        It "<Format>: ファイルの先頭は BOM 付きの UTF-8 で、行の区切りは CRLF" -ForEach @(@{ Format = "csv" }, @{ Format = "tsv" }) {
            $own = newExportWorkspace "w-bom-$Format"
            $result = searchContentIndex "多い" $contentIndexFiles $true 3 -workerCount 1
            $out = Join-Path $own.Dir "out.$Format"
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" $Format
            invokeSearchExport $request
            $bytes = [System.IO.File]::ReadAllBytes($out)
            $bytes[0..2] | Should -Be @(0xEF, 0xBB, 0xBF)
            $text = [System.Text.Encoding]::UTF8.GetString($bytes)
            ([regex]::Matches($text, "(?<!\r)\n")).Count | Should -Be 0
        }
    }

    Context "先頭だけを書く" {
        It "<Reason>: 照合し直さず、表の分だけを出力して理由を残す" -ForEach @(
            @{ Reason = "CountTimeout" }
            @{ Reason = "Cancelled" }
        ) {
            $own = newExportWorkspace "w-head-$Reason"
            $result = searchContentIndex "多い" $contentIndexFiles $true 3 -workerCount 1
            $source = newSource $own $result
            $source[$Reason] = $true
            $out = Join-Path $own.Dir "out.csv"
            $request = newExportRequest $source $out @($result.Hits) "" "多い" "csv"

            invokeSearchExport $request

            $request.Outcome | Should -Be "Done"
            $request.Scope | Should -Be "HeadOnly"
            $request.HeadOnlyReason | Should -Be $Reason
            $request.Written | Should -Be 3
            assertSameRows (readExportRows $out "csv") (getReferenceRows "csv" $result.Hits)
        }
    }

    Context "中止・失敗" {
        BeforeEach {
            $own = newExportWorkspace "w-stop-$([guid]::NewGuid().ToString('N'))"
            $result = searchContentIndex "多い" $contentIndexFiles $true 3 -workerCount 1
            $out = Join-Path $own.Dir "out.csv"
            [System.IO.File]::WriteAllText($out, "前の結果", ${utf8Bom})
        }

        It "始める前に中止されていたら、書かずに前のファイルを残す" {
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            $request.Stop = $true
            invokeSearchExport $request
            $request.Outcome | Should -Be "Cancelled"
            $request.Finished | Should -BeTrue
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "書いている途中で中止されたら、一時ファイルと .new を消し、前のファイルを残す" {
            $many = 1..3000 | ForEach-Object { [pscustomobject]@{ RelDir = ""; Book = "b.txt"; Location = "p"; LineNumber = $_; Line = "行 $_" } }
            $request = newExportRequest (newSource $own $result) $out $many "" "多い" "csv"
            # 出力先の確かめを通ったあと（書き始める前）に中止を立てる。書いている途中の確かめ（1 行ごと）で止まる
            $script:exportRequest = $request
            Mock testSearchExportTarget { $script:exportRequest.Stop = $true; return "" }
            invokeSearchExport $request
            $request.Outcome | Should -Be "Cancelled"
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            @(Get-ChildItem -LiteralPath (Join-Path (getSearchOverflowPidDir $own.TmpRoot) "export") -ErrorAction SilentlyContinue).Count | Should -Be 0
        }

        It "書いている途中の中止は、次の 1 行で見つける（数百行ごとにしか見ないと、中止を押してから止まるまで数秒かかる）" {
            $many = 1..3000 | ForEach-Object { [pscustomobject]@{ RelDir = ""; Book = "b.txt"; Location = "p"; LineNumber = $_; Line = "行 $_" } }
            $request = newExportRequest (newSource $own $result) $out $many "" "多い" "csv"
            $script:exportRequest = $request
            $script:rowsWritten = 0
            Mock addSearchExportHit { $script:rowsWritten++; if ($script:rowsWritten -eq 7) { $script:exportRequest.Stop = $true } }
            # PowerShell の道の 1 行ごとの確かめを見る（C# の部品の道は、1,000 件ごとに見る。native_export.Tests.ps1）
            setNativeCoreEnabled $false
            try {
                $watch = [System.Diagnostics.Stopwatch]::StartNew()
                invokeSearchExport $request
                $watch.Stop()
            } finally {
                setNativeCoreEnabled $true
            }
            $request.Outcome | Should -Be "Cancelled"
            $script:rowsWritten | Should -Be 7
            $watch.ElapsedMilliseconds | Should -BeLessThan 1000
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "ほかのアプリが開いているときは Locked にして、書き始めない" {
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            $lock = [System.IO.File]::Open($out, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            try {
                invokeSearchExport $request
            } finally {
                $lock.Dispose()
            }
            $request.Outcome | Should -Be "Locked"
            $request.Finished | Should -BeTrue
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "出力先のフォルダを作れないとき（ファイルの下・届かない共有）は、Locked ではなく Failed にして、理由を残す" {
            $blocked = Join-Path $out "sub\a.csv"
            $request = newExportRequest (newSource $own $result) $blocked @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Failed"
            $request.Error | Should -Not -BeNullOrEmpty
            $request.Finished | Should -BeTrue
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "getSearchExportIoOutcome: 共有違反（32）・ロック違反（33）だけ Locked、そのほかの IOException は Failed" -TestCases @(
            @{ Code = 32; Expected = "Locked" }
            @{ Code = 33; Expected = "Locked" }
            @{ Code = 3; Expected = "Failed" }
            @{ Code = 53; Expected = "Failed" }
            @{ Code = 112; Expected = "Failed" }
        ) {
            param ($Code, $Expected)
            $ex = [System.IO.IOException]::new("x", (0x80070000 -bor $Code))
            getSearchExportIoOutcome $ex | Should -Be $Expected
        }

        It "読み取り専用のときは Denied にして、書き始めない" {
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            [System.IO.File]::SetAttributes($out, [System.IO.FileAttributes]::ReadOnly)
            try {
                invokeSearchExport $request
            } finally {
                [System.IO.File]::SetAttributes($out, [System.IO.FileAttributes]::Normal)
            }
            $request.Outcome | Should -Be "Denied"
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "前の出力が止められて残った .new は、次の出力の始めに消える" {
            [System.IO.File]::WriteAllText("$out.new", "古い", ${utf8Bom})
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Error | Should -BeNullOrEmpty
            $request.Outcome | Should -Be "Done"
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Not -Be "前の結果"
        }

        It "前の出力が強制終了で残した .part も、次の出力の始めに消える" {
            [System.IO.File]::WriteAllText("$out.part", "古い", ${utf8Bom})
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            [System.IO.File]::Exists("$out.part") | Should -BeFalse
        }

        It "溢れの置き場所が使えないときは、本文の一時ファイルを出力先の横に作り、終わりに消す" {
            Mock testSearchOverflowRoot { return $false }
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            [System.IO.File]::Exists("$out.part") | Should -BeFalse
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Not -Be "前の結果"
        }

        It "書いている途中で想定外の例外が出たら Failed にして、理由を残し、前のファイルを残す" {
            Mock writeSearchExportBody { throw "壊れた" }
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Failed"
            $request.Error | Should -Be "壊れた"
            $request.Finished | Should -BeTrue
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "出力のために照合し直す間に正規表現の照合が時間切れになったら、表の分だけを書き、理由は ExportTimeout" {
            $source = newSource $own $result
            $source.Truncated = $true
            $request = newExportRequest $source $out @($result.Hits) "" "多い" "csv"
            Mock searchContentIndex { throw "正規表現の照合に時間がかかりすぎるため、検索を中止しました。正規表現を見直してください。" }
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            $request.Scope | Should -Be "HeadOnly"
            $request.HeadOnlyReason | Should -Be "ExportTimeout"
            $request.Written | Should -Be 3
            assertSameRows (readExportRows $out "csv") (getReferenceRows "csv" $result.Hits)
        }

        It "ファイル名も検索した検索（上限 <Limit>）: ファイル名のヒットを先に書き、表 + 溢れの出力が、上限なしの出力と同じになる" -ForEach @(
            @{ Limit = 1 }
            @{ Limit = 2 }
            @{ Limit = 4 }
        ) {
            $own = newExportWorkspace "names-$Limit"
            $targets = selectFileNameTargets ([string[]]@("idx\多い表.xlsx", "idx\sub\多い.docx", "idx\x.txt")) @($own.IndexDir) $own.IndexDir
            $expectedHits = @((searchFileNames $targets "多い" $true $false "" "" 0 -folderNames $true).Hits) + @((searchContentIndex "多い" $contentIndexFiles $true 0 -workerCount 1 -taskBytes 1).Hits)
            $head = searchFileNames $targets "多い" $true $false "" "" $Limit -folderNames $true
            $result = searchContentIndex "多い" $contentIndexFiles $true $Limit -workerCount 1 -taskBytes 1 -checkEvery 1 -headCount $head.Count
            $source = newSource $own $result
            $source.Limit = $Limit
            $source.IncludeFileNames = $true
            $source.IncludeFolderNames = $true
            $source.FileNames = $targets
            $source.FileNamesStamp = getFileNameStamp $own.StatusFile
            $out = Join-Path $own.Dir "out.csv"
            $request = newExportRequest $source $out (@($head.Hits) + @($result.Hits)) "" "多い" "csv"

            invokeSearchExport $request

            $request.Outcome | Should -Be "Done"
            $request.Scope | Should -Be "Overflow"
            $request.IndexChanged | Should -BeFalse
            $request.Written | Should -Be $expectedHits.Count
            assertSameRows (readExportRows $out "csv") (getReferenceRows "csv" $expectedHits)
            # ファイル名のヒットの行は、場所と行番号が空で、種別が「ファイル名」
            $text = [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8)
            $text | Should -Match ([regex]::Escape("idx\多い表.xlsx,,ファイル名,,多い表.xlsx"))
            $text | Should -Match ([regex]::Escape("idx\sub\多い.docx,,ファイル名,,sub\多い.docx"))
        }

        It "照合し直す間に本文インデックスのファイルが変わっていたら、IndexChanged を立てる（変わっていなければ立てない）" -ForEach @(
            @{ Change = $false }
            @{ Change = $true }
        ) {
            $files = @(foreach ($f in $contentIndexFiles) { $f.Clone() })
            $source = newSource $own $result
            $source.Truncated = $true
            if ($Change) {
                $files[0].Size = [long]$files[0].Size + 1
            }
            $source.ContentIndexFiles = $files
            $request = newExportRequest $source $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            $request.IndexChanged | Should -Be $Change
        }

        It "照合し直す間に中止されたら、前のファイルを残す" {
            $source = newSource $own $result
            $source.Truncated = $true
            $request = newExportRequest $source $out @($result.Hits) "" "多い" "csv"
            $script:exportRequest = $request
            Mock searchContentIndex { $script:exportRequest.Stop = $true; return @{ Hits = @(); HitTotal = 0 } }
            invokeSearchExport $request
            $request.Outcome | Should -Be "Cancelled"
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "上限を超えた検索の出力で、溢れを書いている途中（照合し直したヒットの N 件目）に中止されたら、一時ファイルと .new を消し、前のファイルを残す" {
            $source = newSource $own $result
            $source.Truncated = $true
            $request = newExportRequest $source $out @($result.Hits) "" "多い" "csv"
            $script:exportRequest = $request
            $script:rowsFormatted = 0
            # 表の分（3 件）のあと、溢れの 2 件目の組み立てで中止を立てる。次の 1 件の前の確かめで止まる
            Mock toResultCsvLine { $script:rowsFormatted++; if ($script:rowsFormatted -eq 5) { $script:exportRequest.Stop = $true }; return "x" }
            # PowerShell の道の 1 件ごとの確かめを見る（C# の部品の道は、1,000 件ごとに見る。native_export.Tests.ps1）
            setNativeCoreEnabled $false
            try {
                invokeSearchExport $request
            } finally {
                setNativeCoreEnabled $true
            }
            $request.Outcome | Should -Be "Cancelled"
            $request.Finished | Should -BeTrue
            $script:rowsFormatted | Should -Be 5 -Because "溢れの途中で、立った中止の次の 1 件を書かずに止まる（表の分 3 件・溢れの 2 件）"
            [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
            @(Get-ChildItem -LiteralPath (Join-Path (getSearchOverflowPidDir $own.TmpRoot) "export") -ErrorAction SilentlyContinue).Count | Should -Be 0
        }

        It "xlsx: ほかのアプリが開いているときは Locked にして、前のファイルを残す" {
            $xlsx = Join-Path $own.Dir "out.xlsx"
            [System.IO.File]::WriteAllText($xlsx, "前の結果", ${utf8Bom})
            $request = newExportRequest (newSource $own $result) $xlsx @($result.Hits) "" "多い" "xlsx"
            $lock = [System.IO.File]::Open($xlsx, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
            try {
                invokeSearchExport $request
            } finally {
                $lock.Dispose()
            }
            $request.Outcome | Should -Be "Locked"
            [System.IO.File]::Exists("$xlsx.new") | Should -BeFalse
            [System.IO.File]::ReadAllText($xlsx, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
        }

        It "xlsx: 書いている途中で中止されたら、.new を消し、前のファイルを残す" {
            $xlsx = Join-Path $own.Dir "stop.xlsx"
            [System.IO.File]::WriteAllText($xlsx, "前の結果", ${utf8Bom})
            $many = 1..3000 | ForEach-Object { [pscustomobject]@{ RelDir = ""; Book = "b.txt"; Location = "p"; LineNumber = $_; Line = "行 $_" } }
            $request = newExportRequest (newSource $own $result) $xlsx $many "" "多い" "xlsx"
            $script:exportRequest = $request
            Mock testSearchExportTarget { $script:exportRequest.Stop = $true; return "" }
            invokeSearchExport $request
            $request.Outcome | Should -Be "Cancelled"
            [System.IO.File]::ReadAllText($xlsx, [System.Text.Encoding]::UTF8) | Should -Be "前の結果"
            [System.IO.File]::Exists("$xlsx.new") | Should -BeFalse
        }

        It "xlsx: 長すぎるセルを切った数を TruncatedCells に返す" {
            $xlsx = Join-Path $own.Dir "long.xlsx"
            $long = [pscustomobject]@{ RelDir = ""; Book = "b.txt"; Location = "p"; LineNumber = 1; Line = ("あ" * 40000) }
            $short = [pscustomobject]@{ RelDir = ""; Book = "b.txt"; Location = "p"; LineNumber = 2; Line = "短い" }
            $source = newSource $own $result
            $source.Truncated = $false
            $request = newExportRequest $source $xlsx @($long, $short) "" "多い" "xlsx"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            $request.Written | Should -Be 2
            $request.TruncatedCells | Should -Be 1
            $request.DroppedRows | Should -Be 0
        }

        It "出力先がまだ無くても書ける" {
            [System.IO.File]::Delete($out)
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            [System.IO.File]::Exists($out) | Should -BeTrue
        }

        It "出力先の置き場が open_copy でなければ（リンクなど）、書かずに Failed にして知らせる" {
            $tmpRoot = Join-Path $own.Dir "tmp"
            $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv" $tmpRoot
            invokeSearchExport $request
            $request.Outcome | Should -Be "Failed"
            $request.Error | Should -BeLike "出力先の置き場が使えません*"
            [System.IO.File]::Exists("$out.new") | Should -BeFalse
        }

        It "出力先の置き場が、ワークスペースの tmp の open_copy の中なら書ける" {
            $tmpRoot = Join-Path $own.Dir "tmp"
            $copyDir = Join-Path (Join-Path $tmpRoot (getMachineKey)) "open_copy"
            $target = Join-Path (Join-Path $copyDir "abcdef123456") "検索結果.csv"
            $request = newExportRequest (newSource $own $result) $target @($result.Hits) "" "多い" "csv" $tmpRoot
            invokeSearchExport $request
            $request.Outcome | Should -Be "Done"
            [System.IO.File]::Exists($target) | Should -BeTrue
        }
    }
}

Describe "上限を超えた分の照合し直し（writeSearchExportOverflow・testSearchExportIndexChanged・restartSearchExportHeadOnly）" -Tag Io {
    BeforeAll {
        $tsvRoot = Join-Path $TestDrive "ov_tsv"
        for ($i = 0; $i -lt 4; $i++) { newTsv "$tsvRoot\d$i\book$i.xlsx\S.tsv" @("多い $i", "x", "多い 多い") }
        $files = newContentIndexFiles $tsvRoot (Join-Path $TestDrive "ov_content_index")
        $script:exportContentIndexFiles = $files
    }

    It "testSearchExportIndexChanged: 同じなら偽、大きさ・更新日時が違う・無くなったら真" -ForEach @(
        @{ Name = "同じ"; Change = "none"; Expected = $false }
        @{ Name = "大きさが違う"; Change = "size"; Expected = $true }
        @{ Name = "更新日時が違う"; Change = "ticks"; Expected = $true }
        @{ Name = "無くなった"; Change = "path"; Expected = $true }
    ) {
        $list = @(foreach ($f in $files) { $f.Clone() })
        switch ($Change) {
            "size" { $list[0].Size = [long]$list[0].Size + 1 }
            "ticks" { $list[0].Ticks = [long]$list[0].Ticks + 1 }
            "path" { $list[0].Path = "$($list[0].Path).無い" }
        }
        testSearchExportIndexChanged $list | Should -Be $Expected
    }

    It "writeSearchExportOverflow: 表の分（先頭から Limit 件）を飛ばして残りを書く" {
        $own = [Workspace]::new((Join-Path $TestDrive "w-ov"))
        [void][System.IO.Directory]::CreateDirectory($own.Dir)
        $all = (searchContentIndex "多い" $files $true 0 -workerCount 1).Hits
        $result = searchContentIndex "多い" $files $true 5 -workerCount 1
        $out = Join-Path $own.Dir "o.csv"
        $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
        $state = newSearchExportSink "csv" (Join-Path $own.Dir "b.tmp") "$out.new"
        try {
            writeSearchExportOverflow $request $state | Should -BeTrue
            $state.Count | Should -Be ($all.Count - 5)
            $state.TimedOut | Should -BeFalse
        } finally {
            abortSearchExportSink $state
        }
    }

    It "restartSearchExportHeadOnly: 書き直した書き手に表の分だけが入り、理由は ExportTimeout" {
        $own = [Workspace]::new((Join-Path $TestDrive "w-restart"))
        [void][System.IO.Directory]::CreateDirectory($own.Dir)
        $result = searchContentIndex "多い" $files $true 3 -workerCount 1
        $out = Join-Path $own.Dir "o.csv"
        $request = newExportRequest (newSource $own $result) $out @($result.Hits) "" "多い" "csv"
        $body = Join-Path $own.Dir "b.tmp"
        $old = newSearchExportSink "csv" $body "$out.new"
        $fresh = restartSearchExportHeadOnly $request $old $body "$out.new"
        try {
            $fresh.Count | Should -Be 3
            $request.HeadOnlyReason | Should -Be "ExportTimeout"
            $request.Scope | Should -Be "HeadOnly"
        } finally {
            abortSearchExportSink $fresh
        }
    }
}

Describe "getSearchExportScope" -Tag Unit {
    It "<Name>" -ForEach @(
        @{ Name = "上限を超えていない"; Source = @{ Truncated = $false }; Scope = "All"; Reason = "" }
        @{ Name = "上限を超え、照合し直して書ける"; Source = @{ Truncated = $true; CountTimeout = $false; Cancelled = $false }; Scope = "Overflow"; Reason = "" }
        @{ Name = "総数の時間切れ"; Source = @{ Truncated = $true; CountTimeout = $true; Cancelled = $false }; Scope = "HeadOnly"; Reason = "CountTimeout" }
        @{ Name = "検索を止めた"; Source = @{ Truncated = $true; CountTimeout = $false; Cancelled = $true }; Scope = "HeadOnly"; Reason = "Cancelled" }
        @{ Name = "理由が重なったら時間切れを先に"; Source = @{ Truncated = $true; CountTimeout = $true; Cancelled = $true }; Scope = "HeadOnly"; Reason = "CountTimeout" }
    ) {
        $actual = getSearchExportScope $Source
        $actual.Scope | Should -Be $Scope
        $actual.Reason | Should -Be $Reason
    }
}

Describe "書き手(sink)の開閉" -Tag Io {
    It "getSearchExportDelimiter は csv にコンマ、tsv にタブを返す" -TestCases @(
        @{ format = "csv"; expected = "," }
        @{ format = "tsv"; expected = "`t" }
    ) {
        getSearchExportDelimiter $format | Should -Be $expected
    }

    It "<format> は newSearchExportSink で開き、addSearchExportRow で書き、closeSearchExportSink で完成させる" -TestCases @(
        @{ format = "csv" }
        @{ format = "tsv" }
        @{ format = "xlsx" }
    ) {
        $body = Join-Path $TestDrive "$format.body.tmp"
        $out = Join-Path $TestDrive "$format.out"
        $state = newSearchExportSink $format $body $out
        addSearchExportRow $state @("a", "b", "c", "1", "該当行")
        addSearchExportRow $state @("d", "e", "f", "2", "別の行")
        $state.Count | Should -Be 2
        $done = closeSearchExportSink $state $body $out
        $done.DroppedRows | Should -Be 0
        [System.IO.File]::Exists($out) | Should -BeTrue
        (Get-Item -LiteralPath $out).Length | Should -BeGreaterThan 0
    }

    It "abortSearchExportSink は書き手を閉じ、書きかけのファイルを消せる状態にする（null も受ける）" -TestCases @(
        @{ format = "csv" }
        @{ format = "xlsx" }
    ) {
        $body = Join-Path $TestDrive "abort.$format.body.tmp"
        $out = Join-Path $TestDrive "abort.$format.out"
        $state = newSearchExportSink $format $body $out
        addSearchExportRow $state @("a", "b", "c", "1", "x")
        abortSearchExportSink $state
        { Remove-Item -LiteralPath $out, $body -Force -ErrorAction SilentlyContinue } | Should -Not -Throw
        [System.IO.File]::Exists($out) | Should -BeFalse
        { abortSearchExportSink $null } | Should -Not -Throw
    }
}
