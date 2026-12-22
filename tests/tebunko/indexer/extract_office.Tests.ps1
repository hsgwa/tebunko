# 1 ファイルの抽出（tebunko\indexer\extract_office.ps1）のテスト。
# Excel・Word・PowerPoint は使わない。COM の入口の getApp を Mock して、同じ呼び方ができる偽のオブジェクトを返す。
# 偽のオブジェクトは、呼ばれたメソッドと引数を $log に記録し、保存（SaveAs）では本物と同じ形式のファイルを書く。
# C# の部品の .xlsx の読み手で取り込むテストは、置き場（scripts\native）に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ流れる。
# 合成の試験ブックの山（corpus/。tebunko-perfdata に置く）は、tools\fetch_xlsx_corpus.ps1 で取ってきたものを読む。無ければ、手元では
# corpus/ のブックを飛ばし（知らせを 1 行出す）、CI では「山を取ってある」の It が失敗する（tests\helpers\xlsx_manifest.ps1 の assertXlsxCorpus）。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
    # 取り込みの道で確かめる試験ブック。期待の表（tests\testdata\xlsx_answers\manifest.tsv）から取る（冊数・理由をここに書き写さない）。
    # C# が読むブックのうち画面の表示の字の型の答え（local\）のある全部と、Excel に回す全部。合成の山が無ければ corpus/ の行を除く
    . (Join-Path $PSScriptRoot "..\..\helpers\xlsx_manifest.ps1")
    $manifest = @(selectXlsxRows (readXlsxManifest (Join-Path $PSScriptRoot "..\..\testdata\xlsx_answers")) (getXlsxCorpusState))
    $ingestReadCases = @(foreach ($row in @($manifest | Where-Object { $_.Expect -eq "read" -and $_.Answers -contains "local" -and $_.Flags -notcontains "pclocale" })) {
            @{ book = $row.Name; path = $row.Book; root = $row.Root; except = $row.Except }
        })
    $ingestRerouteCases = @(foreach ($row in @($manifest | Where-Object { $_.Expect -eq "reroute" })) {
            @{ book = $row.Name; path = $row.Book; root = $row.Root; reason = $row.Reason }
        })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"
    . "${scriptsDir}\shared\office\office_embedded.ps1"
    . "${scriptsDir}\shared\office\office_app.ps1"
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"

    # Worksheets は、foreach で列挙でき、引数なしの Add() で一時シートを足せる。
    # クラスのメソッドからはテストの変数・関数が見えないため、必要なものはプロパティに持たせる
    class FakeSheets : System.Collections.IEnumerable {
        [System.Collections.Generic.List[object]]$Items = (New-Object System.Collections.Generic.List[object])
        [object]$Temp
        [bool]$Protected
        [System.Collections.ArrayList]$Log
        [object] Add() {
            if ($this.Protected) { throw "ブックの構成は保護されているため変更できません。" }
            [void]$this.Log.Add("AddSheet")
            return $this.Temp
        }
        [System.Collections.IEnumerator] GetEnumerator() { return $this.Items.GetEnumerator() }
    }

    $log = New-Object System.Collections.ArrayList

    function newFake([hashtable]$properties, [hashtable]$methods) {
        $fake = New-Object psobject -Property $properties
        foreach ($name in $methods.Keys) {
            $fake | Add-Member -MemberType ScriptMethod -Name $name -Value $methods[$name]
        }
        return $fake
    }

    function newRange([int]$row, [int]$column, [int]$rows = 1, [int]$columns = 1) {
        return newFake @{ Row = $row; Column = $column; Rows = @{ Count = $rows }; Columns = @{ Count = $columns } } @{}
    }

    # 偽のシート。SaveAs では Excel の「Unicode テキスト」と同じ UTF-16（BOM 付き）で $text を書き、保存の形式と 10 番目の引数（Local）を $log に記録する。
    #   used      : 使用範囲（UsedRange）の @(行, 列, 行数, 列数)
    #   dataLast  : 値のある最後のセルの @(行, 列)（Cells.Find の結果。@(0, 0) は値のあるセルが無い = Find が何も返さない）
    function newSheet([string]$name, [int]$visible, [string]$text, [int[]]$used = @(1, 1, 1, 1), [int[]]$dataLast = @(1, 1)) {
        $cells = newFake @{} @{
            Find = {
                if ($this.DataLast[0] -eq 0) { return $null }
                # 引数の 5 番目が検索の向き（1 = 行ごと → 最後の行、2 = 列ごと → 最後の列）
                if ($args[4] -eq 1) { return newRange $this.DataLast[0] 1 }
                return newRange 1 $this.DataLast[1]
            }
            Item = { return newRange $args[0] $args[1] }
        }
        $cells | Add-Member -NotePropertyName DataLast -NotePropertyValue $dataLast
        $sheet = newFake @{
            Name = $name; Visible = $visible; Index = 0; Text = $text
            UsedRange = (newRange $used[0] $used[1] $used[2] $used[3]); Cells = $cells
        } @{
            Range = {
                $range = newRange 1 1
                $range | Add-Member -NotePropertyName SheetName -NotePropertyValue $this.Name
                $range | Add-Member -MemberType ScriptMethod -Name Copy -Value { [void]$log.Add("Copy:$($this.SheetName)") }
                return $range
            }
            Activate = { [void]$log.Add("Activate:$($this.Name)") }
            SaveAs = {
                [void]$log.Add("SaveAs:$($this.Name):$($args[1]):Local=$($args[9])")
                [System.IO.File]::WriteAllText($args[0], $this.Text, [System.Text.Encoding]::Unicode)
            }
            Delete = { [void]$log.Add("Delete:$($this.Name)"); return $true }  # 本物の Worksheet.Delete は Boolean を返す
        }
        return $sheet
    }

    function newExcel([object[]]$sheets, [switch]$protectedStructure) {
        $worksheets = New-Object FakeSheets
        $index = 0
        foreach ($sheet in $sheets) {
            $index++
            $sheet.Index = $index
            $worksheets.Items.Add($sheet)
        }
        $worksheets.Temp = newSheet "一時" -1 "`t`tデータ`r`n"
        $worksheets.Protected = [bool]$protectedStructure
        $worksheets.Log = $log
        # FileFormat は既定でふつうのブックの値（51 = xlOpenXMLWorkbook）にする。
        # 「形式の分からないバイナリ」の確かめ（testWorkbookFormat）に当たらないようにするため
        $workbook = newFake @{ Worksheets = $worksheets; FileFormat = 51 } @{
            Close = { [void]$log.Add("Close:$($args[0])") }
        }
        $workbooks = newFake @{ Book = $workbook } @{
            Open = {
                [void]$log.Add("Open:$([System.IO.Path]::GetFileName($args[0])):ReadOnly=$($args[2]):Password=$($args[4])")
                return $this.Book
            }
        }
        return newFake @{ Workbooks = $workbooks } @{}
    }

    # 偽の Word・PowerPoint が「新形式で保存」するときに書く、最小限の .docx / .pptx
    function writeMinimalDocx([string]$path, [string]$text) {
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry("word/document.xml").Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write("<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`"><w:body><w:p><w:r><w:t>$text</w:t></w:r></w:p></w:body></w:document>")
            $writer.Dispose()
        } finally {
            $zip.Dispose()
            $stream.Dispose()
        }
    }

    function writeMinimalPptx([string]$path, [string]$text) {
        $pNs = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $slideRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
        $entries = [ordered]@{
            "ppt/presentation.xml"            = "<p:presentation $pNs><p:sldIdLst><p:sldId id=`"256`" r:id=`"rId2`"/></p:sldIdLst></p:presentation>"
            "ppt/_rels/presentation.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId2`" Type=`"$slideRel`" Target=`"slides/slide1.xml`"/></Relationships>"
            "ppt/slides/slide1.xml"           = "<p:sld $pNs><p:cSld><p:spTree><p:sp><p:nvSpPr><p:cNvPr id=`"2`" name=`"s`"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>$text</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"
        }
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

    # 「形式の分からないバイナリ」（ZIPでもCFBでもなく、先頭4KBにNULを含む）の見た目のファイルを作る
    function writeUnknownBinary([string]$path) {
        $bytes = New-Object byte[] 2048
        (New-Object System.Random(1)).NextBytes($bytes)
        $bytes[0] = 0x12  # ZIP・CFBの先頭バイトと重ならないようにする
        [System.IO.File]::WriteAllBytes($path, $bytes)
    }

    function newWord([string]$text) {
        $doc = newFake @{ Text = $text } @{
            Repaginate = { [void]$log.Add("Repaginate") }
            SaveAs2 = {
                [void]$log.Add("SaveAs2:$([System.IO.Path]::GetFileName($args[0])):$($args[1])")
                writeMinimalDocx $args[0] $this.Text
            }
            Close = { [void]$log.Add("Close:$($args[0])") }
        }
        $documents = newFake @{ Doc = $doc } @{
            Open = {
                $format = $(if ($args[9] -eq [Type]::Missing) { "Auto" } else { $args[9] })
                [void]$log.Add("Open:$([System.IO.Path]::GetFileName($args[0])):ReadOnly=$($args[2]):Password=$($args[4]):Visible=$($args[11]):Format=$format")
                return $this.Doc
            }
        }
        return newFake @{ Documents = $documents } @{}
    }

    function newPowerPoint([string]$text) {
        $pres = newFake @{ Text = $text } @{
            SaveAs = {
                [void]$log.Add("SaveAs:$([System.IO.Path]::GetFileName($args[0])):$($args[1])")
                writeMinimalPptx $args[0] $this.Text
            }
            Close = { [void]$log.Add("Close") }
        }
        $presentations = newFake @{ Pres = $pres } @{
            Open = {
                # パスの後ろに ::dummy:: が付くため、GetFileName ではなく最後の \ から後ろを取る
                [void]$log.Add("Open:$([regex]::Match($args[0], '[^\\]+$').Value):$($args[1]),$($args[2]),$($args[3])")
                return $this.Pres
            }
        }
        return newFake @{ Presentations = $presentations } @{}
    }

    function readTsv([string]$name) {
        return [System.IO.File]::ReadAllText((Join-Path $tmpDir $name))
    }

    function listTmp {
        return @(Get-ChildItem -LiteralPath $tmpDir -File | ForEach-Object { $_.Name } | Sort-Object)
    }
}

Describe "extractWorkbook（偽の Excel）" -Tag Io {
    BeforeAll {
        $tmpDir = Join-Path $TestDrive "tmp"
        $source = Join-Path $TestDrive "見積[1].xlsx"
        [System.IO.File]::WriteAllText($source, "元のファイル")

        Mock releaseComObject {}
    }

    BeforeEach {
        $log.Clear()
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "表示しているシートだけを、地域の設定の規則（Local を True）でテキスト保存して書き出し、空のシートは TSV にしない" {
        $excel = newExcel @(
            (newSheet "売上" -1 "品名`t金額`r`nりんご`t100`r`n"),
            (newSheet "非表示" 0 "隠し`r`n"),
            (newSheet "完全に非表示" 2 "隠し`r`n"),
            (newSheet "空" -1 "")
        )
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        listTmp | Should -Be @("売上.tsv")
        readTsv "売上.tsv" | Should -Be "品名`t金額`r`nりんご`t100`r`n"
        @($log | Where-Object { $_ -like "SaveAs:*" }) -join "|" | Should -Be "SaveAs:売上:42:Local=True|SaveAs:空:42:Local=True"
    }

    It "作業フォルダのコピーを読み取り専用・ダミーのパスワードで開き、保存せずに閉じてコピーを消す" {
        $excel = newExcel @((newSheet "Sheet1" -1 "a`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        [void](extractWorkbook $source)
        # 元と同じファイル名のコピーを開く（CELL("filename") の表示値を変えないため）
        $log[0] | Should -Be "Open:見積[1].xlsx:ReadOnly=True:Password=dummy"
        $log[-1] | Should -Be "Close:False"
        Test-Path -LiteralPath (Join-Path $tmpDir "見積[1].xlsx") | Should -Be $false
        [System.IO.File]::ReadAllText($source) | Should -Be "元のファイル"
    }

    It "使用範囲の左上が A1 でないシートは、A1 からの位置に戻す" {
        $excel = newExcel @((newSheet "D5から" -1 "a`tb`r`nc`td`r`n" @(2, 3, 2, 2) @(3, 4)))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        [void](extractWorkbook $source)
        readTsv "D5から.tsv" | Should -Be "`r`n`t`ta`tb`r`n`t`tc`td`r`n"
    }

    It "使用範囲がデータよりずっと広いシートは、データの範囲だけを一時シートにコピーして書き出し、一時シートを消す" {
        # 使用範囲は 1,048,576 行 × 2 列、データは 3 行 × 2 列
        $excel = newExcel @((newSheet "肥大" -1 "元のシート`r`n" @(1, 1, 1048576, 2) @(3, 2)))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        ($log | Where-Object { $_ -notlike "Open:*" -and $_ -notlike "Close:*" }) -join "|" |
            Should -Be "AddSheet|Copy:肥大|Activate:一時|SaveAs:一時:42:Local=True|Delete:一時"
        readTsv "肥大.tsv" | Should -Be "`t`tデータ`r`n"
    }

    It "一時シートを足せない（ブックの構成が保護されている）ときは、元のシートをそのまま書き出す" {
        $excel = newExcel @((newSheet "肥大" -1 "元のシート`r`n" @(1, 1, 1048576, 2) @(3, 2))) -protectedStructure
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        readTsv "肥大.tsv" | Should -Be "元のシート`r`n"
    }

    # used: 使用範囲（開始行・開始列・行数・列数）、data: データのある範囲（行数・列数）
    It "<name>" -TestCases @(
        @{ name = "使用範囲とデータの差が小さいシートは、一時シートを使わない"; used = @(1, 1, 100, 10); data = @(90, 10) }
        # 差は 10 万セルたらず
        @{ name = "使用範囲が広くても、データがそのほとんどを占めるシートは一時シートを使わない"; used = @(1, 1, 1048576, 2); data = @(1000000, 2) }
    ) {
        param ($name, $used, $data)
        $excel = newExcel @((newSheet "シート" -1 "a`r`n" $used $data))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        @($log | Where-Object { $_ -eq "AddSheet" }).Count | Should -Be 0
    }

    It "書式だけで値のあるセルが無い広いシートは、一時シートを使わずにそのまま書き出す（空のシートとして扱う）" {
        $excel = newExcel @((newSheet "書式だけ" -1 "" @(1, 1, 1048576, 16384) @(0, 0)))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 0
        @($log | Where-Object { $_ -eq "AddSheet" }).Count | Should -Be 0
        @(listTmp).Count | Should -Be 0
    }

    It "一時シートにコピーできなかったときは、一時シートを消して元のシートをそのまま書き出す" {
        $sheet = newSheet "肥大" -1 "元のシート`r`n" @(1, 1, 1048576, 2) @(3, 2)
        $sheet | Add-Member -MemberType ScriptMethod -Name Range -Value {
            $range = newRange 1 1
            $range | Add-Member -MemberType ScriptMethod -Name Copy -Value { throw "コピーできません" }
            return $range
        } -Force
        $excel = newExcel @($sheet)
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        extractWorkbook $source | Should -Be 1
        ($log | Where-Object { $_ -notlike "Open:*" -and $_ -notlike "Close:*" }) -join "|" |
            Should -Be "AddSheet|Delete:一時|Activate:肥大|SaveAs:肥大:42:Local=True"
        readTsv "肥大.tsv" | Should -Be "元のシート`r`n"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "肥大 の使用範囲を縮められませんでした" }
    }

    It "作業フォルダ＋ファイル名が長すぎて Excel で開けないときは、短い名前のコピーを開く" {
        $longName = ("長" * 200) + ".xlsx"
        $longSource = toLongPath (Join-Path $TestDrive $longName)
        [System.IO.File]::WriteAllText($longSource, "元のファイル")
        $excel = newExcel @((newSheet "Sheet1" -1 "a`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        try {
            extractWorkbook (Join-Path $TestDrive $longName) | Should -Be 1
            $log[0] | Should -Be "Open:source.xlsx:ReadOnly=True:Password=dummy"
            Test-Path -LiteralPath (Join-Path $tmpDir "source.xlsx") | Should -Be $false
        } finally {
            # TestDrive の後片付けは 260 文字を超えるパスを消せない（一時フォルダが残る）ため、ここで消す
            [System.IO.File]::Delete($longSource)
        }
    }

    It "新形式（ZIP）のブックは、図形・コメントの文字を別の場所の TSV にする" {
        $zipSource = Join-Path $TestDrive "図形あり.xlsx"
        $xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $entries = [ordered]@{
            "xl/workbook.xml" = "<workbook $xNs><sheets><sheet name=`"売上`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
            "xl/_rels/workbook.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet1.xml`"/></Relationships>"
            "xl/worksheets/sheet1.xml" = "<worksheet $xNs/>"
            "xl/worksheets/_rels/sheet1.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/comments`" Target=`"../comments1.xml`"/></Relationships>"
            "xl/comments1.xml" = "<comments $xNs><commentList><comment ref=`"B2`"><text><t>税抜</t></text></comment></commentList></comments>"
        }
        $stream = [System.IO.File]::Create($zipSource)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()

        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $zipSource | Should -Be 2
        listTmp | Should -Be @("売上.tsv", "売上[comment].tsv")
        readTsv "売上[comment].tsv" | Should -Be "B2`t税抜`r`n"
    }

    It "グラフ・SmartArt の部品が壊れていても、そのグラフだけを空にしてログに書き、ほかの図形・セルは取り込む" {
        $zipSource = Join-Path $TestDrive "グラフ壊れ.xlsx"
        $xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $xdrNs = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        $cNs = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $anchor = "<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:graphicFrame macro=`"`"><xdr:nvGraphicFramePr><xdr:cNvPr id=`"3`" name=`"c`"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>" +
            "<a:graphic><a:graphicData><c:chart $cNs r:id=`"rId1`"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"
        $entries = [ordered]@{
            "xl/workbook.xml" = "<workbook $xNs><sheets><sheet name=`"売上`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
            "xl/_rels/workbook.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet1.xml`"/></Relationships>"
            "xl/worksheets/sheet1.xml" = "<worksheet $xNs/>"
            "xl/worksheets/_rels/sheet1.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/drawing`" Target=`"../drawings/drawing1.xml`"/></Relationships>"
            "xl/drawings/drawing1.xml" = "<xdr:wsDr $xdrNs>$anchor</xdr:wsDr>"
            "xl/drawings/_rels/drawing1.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/chart`" Target=`"../charts/chart1.xml`"/></Relationships>"
            "xl/charts/chart1.xml" = "<c:chartSpace $cNs><c:chart>"  # 閉じタグが無い壊れたXML
        }
        $stream = [System.IO.File]::Create($zipSource)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()

        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        extractWorkbook $zipSource | Should -Be 1
        listTmp | Should -Be @("売上.tsv")
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "一部を読み取れませんでした.*xl/charts/chart1\.xml" }
    }

    It "ヘッダー・フッターの文字は、別の場所の TSV（文字だけの行）にする。壊れていればそのシートの分だけ読まずにログへ書く" {
        $zipSource = Join-Path $TestDrive "ヘッダーあり.xlsx"
        $xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $entries = [ordered]@{
            "xl/workbook.xml" = "<workbook $xNs><sheets><sheet name=`"売上`" sheetId=`"1`" r:id=`"rId1`"/><sheet name=`"壊れ`" sheetId=`"2`" r:id=`"rId2`"/></sheets></workbook>"
            "xl/_rels/workbook.xml.rels" = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet1.xml`"/><Relationship Id=`"rId2`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet2.xml`"/></Relationships>"
            "xl/worksheets/sheet1.xml" = "<worksheet $xNs><sheetData/><headerFooter><oddHeader>&amp;L社外秘&amp;R&amp;P</oddHeader></headerFooter></worksheet>"
            "xl/worksheets/sheet2.xml" = "<worksheet $xNs><sheetData/><headerFooter><oddHeader>&amp;C壊れ"  # 閉じタグが無い壊れたXML
        }
        $stream = [System.IO.File]::Create($zipSource)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()

        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"), (newSheet "壊れ" -1 "見出し`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        extractWorkbook $zipSource | Should -Be 3
        listTmp | Should -Be @("壊れ.tsv", "売上.tsv", "売上[header_footer].tsv")
        readTsv "売上[header_footer].tsv" | Should -Be "社外秘`r`n"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "一部を読み取れませんでした.*xl/worksheets/sheet2\.xml" }
    }

    It "図形（drawingN.xml）が部品のサイズの上限を超えたら、部品名・大きさをインデックス作成のログに書き、セルの値は取り込む" {
        $zipSource = Join-Path $TestDrive "図形大きすぎ.xlsx"
        $xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $xdrNs = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

        $workbookXml = "<workbook $xNs><sheets><sheet name=`"売上`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
        $workbookRelsXml = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet1.xml`"/></Relationships>"
        $sheetXml = "<worksheet $xNs/>"
        $sheetRelsXml = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/drawing`" Target=`"../drawings/drawing1.xml`"/></Relationships>"
        $drawingXml = "<xdr:wsDr $xdrNs>$('<!-- big -->' * 50)</xdr:wsDr>"

        # drawing1.xml だけが上限を超えるように、ほかの部品の大きさから上限を決める（読む順で先に超えないようにする）
        $otherParts = @($workbookXml, $workbookRelsXml, $sheetXml, $sheetRelsXml)
        $maxOtherBytes = ($otherParts | ForEach-Object { [System.Text.Encoding]::UTF8.GetByteCount($_) } | Measure-Object -Maximum).Maximum
        $drawingBytes = [System.Text.Encoding]::UTF8.GetByteCount($drawingXml)
        $drawingBytes | Should -BeGreaterThan $maxOtherBytes

        $entries = [ordered]@{
            "xl/workbook.xml" = $workbookXml
            "xl/_rels/workbook.xml.rels" = $workbookRelsXml
            "xl/worksheets/sheet1.xml" = $sheetXml
            "xl/worksheets/_rels/sheet1.xml.rels" = $sheetRelsXml
            "xl/drawings/drawing1.xml" = $drawingXml
        }
        $stream = [System.IO.File]::Create($zipSource)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()

        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        $orig = $script:zipPartMaxBytes
        $script:zipPartMaxBytes = $maxOtherBytes + 1
        try {
            extractWorkbook $zipSource | Should -Be 1
            listTmp | Should -Be @("売上.tsv")
            # 原因を調べられるよう、部品名・大きさ・部品ごとか合計かをインデックス作成のログに書く（画面には出さない）
            Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "サイズの上限（部品ごと）を超えました.*xl/drawings/drawing1\.xml" }
        } finally {
            $script:zipPartMaxBytes = $orig
        }
    }

    It "グラフ（xl/charts/chart1.xml）だけが部品のサイズの上限を超えても、そのグラフだけを空にし、部品名・大きさをログに書いて、ほかの図形・セルは取り込む" {
        $zipSource = Join-Path $TestDrive "グラフ大きすぎ.xlsx"
        $xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $xdrNs = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        $cNs = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $anchor = "<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
            "<xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
            "<xdr:graphicFrame macro=`"`"><xdr:nvGraphicFramePr><xdr:cNvPr id=`"3`" name=`"c`"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/>" +
            "<a:graphic><a:graphicData><c:chart $cNs r:id=`"rId1`"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>"

        $workbookXml = "<workbook $xNs><sheets><sheet name=`"売上`" sheetId=`"1`" r:id=`"rId1`"/></sheets></workbook>"
        $workbookRelsXml = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/worksheet`" Target=`"worksheets/sheet1.xml`"/></Relationships>"
        $sheetXml = "<worksheet $xNs/>"
        $sheetRelsXml = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/drawing`" Target=`"../drawings/drawing1.xml`"/></Relationships>"
        $drawingXml = "<xdr:wsDr $xdrNs>$anchor</xdr:wsDr>"
        $drawingRelsXml = "<Relationships $relNs><Relationship Id=`"rId1`" Type=`"$officeRel/chart`" Target=`"../charts/chart1.xml`"/></Relationships>"
        $chartXml = "<c:chartSpace $cNs>$('<!-- big -->' * 100)</c:chartSpace>"

        # chart1.xml だけが上限を超えるように、ほかの部品の大きさから上限を決める（読む順で先に超えないようにする）
        $otherParts = @($workbookXml, $workbookRelsXml, $sheetXml, $sheetRelsXml, $drawingXml, $drawingRelsXml)
        $maxOtherBytes = ($otherParts | ForEach-Object { [System.Text.Encoding]::UTF8.GetByteCount($_) } | Measure-Object -Maximum).Maximum
        $chartBytes = [System.Text.Encoding]::UTF8.GetByteCount($chartXml)
        $chartBytes | Should -BeGreaterThan $maxOtherBytes

        $entries = [ordered]@{
            "xl/workbook.xml" = $workbookXml
            "xl/_rels/workbook.xml.rels" = $workbookRelsXml
            "xl/worksheets/sheet1.xml" = $sheetXml
            "xl/worksheets/_rels/sheet1.xml.rels" = $sheetRelsXml
            "xl/drawings/drawing1.xml" = $drawingXml
            "xl/drawings/_rels/drawing1.xml.rels" = $drawingRelsXml
            "xl/charts/chart1.xml" = $chartXml
        }
        $stream = [System.IO.File]::Create($zipSource)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        foreach ($name in $entries.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($name).Open(), (New-Object System.Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
        $zip.Dispose()
        $stream.Dispose()

        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        $orig = $script:zipPartMaxBytes
        $script:zipPartMaxBytes = $maxOtherBytes + 1
        try {
            extractWorkbook $zipSource | Should -Be 1
            listTmp | Should -Be @("売上.tsv")
            Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "一部を読み取れませんでした.*xl/charts/chart1\.xml" }
            # 原因を調べられるよう、部品名・大きさ・部品ごとか合計かをインデックス作成のログに書く（画面には出さない）
            Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "サイズの上限（部品ごと）を超えました.*xl/charts/chart1\.xml" }
        } finally {
            $script:zipPartMaxBytes = $orig
        }
    }

    It "図形・コメントを読めなくても（サイズの上限以外の壊れ方）、セルの値は取り込み、サイズの上限の詳細はログに書かない" {
        $broken = Join-Path $TestDrive "壊れたZIP.xlsx"
        [System.IO.File]::WriteAllBytes($broken, [byte[]](0x50, 0x4B, 0x03, 0x04, 0x00))
        $excel = newExcel @((newSheet "売上" -1 "品名`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        extractWorkbook $broken | Should -Be 1
        listTmp | Should -Be @("売上.tsv")
        Should -Invoke writeIndexerLog -Times 0 -Exactly -Scope It -ParameterFilter { "$text" -match "サイズの上限" }
    }

    It "開けない（パスワード付きなど）ときは例外を返す" {
        $workbooks = newFake @{} @{ Open = { throw "パスワードが正しくありません。" } }
        $excel = newFake @{ Workbooks = $workbooks } @{}
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*パスワードが正しくありません。*"
    }
}

Describe "extractDocument（偽の Word・PowerPoint）" -Tag Io {
    BeforeAll {
        $tmpDir = Join-Path $TestDrive "tmp"

        Mock releaseComObject {}
    }

    BeforeEach {
        $log.Clear()
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "新形式（.docx）は Word を使わずに読む" {
        $source = Join-Path $TestDrive "報告書.docx"
        writeMinimalDocx $source "新形式の本文"
        Mock getApp { throw "Word を起動してはいけない" }

        extractDocument $source | Should -Be 1
        (readTsv "page_001.tsv").Trim() | Should -Be "新形式の本文"
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "新形式（.docx）のコピーを読み終えて消せないときは、テキスト・PDF と同じ「作業領域のコピーを消せませんでした」になる" {
        $source = Join-Path $TestDrive "消せない.docx"
        writeMinimalDocx $source "本文"
        Mock getApp { throw "Word を起動してはいけない" }
        $copy = Join-Path $tmpDir "source.docx"
        $script:holdCopy = $null
        Mock readDocumentUnits {
            $script:holdCopy = [System.IO.File]::Open($copy, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
            return (New-Object System.Collections.Specialized.OrderedDictionary)
        }
        try {
            { extractDocument $source } | Should -Throw "作業領域のコピーを消せませんでした: *"
        } finally {
            if ($script:holdCopy) { $script:holdCopy.Dispose() }
        }
    }

    It "埋め込んだファイルが壊れていても本文は取り込み、読めなかった埋め込みはログに残す" {
        $source = Join-Path $TestDrive "埋め込み入り.docx"
        $officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        $wNs = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        $enc = New-Object System.Text.UTF8Encoding($false)
        function addEntry($zip, [string]$name, [byte[]]$bytes) {
            $w = $zip.CreateEntry($name).Open(); $w.Write($bytes, 0, $bytes.Length); $w.Dispose()
        }
        # 中身が壊れた xlsx（workbook.xml が閉じていない）
        $inner = New-Object System.IO.MemoryStream
        $innerZip = New-Object System.IO.Compression.ZipArchive($inner, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        addEntry $innerZip "xl/workbook.xml" $enc.GetBytes("<workbook><sheets>")
        $innerZip.Dispose()
        $stream = [System.IO.File]::Create($source)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            addEntry $zip "word/document.xml" $enc.GetBytes("<w:document $wNs><w:body><w:p><w:r><w:t>本文</w:t></w:r></w:p><w:p><w:r><w:object><o:OLEObject Type=`"Embed`" r:id=`"rId5`"/></w:object></w:r></w:p></w:body></w:document>")
            addEntry $zip "word/_rels/document.xml.rels" $enc.GetBytes("<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId5`" Type=`"$officeRel/package`" Target=`"embeddings/bad.xlsx`"/></Relationships>")
            addEntry $zip "word/embeddings/bad.xlsx" $inner.ToArray()
        } finally {
            $zip.Dispose()
            $stream.Dispose()
        }
        Mock writeIndexerLog {}
        Mock getApp { throw "Word を起動してはいけない" }

        extractDocument $source | Should -Be 1
        (readTsv "page_001.tsv").Trim() | Should -Be "本文"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "埋め込みを読み取れませんでした.*bad\.xlsx" }
    }

    It "旧形式（.doc）は Word で読み取り専用・ウィンドウ無しで開き、ページ割りを確定させてから .docx で保存して読む" {
        $source = Join-Path $TestDrive "旧形式.doc"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00))
        $word = newWord "旧形式の本文"
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        extractDocument $source | Should -Be 1
        (readTsv "page_001.tsv").Trim() | Should -Be "旧形式の本文"
        $log -join "|" | Should -Be "Open:source.doc:ReadOnly=True:Password=dummy:Visible=False:Format=Auto|Repaginate|SaveAs2:converted.docx:12|Close:0"
        # 作業ファイル（コピーと TSV）は消す
        listTmp | Should -Be @("page_001.tsv")
    }

    It "拡張子と中身が違うファイル（中身が旧形式の .docx）は、旧形式の拡張子を付け直して Word で開く" {
        $source = Join-Path $TestDrive "中身はdoc.docx"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00))
        $word = newWord "中身は旧形式"
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        extractDocument $source | Should -Be 1
        $log[0] | Should -BeLike "Open:source.doc:*"
    }

    It "旧形式（.ppt）は PowerPoint でウィンドウ無し・ダミーのパスワード付きで開き、.pptx で保存して読む" {
        $source = Join-Path $TestDrive "提案.ppt"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00))
        $ppt = newPowerPoint "旧形式のスライド"
        Mock getApp { $ppt } -ParameterFilter { $name -eq "PowerPoint" }

        extractDocument $source | Should -Be 1
        (readTsv "slide_001.tsv").Trim() | Should -Be "旧形式のスライド"
        # ファイル名の後ろの ::dummy:: で、パスワード付きのファイルはダイアログを出さずにエラーになる
        $log -join "|" | Should -Be "Open:source.ppt::dummy:::-1,0,0|SaveAs:converted.pptx:24|Close"
        listTmp | Should -Be @("slide_001.tsv")
    }

    It "新形式でも旧形式でもない .pptx は、PowerPoint に渡さずに失敗にする（作業ファイルは消す）" {
        $source = Join-Path $TestDrive "壊れたファイル.pptx"
        [System.IO.File]::WriteAllText($source, "中身はテキスト")
        Mock getApp { throw "PowerPoint を起動してはいけない" }

        { extractDocument $source } | Should -Throw -ExpectedMessage "*PowerPointのファイルではありません*"
        Should -Invoke getApp -Times 0 -Exactly -Scope It
        (listTmp).Count | Should -Be 0
    }

    It "Word が保存に失敗しても、文書を閉じて作業ファイルを消す" {
        $source = Join-Path $TestDrive "保存失敗.doc"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00))
        $word = newWord ""
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name SaveAs2 -Value { throw "保存できません。" } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        { extractDocument $source } | Should -Throw -ExpectedMessage "*保存できません。*"
        $log[-1] | Should -Be "Close:0"
        (listTmp).Count | Should -Be 0
    }
}

Describe "ingestFile" -Tag Io {
    BeforeAll {
        Mock ingestWorkbook { "Excel" }
        Mock extractDocument { "Word・PowerPoint" }
    }

    It "拡張子で Excel とそれ以外に振り分ける" {
        ingestFile "a.xlsx" | Should -Be "Excel"
        ingestFile "a.XLS" | Should -Be "Excel"
        ingestFile "a.docx" | Should -Be "Word・PowerPoint"
        ingestFile "a.ppt" | Should -Be "Word・PowerPoint"
    }

    It "<path> は、timing を <entry> の入口へそのまま渡す（コピーの時間を種類ごとに数えるため）" -TestCases @(
        @{ path = "a.txt"; entry = "extractTextFile" }
        @{ path = "a.pdf"; entry = "extractPdfFile" }
        @{ path = "a.xlsx"; entry = "ingestWorkbook" }
        @{ path = "a.docx"; entry = "extractDocument" }
    ) {
        param($path, $entry)
        $timing = @{ CopyMs = 0.0 }
        . "${scriptsDir}\tebunko\indexer\extract_text.ps1"
        . "${scriptsDir}\tebunko\indexer\extract_pdf.ps1"
        Mock extractTextFile { 1 }
        Mock extractPdfFile { 1 }
        [void](ingestFile $path $timing)
        Should -Invoke $entry -Times 1 -Exactly -Scope It -ParameterFilter { $null -ne $timing -and $timing.ContainsKey("CopyMs") }
    }
}

Describe "ingestWorkbook（C# の部品で読むか、Excel で読むか、Excel の持ち主に回すか）" -Tag Io {
    # C# の部品・C# の読み手・Excel の道は Mock にして、道の選び方だけを確かめる（DLL の有無によらず流れる）
    BeforeAll {
        Mock extractWorkbook { 7 }
    }
    AfterEach {
        $script:officeUnavailable = $false
        $script:officeAssigned = $false
    }

    It "<name>" -TestCases @(
        @{ name = "C# の部品が読めば、その数を返し Excel は使わない"; path = "a.xlsx"; core = $true; native = 3; unavailable = $true; assigned = $false; expected = 3; excel = 0; nativeCalls = 1 }
        @{ name = "C# の部品が読めば、Excel を使えるときも Excel は使わない"; path = "a.XLSM"; core = $true; native = 0; unavailable = $false; assigned = $false; expected = 0; excel = 0; nativeCalls = 1 }
        @{ name = "C# が回すと決めたブックは、Excel を使えるならその場で Excel で読む（ワーカーの数が 0）"; path = "a.xlsx"; core = $true; native = -1; unavailable = $false; assigned = $false; expected = 7; excel = 1; nativeCalls = 1 }
        @{ name = "C# の部品が無ければ、Excel を使えるなら Excel で読む"; path = "a.xlsx"; core = $false; native = 3; unavailable = $false; assigned = $false; expected = 7; excel = 1; nativeCalls = 0 }
        @{ name = "旧形式・バイナリ形式（.xls）は、C# の部品があっても Excel"; path = "a.xls"; core = $true; native = 3; unavailable = $false; assigned = $false; expected = 7; excel = 1; nativeCalls = 0 }
        @{ name = "Excel の持ち主に回されたブックは、C# で読み直さずに Excel で読む"; path = "a.xlsx"; core = $true; native = 3; unavailable = $false; assigned = $true; expected = 7; excel = 1; nativeCalls = 0 }
    ) {
        param ($name, $path, $core, $native, $unavailable, $assigned, $expected, $excel, $nativeCalls)
        $global:testNativeCore = $(if ($core) { @{ Contract = 0 } } else { $null })
        $global:testNativeCount = $native
        Mock getNativeCore { $global:testNativeCore }
        Mock readWorkbookWithNative { $global:testNativeCount }
        $script:officeUnavailable = $unavailable
        $script:officeAssigned = $assigned
        try {
            ingestWorkbook $path | Should -Be $expected
        } finally {
            Remove-Variable -Name testNativeCore, testNativeCount -Scope Global
        }
        Should -Invoke extractWorkbook -Times $excel -Exactly -Scope It
        Should -Invoke readWorkbookWithNative -Times $nativeCalls -Exactly -Scope It
    }

    It "Office を持たないワーカーでは、<name>「Office が要る」の例外にして Excel の持ち主に回す" -TestCases @(
        @{ name = "C# が回すと決めたブックは"; core = $true; path = "a.xlsx" }
        @{ name = "C# の部品が無ければ"; core = $false; path = "a.xlsx" }
        @{ name = "C# で読まない拡張子は"; core = $true; path = "a.xlsb" }
    ) {
        param ($name, $core, $path)
        $global:testNativeCore = $(if ($core) { @{ Contract = 0 } } else { $null })
        Mock getNativeCore { $global:testNativeCore }
        Mock readWorkbookWithNative { -1 }
        $script:officeUnavailable = $true
        $caught = $null
        try {
            try { [void](ingestWorkbook $path) } catch { $caught = $_.Exception.GetBaseException() }
        } finally {
            Remove-Variable -Name testNativeCore -Scope Global
        }
        $caught -is [System.OperationCanceledException] | Should -Be $true
        $caught.Message | Should -Be ${officeRequiredMessage}
        Should -Invoke extractWorkbook -Times 0 -Exactly -Scope It
    }

    It "取り込みのワーカーに渡された Office の要否（task.Office）で、Office を持たない読み方か・Excel の持ち主に渡されたかを決める（司令のスレッドでは変えない）" {
        setIngestOfficeMode @{ RelPath = "a.xlsx"; Office = $false }
        $script:officeUnavailable | Should -Be $true
        $script:officeAssigned | Should -Be $false
        setIngestOfficeMode @{ RelPath = "a.xlsx"; Office = $true }
        $script:officeUnavailable | Should -Be $false
        $script:officeAssigned | Should -Be $true
        setIngestOfficeMode @{ RelPath = "a.xlsx" }
        $script:officeUnavailable | Should -Be $false
        $script:officeAssigned | Should -Be $true
    }
}

Describe "ingestWorkbook（C# の部品の読み手で取り込む。DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    # 試験ブック（tests\testdata\xlsx_answers と合成の山）を Office を持たないワーカーとして取り込み、作業フォルダに書いた TSV が Excel の道の字
    # （Excel の答え local\。prettyTsv が書くのと同じく、末尾に CRLF・BOM 付きの UTF-8）とバイト単位で同じか、期待の表（manifest.tsv）の
    # 理由で Excel の持ち主に回すことを確かめる。どのブックを確かめるかは manifest から取る（BeforeDiscovery）
    BeforeAll {
        . "$PSScriptRoot\..\..\helpers\xlsx_manifest.ps1"

        # 書いたシートの TSV（作業フォルダ）を答え（シート名 → 末尾の CRLF を除いた中身）と比べ、違いを「<シート>: …」の並びで返す。
        # 書いた TSV は、答えに末尾の CRLF を足して BOM 付きの UTF-8 にしたものとバイト単位で同じ。同じにできないと決めたセル（manifest の except）の
        # あるブックは、書いた TSV がその形（BOM 付きの UTF-8・末尾の CRLF）であることを確かめてから、両方のそのセルを同じ印に置き換えて比べる
        function script:compareIngestSheets([hashtable]$answers, [string[]]$except) {
            $differences = New-Object System.Collections.Generic.List[string]
            $texts = @{}
            foreach ($name in @($answers.Keys)) {
                [byte[]]$bytes = [System.IO.File]::ReadAllBytes((Join-Path $tmpDir (toIndexFileName $name)))
                $texts[$name] = [System.Text.Encoding]::UTF8.GetString($bytes, 3, [Math]::Max(0, $bytes.Length - 3)) -replace "`r`n$", ""
                $source = $(if (@($except).Count -gt 0) { $texts[$name] } else { $answers[$name] })
                [byte[]]$expected = ${utf8Bom}.GetPreamble() + ${utf8Bom}.GetBytes("$source`r`n")
                if ([Convert]::ToBase64String($bytes) -cne [Convert]::ToBase64String($expected)) {
                    $differences.Add("${name}: $(if (@($except).Count -gt 0) { 'BOM 付きの UTF-8・末尾の CRLF の形でない' } else { getXlsxFirstDifference $answers[$name] $texts[$name] })")
                }
            }
            if (@($except).Count -eq 0) { return $differences.ToArray() }
            $hidden = hideXlsxExceptCells $texts $answers $except
            foreach ($cell in $hidden.Same) { $differences.Add("${cell}: except のセルが答えと同じ（manifest の表を直す）") }
            foreach ($name in @($answers.Keys)) {
                $difference = getXlsxFirstDifference $hidden.Answers[$name] $hidden.Texts[$name]
                if ($difference) { $differences.Add("${name}: $difference") }
            }
            return $differences.ToArray()
        }

        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:nativeCoreState = resolveNativeCore -dllPath (Join-Path "${scriptsDir}\native" "tebunko.core.dll") -disabled $false
        $script:nativeCoreDisabled = $false
        # 答えを作った PC の地域の設定（ja-JP の既定の形。システムの長い日付・時刻の形と地域の名前。製品は今のカルチャから決めて C# に渡し、
        # ja-JP の既定の形でなければ C# は読まない。getXlsxNativeCultureName）
        $script:savedCulture = [System.Threading.Thread]::CurrentThread.CurrentCulture
        [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::new("ja-JP", $false)
        $script:answersDir = "${testDataDir}\xlsx_answers"
        ${tmpDir} = Join-Path $TestDrive "native_tmp"
        Mock getApp { throw "Excel は使わない" }
    }
    AfterAll {
        [System.Threading.Thread]::CurrentThread.CurrentCulture = $script:savedCulture
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }
    BeforeEach {
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
        $script:officeUnavailable = $true
        $script:officeAssigned = $false
    }
    AfterEach { $script:officeUnavailable = $false }

    It "置き場の DLL を使う" {
        (getNativeCoreStatus).Reason | Should -Be "loaded"
    }

    It "合成の試験ブックの山（tebunko-perfdata の xlsx_answers）を取ってある（無い手元では corpus/ のブックを飛ばす）" {
        assertXlsxCorpus
    }

    It "試験ブック <path>: シートの TSV が Excel の答え（local\）と同じバイト列で、図形などは図形などの読み手と同じ" -TestCases $ingestReadCases {
        param ($book, $path, $root, $except)
        $source = Join-Path $TestDrive ([System.IO.Path]::GetFileName($path))
        Copy-Item -LiteralPath (Join-Path $root $path) -Destination $source -Force
        $timing = @{ CopyMs = 0.0 }

        $count = ingestWorkbook $source $timing
        $timing.NativeXlsx | Should -Be "C#"
        $written = @(Get-ChildItem -LiteralPath $tmpDir -File)
        $count | Should -Be $written.Count
        # 答えのファイルの名前はシート名を符号化したもの（decodeIndexPlace で戻す）。取り込みはシート名を toIndexFileName の名前で書く
        $answers = @{}
        foreach ($answer in @(Get-ChildItem -LiteralPath (Join-Path $root "local\$book") -Filter *.tsv)) {
            $answers[(decodeIndexPlace $answer.BaseName)] = [System.IO.File]::ReadAllText($answer.FullName, [System.Text.Encoding]::UTF8) -replace "`r`n$", ""
        }
        $sheetFiles = @($answers.Keys | ForEach-Object { toIndexFileName $_ })
        (@($sheetFiles | Where-Object { -not (Test-Path -LiteralPath (Join-Path $tmpDir $_)) }) -join "|") | Should -Be "" -Because "答えのあるシートは全部書く"
        (@(compareIngestSheets $answers $except) -join "`n") | Should -Be ""
        # 答えのシートのほかに書いたファイルは、図形・コメントなどの場所（セルの外なので答えの外）だけ。
        # 今の取り込み（extractWorkbook）と同じ読み手（readWorkbookObjects）の結果をそのまま書く
        $objectsDir = Join-Path $TestDrive "objects_$book"
        [System.IO.Directory]::CreateDirectory($objectsDir) | Out-Null
        $objectUnits = readXlsxObjectUnits $source
        $objectCount = $(if ($null -ne $objectUnits) { writeUnits $objectUnits $objectsDir } else { 0 })
        (@($written | Where-Object { $sheetFiles -notcontains $_.Name } | ForEach-Object { $_.Name } | Sort-Object) -join "|") | Should -Be (@(Get-ChildItem -LiteralPath $objectsDir -File | ForEach-Object { $_.Name } | Sort-Object) -join "|")
        if ($book -eq "objects") { $objectCount | Should -BeGreaterThan 0 }
        foreach ($file in @(Get-ChildItem -LiteralPath $objectsDir -File)) {
            [System.IO.File]::ReadAllText((Join-Path $tmpDir $file.Name)) | Should -BeExactly ([System.IO.File]::ReadAllText($file.FullName))
        }
        # 作業フォルダのコピーは残さない。元のファイルには触らない
        Test-Path -LiteralPath (Join-Path $tmpDir "source$([System.IO.Path]::GetExtension($path))") | Should -Be $false
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "Excel 以外の道具が作ったブック（<book>）は、決まりどおり保存された値で読む" -TestCases @(
        @{ book = "calc_none" }
        @{ book = "calc_fullload" }
    ) {
        param ($book)
        $source = Join-Path $TestDrive "$book.xlsx"
        Copy-Item -LiteralPath (Join-Path $answersDir "books\$book.xlsx") -Destination $source -Force
        ingestWorkbook $source | Should -Be 1
        [System.IO.File]::ReadAllText((Join-Path $tmpDir (toIndexFileName "計算"))) | Should -BeExactly "2`t5`t違う文字`r`n"
    }

    It "Excel に回すブック <path> は、何も書かずに「Office が要る」の例外にし、manifest の理由（<reason>）をログに書いて、理由の名前を数える" -TestCases $ingestRerouteCases {
        param ($book, $path, $root, $reason)
        $script:rerouteLogs = New-Object System.Collections.Generic.List[string]
        Mock writeIndexerLog { $script:rerouteLogs.Add($text) }
        $source = Join-Path $TestDrive ([System.IO.Path]::GetFileName($path))
        Copy-Item -LiteralPath (Join-Path $root $path) -Destination $source -Force
        $timing = @{ CopyMs = 0.0 }
        $caught = $null
        try { [void](ingestWorkbook $source $timing) } catch { $caught = $_.Exception.GetBaseException() }
        $caught -is [System.OperationCanceledException] | Should -Be $true
        $caught.Message | Should -Be ${officeRequiredMessage}
        # 理由の名前（":" より前）を数え、理由の全文をファイルごとに 1 行書く
        $timing.NativeXlsx | Should -Be (($reason -split ":")[0].Trim())
        $rerouteLogs.Count | Should -Be 1
        $logged = $(if ($rerouteLogs[0] -match '(?s)^    Excel で読みます（高速化モジュールで読めない作り: (.*)）$') { $Matches[1] } else { "" })
        testXlsxReason $logged $reason | Should -BeTrue -Because "ログ「$($rerouteLogs[0])」の理由が manifest の「$reason」に合う"
        @(Get-ChildItem -LiteralPath $tmpDir -Force).Count | Should -Be 0
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "PC の地域の設定が日本語（ja-JP）の既定の形でなければ（<name>）、C# は読まずに理由 locale で Excel の持ち主に回す" -TestCases @(
        @{ name = "en-US"; culture = "en-US"; custom = $false; reason = "locale: en-US" }
        @{ name = "ja"; culture = "ja"; custom = $false; reason = "locale: ja" }
        @{ name = "ja-JP で短い日付の形を変えた"; culture = "ja-JP"; custom = $true; reason = "locale: ja-JP:custom" }
    ) {
        param ($name, $culture, $custom, $reason)
        $source = Join-Path $TestDrive "cond_format.xlsx"
        Copy-Item -LiteralPath (Join-Path $answersDir "books\cond_format.xlsx") -Destination $source -Force
        $script:rerouteLogs = New-Object System.Collections.Generic.List[string]
        Mock writeIndexerLog { $script:rerouteLogs.Add($text) }
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        $set = [System.Globalization.CultureInfo]::new($culture, $false)
        if ($custom) {
            $set = $set.Clone()
            $set.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd"
        }
        $thread.CurrentCulture = $set
        try {
            $timing = @{ CopyMs = 0.0 }
            $caught = $null
            try { [void](ingestWorkbook $source $timing) } catch { $caught = $_.Exception.GetBaseException() }
        } finally {
            $thread.CurrentCulture = $saved
        }
        $caught.Message | Should -Be ${officeRequiredMessage}
        $timing.NativeXlsx | Should -Be "locale"
        $rerouteLogs -join "|" | Should -Be "    Excel で読みます（高速化モジュールで読めない作り: $reason）"
        @(Get-ChildItem -LiteralPath $tmpDir -Force).Count | Should -Be 0
    }

    It "ZIP でないブック（中身が旧形式・パスワード付き）も、C# は読まずに Excel の持ち主に回す" {
        $source = Join-Path $TestDrive "中身が旧形式.xlsx"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + [byte[]]::new(504))
        $timing = @{ CopyMs = 0.0 }
        $caught = $null
        try { [void](ingestWorkbook $source $timing) } catch { $caught = $_.Exception.GetBaseException() }
        $caught.Message | Should -Be ${officeRequiredMessage}
        $timing.NativeXlsx | Should -Be "not-zip"
    }

    It "C# の部品を使わない切り替えの間は、Office を持たないワーカーでは Excel の持ち主に回す" {
        $source = Join-Path $TestDrive "cond_format.xlsx"
        Copy-Item -LiteralPath (Join-Path $answersDir "books\cond_format.xlsx") -Destination $source -Force
        setNativeCoreEnabled $false
        try {
            $timing = @{ CopyMs = 0.0 }
            $caught = $null
            try { [void](ingestWorkbook $source $timing) } catch { $caught = $_.Exception.GetBaseException() }
            $caught.Message | Should -Be ${officeRequiredMessage}
            $timing.ContainsKey("NativeXlsx") | Should -Be $false
        } finally {
            setNativeCoreEnabled $true
        }
    }
}

Describe "extractDocument（読み取りのスレッド）" -Tag Io {
    # 読み取りのスレッドは Office を持たない。Office が要るファイルは「Office が要る」の例外にして、Office の持ち主のワーカーに回してもらう
    BeforeAll {
        ${tmpDir} = Join-Path $TestDrive "reader_tmp"
        [System.IO.Directory]::CreateDirectory(${tmpDir}) | Out-Null
        $legacy = Join-Path $TestDrive "中身が旧形式.docx"
        # 複合ドキュメント形式（旧形式）の先頭 8 バイト
        [System.IO.File]::WriteAllBytes($legacy, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + [byte[]]::new(504))
        $broken = Join-Path $TestDrive "壊れた.pptx"
        [System.IO.File]::WriteAllText($broken, "PowerPoint ではない内容")
    }

    BeforeEach { $script:officeUnavailable = $true }
    AfterEach { $script:officeUnavailable = $false }

    It "中身が旧形式なら、Office を使わずに「Office が要る」の例外にする" {
        Mock getApp { throw "Office は使わない" }
        $caught = $null
        try { [void](extractDocument $legacy) } catch { $caught = $_.Exception.GetBaseException() }
        $caught -is [System.OperationCanceledException] | Should -Be $true
        $caught.Message | Should -Be ${officeRequiredMessage}
        Should -Invoke getApp -Times 0 -Exactly -Scope It
        # 作業フォルダにコピーを残さない
        @([System.IO.Directory]::GetFiles(${tmpDir})).Count | Should -Be 0
    }

    It "PowerPoint のファイルとして壊れているものは、回さずに失敗にする" {
        Mock getApp { throw "Office は使わない" }
        { extractDocument $broken } | Should -Throw -ExpectedMessage "*ファイルが壊れているか、PowerPointのファイルではありません*"
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "パスワード付き（新形式）・IRMは、回さずにその場で失敗にする" {
        $password = Join-Path $TestDrive "reader-password.docx"
        newCompoundFile $password @(@(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo"))
        Mock getApp { throw "Office は使わない" }

        { extractDocument $password } | Should -Throw -ExpectedMessage "*読み取りパスワードが設定されているため*"
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "「形式の分からないバイナリ」は、予備が有効なら Office の持ち主のワーカーに回す" {
        $unknown = Join-Path $TestDrive "reader-unknown.docx"
        writeUnknownBinary $unknown
        Mock getApp { throw "Office は使わない" }

        $caught = $null
        try { [void](extractDocument $unknown) } catch { $caught = $_.Exception.GetBaseException() }
        $caught -is [System.OperationCanceledException] | Should -Be $true
        $caught.Message | Should -Be ${officeRequiredMessage}
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "「形式の分からないバイナリ」は、予備が無効なアプリなら回さずに失敗にする" {
        $unknown = Join-Path $TestDrive "reader-unknown2.docx"
        writeUnknownBinary $unknown
        Mock getApp { throw "Office は使わない" }
        ${officeFallbackEnabled}.Word = $false
        try {
            { extractDocument $unknown } | Should -Throw -ExpectedMessage "*暗号化されているか壊れているため更新できません*"
            Should -Invoke getApp -Times 0 -Exactly -Scope It
        } finally {
            ${officeFallbackEnabled}.Word = $true
        }
    }
}

Describe "extractDocument（暗号化されたファイル）" -Tag Io {
    BeforeAll {
        $tmpDir = Join-Path $TestDrive "protected_tmp"
        Mock releaseComObject {}
    }

    BeforeEach {
        $log.Clear()
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "<name>" -TestCases @(
        @{ name = "新形式の権限保護（IRM・秘密度ラベル）は、Wordを起動せずに失敗にする"
           extension = ".docx"; entries = @(([char]6 + "DataSpaces"), "DRMEncryptedDataSpace", "DRMEncryptedTransform")
           pattern = "*IRM・秘密度ラベルで暗号化されているため更新できません*" }
        @{ name = "旧形式の権限保護（IRM）は、PowerPointを起動せずに失敗にする"
           extension = ".ppt"; entries = @(([char]9 + "DRMContent"), ([char]9 + "DRMDataSpace"))
           pattern = "*IRM・秘密度ラベルで暗号化されているため更新できません*" }
        @{ name = "パスワード付き（新形式）は、Wordを起動せずに、今と同じ文言で失敗にする"
           extension = ".docx"; entries = @(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo")
           pattern = "*読み取りパスワードが設定されているため開けません（パスワード付きのファイルは更新できません）*" }
        @{ name = "パスワード付き（新形式）は、PowerPointでも起動せずに失敗にする"
           extension = ".pptx"; entries = @(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo")
           pattern = "*読み取りパスワードが設定されているため開けません（パスワード付きのファイルは更新できません）*" }
    ) {
        param ($name, $extension, $entries, $pattern)
        $source = Join-Path $TestDrive ("protected" + $extension)
        newCompoundFile $source @($entries)
        Mock getApp { throw "Officeを起動してはいけない" }

        { extractDocument $source } | Should -Throw -ExpectedMessage $pattern
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "「形式の分からないバイナリ」は、拡張子・形式を固定してWordに開かせる" {
        $source = Join-Path $TestDrive "unknown.docx"
        writeUnknownBinary $source
        $word = newWord "予備で読めた本文"
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        extractDocument $source | Should -Be 1
        (readTsv "page_001.tsv").Trim() | Should -Be "予備で読めた本文"
        # 拡張子は元のまま（source.doc に付け替えない）、Format は拡張子（.docx）に合わせて固定する（9 = wdOpenFormatXMLDocument）
        $log[0] | Should -Be "Open:source.docx:ReadOnly=True:Password=dummy:Visible=False:Format=9"
    }

    It "「形式の分からないバイナリ」は、PowerPointでは拡張子を付け替えずに開く" {
        $source = Join-Path $TestDrive "unknown.pptx"
        writeUnknownBinary $source
        $ppt = newPowerPoint "予備で読めたスライド"
        Mock getApp { $ppt } -ParameterFilter { $name -eq "PowerPoint" }

        extractDocument $source | Should -Be 1
        (readTsv "slide_001.tsv").Trim() | Should -Be "予備で読めたスライド"
        $log[0] | Should -BeLike "Open:source.pptx::dummy::*"
    }

    It "予備の読み取りに失敗したら、元の例外をログに書いて『暗号化されているか壊れている』に言い換える" {
        $source = Join-Path $TestDrive "unknown-fail.docx"
        writeUnknownBinary $source
        $word = newWord ""
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name Repaginate -Value { throw "開けませんでした。" } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }
        Mock writeIndexerLog {}

        { extractDocument $source } | Should -Throw -ExpectedMessage "*暗号化されているか壊れているため更新できません*"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "予備の読み取りに失敗しました" }
    }

    It "予備で開けても、変換結果がZIPでなければ『一時ファイルを暗号化した』に失敗にする" {
        $source = Join-Path $TestDrive "unknown-badoutput.docx"
        writeUnknownBinary $source
        $word = newWord "本文"
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name SaveAs2 -Value {
            [void]$log.Add("SaveAs2:$([System.IO.Path]::GetFileName($args[0])):$($args[1])")
            [System.IO.File]::WriteAllText($args[0], "ZIPではない中身")
        } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        { extractDocument $source } | Should -Throw -ExpectedMessage "*ファイルを暗号化する製品が一時ファイルを暗号化したため更新できません*"
    }

    It "旧形式の変換結果がZIPでなければ『一時ファイルを暗号化した』に失敗にする（ふつうのファイルでも確かめる）" {
        $source = Join-Path $TestDrive "legacy-badoutput.doc"
        [System.IO.File]::WriteAllBytes($source, [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00))
        $word = newWord "本文"
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name SaveAs2 -Value {
            [void]$log.Add("SaveAs2:$([System.IO.Path]::GetFileName($args[0])):$($args[1])")
            [System.IO.File]::WriteAllText($args[0], "ZIPではない中身")
        } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        { extractDocument $source } | Should -Throw -ExpectedMessage "*ファイルを暗号化する製品が一時ファイルを暗号化したため更新できません*"
    }

    It "<name>" -TestCases @(
        @{ name = "IRM（新形式）の判定をログに書く"; buildSource = { param($path) newCompoundFile $path @(@(([char]6 + "DataSpaces"), "DRMEncryptedDataSpace", "DRMEncryptedTransform")) }; pattern = "暗号化の判定: Rights" }
        @{ name = "パスワード付き（新形式）の判定をログに書く"; buildSource = { param($path) newCompoundFile $path @(@(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo")) }; pattern = "暗号化の判定: Password" }
        @{ name = "「形式の分からないバイナリ」の判定をログに書く"; buildSource = { param($path) writeUnknownBinary $path }; pattern = "暗号化の判定: Unknown" }
    ) {
        param ($name, $buildSource, $pattern)
        $source = Join-Path $TestDrive "logkind.docx"
        & $buildSource $source
        $word = newWord "本文"
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }
        Mock writeIndexerLog {}

        try { [void](extractDocument $source) } catch {}
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match $pattern }
    }

    It "予備の読み取り中に「Officeが要る」の例外が起きても、暗号化の失敗に言い換えずそのまま通す" {
        $source = Join-Path $TestDrive "unknown-passthrough-required.docx"
        writeUnknownBinary $source
        $word = newWord ""
        $requiredException = New-Object System.OperationCanceledException ${officeRequiredMessage}
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name Repaginate -Value { throw $requiredException } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }

        $caught = $null
        try { [void](extractDocument $source) } catch { $caught = $_.Exception.GetBaseException() }
        $caught -is [System.OperationCanceledException] | Should -Be $true
        $caught.Message | Should -Be ${officeRequiredMessage}
    }

    It "予備の読み取り中に「利用者のOfficeが使用中」の例外が起きても、そのまま通す" {
        $source = Join-Path $TestDrive "unknown-passthrough-inuse.docx"
        writeUnknownBinary $source
        Mock getApp { throw (New-Object System.InvalidOperationException "Word${officeAppInUseMessage}") } -ParameterFilter { $name -eq "Word" }

        $caught = $null
        try { [void](extractDocument $source) } catch { $caught = $_.Exception.GetBaseException() }
        $caught -is [System.InvalidOperationException] | Should -Be $true
        $caught.Message | Should -Be "Word${officeAppInUseMessage}"
    }

    It "予備の読み取り中に見張りが時間切れにしても、暗号化の失敗に言い換えずそのまま通す" {
        $source = Join-Path $TestDrive "unknown-passthrough-timeout.docx"
        writeUnknownBinary $source
        $word = newWord ""
        $word.Documents.Doc | Add-Member -MemberType ScriptMethod -Name Repaginate -Value { throw "強制終了されました。" } -Force
        Mock getApp { $word } -ParameterFilter { $name -eq "Word" }
        $script:officeWatchdog.State.TimedOut = $true
        try {
            { extractDocument $source } | Should -Throw -ExpectedMessage "*強制終了されました。*"
        } finally {
            $script:officeWatchdog.State.TimedOut = $false
        }
    }
}

Describe "extractWorkbook（暗号化されたファイル）" -Tag Io {
    BeforeAll {
        $tmpDir = Join-Path $TestDrive "protected_excel_tmp"
        Mock releaseComObject {}
    }

    BeforeEach {
        $log.Clear()
        if (Test-Path -LiteralPath $tmpDir) { Remove-Item -LiteralPath $tmpDir -Recurse -Force }
        [System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
    }

    It "IRM・秘密度ラベルの暗号化は、Excelを起動せずに失敗にする" {
        $source = Join-Path $TestDrive "irm.xlsx"
        newCompoundFile $source @(@(([char]6 + "DataSpaces"), "DRMEncryptedDataSpace", "DRMEncryptedTransform"))
        Mock getApp { throw "Excel を起動してはいけない" }

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*IRM・秘密度ラベルで暗号化されているため更新できません*"
        Should -Invoke getApp -Times 0 -Exactly -Scope It
    }

    It "パスワード付き（新形式・既定のパスワードを含む）は、今までどおりExcelに開かせる" {
        $source = Join-Path $TestDrive "password.xlsx"
        newCompoundFile $source @(@(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo"))
        $excel = newExcel @((newSheet "Sheet1" -1 "a`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        $log[0] | Should -BeLike "Open:*:ReadOnly=True:Password=dummy"
    }

    It "「形式の分からないバイナリ」は、予備が無効なら Excel を起動せずに失敗にする" {
        $source = Join-Path $TestDrive "unknown.xlsx"
        writeUnknownBinary $source
        Mock getApp { throw "Excel を起動してはいけない" }
        ${officeFallbackEnabled}.Excel = $false
        try {
            { extractWorkbook $source } | Should -Throw -ExpectedMessage "*暗号化されているか壊れているため更新できません*"
            Should -Invoke getApp -Times 0 -Exactly -Scope It
        } finally {
            ${officeFallbackEnabled}.Excel = $true
        }
    }

    It "「形式の分からないバイナリ」は、開けてもブックの形式（テキスト・HTML・CSV）でなければ失敗にする" {
        $source = Join-Path $TestDrive "unknown-badformat.xlsx"
        writeUnknownBinary $source
        $workbook = newFake @{ FileFormat = 44 } @{ Close = { [void]$log.Add("Close:$($args[0])") } }
        $workbooks = newFake @{ Book = $workbook } @{
            Open = { [void]$log.Add("Open"); return $this.Book }
        }
        $excel = newFake @{ Workbooks = $workbooks } @{}
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*暗号化されているか壊れているため更新できません*"
        $log -join "|" | Should -Be "Open|Close:False"
    }

    It "「形式の分からないバイナリ」でExcelのOpenが失敗したら、元の例外をログに書いて言い換える" {
        $source = Join-Path $TestDrive "unknown-openfail.xlsx"
        writeUnknownBinary $source
        $workbooks = newFake @{} @{ Open = { throw "予期しないエラーです。" } }
        $excel = newFake @{ Workbooks = $workbooks } @{}
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*暗号化されているか壊れているため更新できません*"
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match "予備の読み取りに失敗しました" }
    }

    It "パスワード付きのExcelのOpenが失敗しても、今までどおり元の例外をそのまま投げる（言い換えない）" {
        $source = Join-Path $TestDrive "password-openfail.xlsx"
        newCompoundFile $source @(@(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo"))
        $workbooks = newFake @{} @{ Open = { throw "パスワードが正しくありません。" } }
        $excel = newFake @{ Workbooks = $workbooks } @{}
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*パスワードが正しくありません。*"
    }

    It "<name>" -TestCases @(
        @{ name = "IRMの判定をログに書く"; buildSource = { param($path) newCompoundFile $path @(@(([char]6 + "DataSpaces"), "DRMEncryptedDataSpace", "DRMEncryptedTransform")) }; pattern = "暗号化の判定: Rights" }
        @{ name = "パスワード付き（新形式）の判定をログに書く"; buildSource = { param($path) newCompoundFile $path @(@(([char]6 + "DataSpaces"), "StrongEncryptionDataSpace", "EncryptionInfo")) }; pattern = "暗号化の判定: Password" }
        @{ name = "「形式の分からないバイナリ」の判定をログに書く"; buildSource = { param($path) writeUnknownBinary $path }; pattern = "暗号化の判定: Unknown" }
    ) {
        param ($name, $buildSource, $pattern)
        $source = Join-Path $TestDrive "logkind.xlsx"
        & $buildSource $source
        $excel = newExcel @((newSheet "Sheet1" -1 "a`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }
        Mock writeIndexerLog {}

        try { [void](extractWorkbook $source) } catch {}
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { "$text" -match $pattern }
    }

    It "「形式の分からないバイナリ」でも、ブックとして開ければ（FileFormatがふつうの値なら）取り込む" {
        $source = Join-Path $TestDrive "unknown-ok.xlsx"
        writeUnknownBinary $source
        $excel = newExcel @((newSheet "Sheet1" -1 "a`r`n"))
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
    }

    It "中身がHTMLの.xls（Textの種類）には、ブックの形式の確かめを当てない" {
        # HTMLとして読み込まれたブックはFileFormatがxlHtml(44)になるが、Textの種類なので確かめの対象にしない。
        # 確かめの対象にすると、この後の xlHtml のシートまで「暗号化されているか壊れている」で失敗するはず
        $source = Join-Path $TestDrive "html.xls"
        [System.IO.File]::WriteAllText($source, "<html><body>表</body></html>")
        $sheet = newSheet "Sheet1" -1 "見出し`r`n"
        $worksheets = New-Object FakeSheets
        $sheet.Index = 1
        $worksheets.Items.Add($sheet)
        $worksheets.Temp = newSheet "一時" -1 ""
        $worksheets.Log = $log
        $workbook = newFake @{ Worksheets = $worksheets; FileFormat = 44 } @{
            Close = { [void]$log.Add("Close:$($args[0])") }
        }
        $workbooks = newFake @{ Book = $workbook } @{ Open = { return $this.Book } }
        $excel = newFake @{ Workbooks = $workbooks } @{}
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        extractWorkbook $source | Should -Be 1
        readTsv "Sheet1.tsv" | Should -Be "見出し`r`n"
    }

    It "Excelが保存した一時ファイル（テキスト保存）まで暗号化されていたら『一時ファイルを暗号化した』に失敗にする" {
        $source = Join-Path $TestDrive "sheet-badoutput.xlsx"
        [System.IO.File]::WriteAllText($source, "元のファイル")
        $sheet = newSheet "Sheet1" -1 "a`r`n"
        $sheet | Add-Member -MemberType ScriptMethod -Name SaveAs -Value {
            [void]$log.Add("SaveAs:$($this.Name):$($args[1])")
            [System.IO.File]::WriteAllText($args[0], "ZIPでもUnicodeテキストでもない中身")
        } -Force
        $excel = newExcel @($sheet)
        Mock getApp { $excel } -ParameterFilter { $name -eq "Excel" }

        { extractWorkbook $source } | Should -Throw -ExpectedMessage "*ファイルを暗号化する製品が一時ファイルを暗号化したため更新できません*"
    }
}

Describe "writeUnits" -Tag Io {
    It "場所ごとにTSVを出力し、空の場所は出力しない" {
        $outDir = "$TestDrive\out[1]"
        [System.IO.Directory]::CreateDirectory($outDir) | Out-Null

        $units = New-Object System.Collections.Specialized.OrderedDictionary
        addUnitLines $units "ページ001" @("a`tb`t", "  ")
        addUnitLines $units "ページ002" @("", " ")
        addUnitLines $units "スライド001_ノート" @("メモ")

        # ファイル名はフォルダ名（インデクサが作業フォルダから移す先）になるため、TSVの名前は場所だけ
        writeUnits $units $outDir | Should -Be 2
        [System.IO.File]::ReadAllText("$outDir\page_001.tsv") | Should -Be "a`tb`r`n"
        Test-Path -LiteralPath "$outDir\page_002.tsv" | Should -Be $false
        # 固定名に当てはまる場所は英語の固定名にする（toIndexFileName）
        Test-Path -LiteralPath "$outDir\slide_001_notes.tsv" | Should -Be $true
    }

    It "testdata の docx・pptx すべてで、出力するファイル名がASCIIになる（再発防止。場所や種類を足して英語の名前を忘れると、ここで落ちる）" {
        $root = [System.IO.Path]::GetFullPath("$PSScriptRoot\..\..\testdata\office")
        $files = @(Get-ChildItem -Path $root -Recurse -File -Include "*.docx", "*.pptx")
        $files.Count | Should -BeGreaterThan 0

        $checked = 0
        foreach ($file in $files) {
            $units = $null
            try {
                $units = $(if ($file.Extension -ieq ".docx") { readDocxUnits $file.FullName } else { readPptxUnits $file.FullName })
            } catch {
                continue
            }
            if ($null -eq $units -or $units.Count -eq 0) {
                continue
            }

            $sweepDir = "$TestDrive\ascii_sweep\$([Guid]::NewGuid().ToString('N'))"
            [System.IO.Directory]::CreateDirectory($sweepDir) | Out-Null
            writeUnits $units $sweepDir | Out-Null
            foreach ($written in Get-ChildItem -Path $sweepDir -File) {
                $written.Name | Should -Match "^[\x20-\x7E]+$"
            }
            $checked++
        }

        $checked | Should -BeGreaterThan 0
    }
}
