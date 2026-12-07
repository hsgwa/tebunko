# C# の部品の Excel の図形・コメント・ヘッダー/フッターの読み手（scripts\native\XlsxObjects.cs。OfficeReader.Read の種類 "xlsx"）が、
# PowerShell の読み手（readXlsxObjectUnits）と同じユニット・同じ TSV を返すことを、同じ入力の表で確かめる
# （docs/design/structure/native.md「2 つの実装が同じ結果を出すことの確かめ方」）。
# C# の読み手の表は、置き場（scripts\native）に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ流れる。
# 読む所の切り替え（readWorkbookObjectUnits）の PowerShell の道と、入れ子・大きさの上限は DLL が無くても流れる。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
    $dataRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\..\testdata"))
    # tests\testdata の Excel の新形式のブックすべて（壊れたもの・パスワード付きも）。同じ作りのブックが 200 個並ぶフォルダは先頭の 3 個だけ
    $books = @(Get-ChildItem -LiteralPath $dataRoot -Recurse -File | Where-Object { $_.Extension -match '(?i)^\.xls[xm]$' } | Sort-Object FullName)
    $many = @($books | Where-Object { $_.DirectoryName -like "*ファイル数が多い" })
    $dataCases = @($books | Where-Object { $_.DirectoryName -notlike "*ファイル数が多い" }) + @($many | Select-Object -First 3) | ForEach-Object {
        @{ name = $_.FullName.Substring($dataRoot.Length + 1); path = $_.FullName }
    }
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"
    . "${scriptsDir}\shared\office\office_embedded.ps1"
    . "${scriptsDir}\shared\office\office_app.ps1"
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"

    $script:xNs = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $script:xdrNs = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
    $script:cNs = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $script:dgmNs = 'xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    $script:relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
    $script:officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    $script:threadedRel = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
    $script:threadedNs = 'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"'

    # ZIP の中のパス → 中身（文字列）から ZIP を作る。大文字と小文字だけ違う名前を並べるときは、区別する辞書を渡す
    function script:newZip([string]$path, $entries) {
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

    # 中央ディレクトリの「展開後の大きさ」を、名前の部品だけ size に書き換える（申告を偽った部品）
    function script:setDeclaredSize([string]$path, [string]$name, [uint32]$size) {
        $raw = [System.IO.File]::ReadAllBytes($path)
        $nameBytes = [System.Text.Encoding]::UTF8.GetBytes($name)
        for ($i = 0; $i -le $raw.Length - 46; $i++) {
            if ($raw[$i] -eq 0x50 -and $raw[$i + 1] -eq 0x4B -and $raw[$i + 2] -eq 0x01 -and $raw[$i + 3] -eq 0x02 -and [BitConverter]::ToUInt16($raw, $i + 28) -eq $nameBytes.Length) {
                $same = $true
                for ($j = 0; $j -lt $nameBytes.Length; $j++) { if ($raw[$i + 46 + $j] -ne $nameBytes[$j]) { $same = $false; break } }
                if ($same) { [Array]::Copy([BitConverter]::GetBytes($size), 0, $raw, $i + 24, 4) }
            }
        }
        [System.IO.File]::WriteAllBytes($path, $raw)
    }

    function script:xAnchor([int]$col, [int]$row, [string]$shapes) {
        return "<xdr:twoCellAnchor><xdr:from><xdr:col>$col</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>" +
            "<xdr:to><xdr:col>$($col + 2)</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$($row + 2)</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>${shapes}<xdr:clientData/></xdr:twoCellAnchor>"
    }
    function script:xSp([string[]]$paragraphs) {
        $body = ($paragraphs | ForEach-Object { "<a:p><a:r><a:t>$_</a:t></a:r></a:p>" }) -join ""
        return "<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=`"2`" name=`"s`"/><xdr:cNvSpPr txBox=`"1`"/></xdr:nvSpPr><xdr:spPr/><xdr:txBody><a:bodyPr/>${body}</xdr:txBody></xdr:sp>"
    }
    function script:chartFrame([string]$relId) {
        return "<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=`"3`" name=`"c`"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData><c:chart $cNs r:id=`"$relId`"/></a:graphicData></a:graphic></xdr:graphicFrame>"
    }
    function script:smartArtFrame([string]$relId) {
        return "<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id=`"4`" name=`"d`"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData><dgm:relIds $dgmNs r:dm=`"$relId`" r:lo=`"x`" r:qs=`"x`" r:cs=`"x`"/></a:graphicData></a:graphic></xdr:graphicFrame>"
    }
    function script:drawing([string]$anchors) { return "<xdr:wsDr $xdrNs>$anchors</xdr:wsDr>" }
    function script:rels([object[]]$items) {
        # items: @(Id, 種類（officeRel の後ろ、または http から始まる全体）, Target) の並び
        $body = ($items | ForEach-Object {
                $type = $(if ($_[1] -like "http*") { $_[1] } else { "$officeRel/$($_[1])" })
                "<Relationship Id=`"$($_[0])`" Type=`"$type`" Target=`"$($_[2])`"/>"
            }) -join ""
        return "<Relationships $relNs>$body</Relationships>"
    }
    # ヘッダー・フッターの要素（名前 → 書式コード付きの文字の辞書。& はエスケープする）
    function script:hf($texts, [string]$attributes = "") {
        $children = ($texts.Keys | ForEach-Object { "<$_>$([System.Security.SecurityElement]::Escape($texts[$_]))</$_>" }) -join ""
        return "<headerFooter${attributes}>${children}</headerFooter>"
    }
    function script:sheetXml([string]$inner = "") { return "<worksheet $xNs><sheetData/>$inner</worksheet>" }
    $script:chartXml = "<c:chartSpace $cNs><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>月別売上</a:t></a:r></a:p></c:rich></c:tx></c:title>" +
        "<c:plotArea><c:barChart><c:ser><c:tx><c:strRef><c:strCache><c:pt idx=`"0`"><c:v>東京支店</c:v></c:pt></c:strCache></c:strRef></c:tx>" +
        "<c:cat><c:strRef><c:strCache><c:pt idx=`"0`"><c:v>4月</c:v></c:pt></c:strCache></c:strRef></c:cat></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"
    $script:diagramXml = "<dgm:dataModel $dgmNs xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`"><dgm:ptLst>" +
        "<dgm:pt modelId=`"2`"><dgm:t><a:bodyPr/><a:p><a:r><a:t>企画</a:t></a:r></a:p></dgm:t></dgm:pt>" +
        "<dgm:pt modelId=`"3`"><dgm:t><a:bodyPr/><a:p><a:r><a:t>設計</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>"

    # ブックの部品。sheets: @{ Name; Target（xl/ からのパス）; Kind（既定 worksheet）; State } の並び。parts: ほかの部品（パス → 中身）
    function script:bookEntries([object[]]$sheets, $parts) {
        $entries = New-Object "System.Collections.Generic.Dictionary[string,string]" ([StringComparer]::Ordinal)
        $list = ""
        $relItems = New-Object System.Collections.Generic.List[object]
        for ($i = 0; $i -lt $sheets.Count; $i++) {
            $sheet = $sheets[$i]
            $state = $(if ($sheet.State) { " state=`"$($sheet.State)`"" } else { "" })
            $list += "<sheet name=`"$($sheet.Name)`" sheetId=`"$($i + 1)`"$state r:id=`"rId$($i + 1)`"/>"
            $relItems.Add(@("rId$($i + 1)", $(if ($sheet.Kind) { $sheet.Kind } else { "worksheet" }), $sheet.Target))
        }
        $entries["xl/workbook.xml"] = "<workbook $xNs><sheets>$list</sheets></workbook>"
        $entries["xl/_rels/workbook.xml.rels"] = rels $relItems.ToArray()
        foreach ($name in $parts.Keys) { $entries[$name] = $parts[$name] }
        return $entries
    }

    function script:newBook([object[]]$sheets, $parts) {
        $path = Join-Path $TestDrive ("ブック_" + [Guid]::NewGuid().ToString("N") + ".xlsx")
        newZip $path (bookEntries $sheets $parts)
        return $path
    }

    # 置き場の DLL を、このランスペースで使う（DLL が無ければ $null）
    function script:useProductCore {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        return (getNativeCore)
    }

    # C# の読み手の答え（Done・Reason・Places・Lines）をそのまま返す。上限は office_reader.ps1 の今の値
    function script:invokeNativeRead([string]$path) {
        $core = getNativeCore
        $request = New-Object ($core.OfficeReader.Assembly.GetType("Tebunko.Native.OfficeReadRequest"))
        $request.Contract = $core.Contract
        $request.Path = toLongPath $path
        $request.Kind = "xlsx"
        $request.PartMaxBytes = $script:zipPartMaxBytes
        $request.TotalMaxBytes = $script:zipTotalMaxBytes
        $request.XmlMaxDepth = $script:xmlMaxDepth
        $request.SheetStreamMaxBytes = $script:zipSheetStreamMaxBytes
        $reader = $core.OfficeReader
        return $reader::Read($request)
    }

    # 読み手の答え（ユニット・読めなかった部品・大きさの上限の詳細、例外なら文言）を 1 つの文字列にする（比べた結果の差が読めるように）
    function script:describeRead([scriptblock]$read) {
        $failures = New-Object System.Collections.Generic.List[string]
        $sizeFailures = New-Object System.Collections.Generic.List[object]
        try {
            $units = & $read $failures $sizeFailures
        } catch {
            return "例外: $($_.Exception.GetType().Name): $($_.Exception.Message)"
        }
        $parts = foreach ($name in $units.Keys) { "[$name]`n" + (@($units[$name]) -join "`n") }
        $sizes = foreach ($e in $sizeFailures) { "$($e.PartName)/$($e.LimitKind)/$($e.MeasuredBytes)" }
        return (@($parts) -join "`n") + "`n失敗: " + (@($failures) -join "|") + "`n大きさ: " + (@($sizes) -join "|")
    }

    function script:readWithPowerShell([string]$path) {
        return (describeRead { param ($f, $s) readXlsxObjectUnits $path $f $s })
    }

    function script:readThroughSwitch([string]$path) {
        return (describeRead { param ($f, $s) readWorkbookObjectUnits $path $f $s })
    }

    # writeUnits で書いた TSV（名前と中身のバイト列）を 1 つの文字列にする
    function script:writeTsv($units) {
        $dir = Join-Path $TestDrive ([Guid]::NewGuid().ToString("N"))
        [void][System.IO.Directory]::CreateDirectory($dir)
        [void](writeUnits $units $dir)
        $files = foreach ($file in (Get-ChildItem -LiteralPath $dir -File | Sort-Object Name)) {
            "$($file.Name)=" + [BitConverter]::ToString([System.IO.File]::ReadAllBytes($file.FullName))
        }
        return ($files -join "`n")
    }

    function script:toUnits($native) {
        $units = New-Object System.Collections.Specialized.OrderedDictionary
        for ($i = 0; $i -lt $native.Places.Length; $i++) { $units[$native.Places[$i]] = $native.Lines[$i] }
        return $units
    }

    # C# の読み手が読み、PowerShell の読み手と同じユニット（読めなかった部品は無い）と同じ TSV を返すこと
    function script:assertSame([string]$path) {
        $native = invokeNativeRead $path
        $native.Done | Should -BeTrue -Because "C# の読み手が読むこと（理由: $($native.Reason)）"
        $units = toUnits $native
        $actual = describeRead { param ($f, $s) $units }
        $actual | Should -BeExactly (readWithPowerShell $path)
        (writeTsv $units) | Should -BeExactly (writeTsv (readXlsxObjectUnits $path))
    }

    # C# の読み手が読まずに返し、切り替えを通した結果（ユニット・読めなかった部品・例外）が PowerShell の読み手と同じこと
    function script:assertFallback([string]$path, [string]$reason) {
        $native = invokeNativeRead $path
        $native.Done | Should -BeFalse
        if ($reason) { $native.Reason | Should -BeLike $reason }
        (readThroughSwitch $path) | Should -BeExactly (readWithPowerShell $path)
    }
}

Describe "Excel の図形などの読み手の切り替え（DLL が無くても流れる）" -Tag Io {
    BeforeEach {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:nativeCoreState = @{ Core = $null; Reason = "no-dll"; Detail = "" }
        $script:nativeCoreDisabled = $false
    }
    AfterEach {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "C# の部品を使わないときは、PowerShell の読み手で読み、読めなかった部品を同じに記録する" {
        $path = newBook @(@{ Name = "売上"; Target = "worksheets/sheet1.xml" }) @{
            "xl/worksheets/sheet1.xml"            = sheetXml (hf ([ordered]@{ oddHeader = "&C見出し" }))
            "xl/worksheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing1.xml"))
            "xl/drawings/drawing1.xml"            = drawing ((xAnchor 1 2 (xSp @("図形"))) + (xAnchor 0 0 (chartFrame "rId1")))
            "xl/drawings/_rels/drawing1.xml.rels" = rels @(, @("rId1", "chart", "../charts/chart1.xml"))
            "xl/charts/chart1.xml"                = "<c:chartSpace $cNs><c:chart>"
        }
        (readThroughSwitch $path) | Should -BeExactly "[売上[図形]]`nB3`t図形`n[売上[ヘッダー・フッター]]`n見出し`n失敗: xl/charts/chart1.xml`n大きさ: "
    }
}

Describe "C# の読み手と PowerShell の読み手が同じ結果を出す（DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:core = useProductCore
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "置き場の DLL を使う" {
        (getNativeCoreStatus).Reason | Should -Be "loaded"
    }

    It "試験のブック <name>: 読んだときは同じユニットと同じ TSV、読まなかったときは PowerShell の読み手も読めない部品がある入力" -TestCases $dataCases {
        param ($name, $path)
        $native = invokeNativeRead $path
        $expected = readWithPowerShell $path
        if ($native.Done) {
            $units = toUnits $native
            (describeRead { param ($f, $s) $units }) | Should -BeExactly $expected
            (writeTsv $units) | Should -BeExactly (writeTsv (readXlsxObjectUnits $path))
        } else {
            $expected | Should -Match '^例外: |失敗: .|大きさ: .' -Because "C# の読み手が読まなかった（$($native.Reason)）のは、PowerShell の読み手も読めない部品がある入力だけ"
            (readThroughSwitch $path) | Should -BeExactly $expected
        }
    }

    It "office\Excel の ZIP の試験のブックは、全部 C# の読み手が読む（読み直しにならない）" {
        $files = @(Get-ChildItem -LiteralPath (Join-Path $testDataDir "office\Excel") -Recurse -File | Where-Object { $_.Extension -match '(?i)^\.xls[xm]$' -and (isZipFile $_.FullName) })
        $done = @($files | Where-Object { (invokeNativeRead $_.FullName).Done }).Count
        $done | Should -Be $files.Count
    }

    It "DLL があれば、readWorkbookObjectUnits は PowerShell の読み手を呼ばずに C# の読み手で読む" {
        $path = @(Get-ChildItem -LiteralPath (Join-Path $testDataDir "office\Excel") -File -Filter "グラフとSmartArt.xlsx")[0].FullName
        $expected = readWithPowerShell $path
        Mock readXlsxObjectUnits { throw "PowerShell の読み手を呼んではいけない" }
        (readThroughSwitch $path) | Should -BeExactly $expected
    }

    It "図形（グループ・代替表示・グラフ・SmartArt・グラフシート・並べ方）・コメント・非表示のシートも同じ" {
        $group = xAnchor 0 9 ("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=`"9`" name=`"g`"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>" + (xSp @("グループ1")) + (chartFrame "rId20") + (xSp @("グループ2")) + "</xdr:grpSp>")
        $alternate = "<mc:AlternateContent><mc:Choice Requires=`"a14`">$(xAnchor 0 20 (xSp @('代替表示あり')))</mc:Choice><mc:Fallback>$(xAnchor 0 20 (xSp @('代替表示あり')))</mc:Fallback></mc:AlternateContent>"
        $oneCell = "<xdr:oneCellAnchor><xdr:from><xdr:col>16383</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1048575</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx=`"1`" cy=`"1`"/>$(xSp @('右下の端'))<xdr:clientData/></xdr:oneCellAnchor>"
        $noRow = "<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col></xdr:from>$(xSp @('行の無い位置'))<xdr:clientData/></xdr:twoCellAnchor>"
        $nested = xAnchor 6 6 ((xSp @("外")) + (xAnchor 7 7 (xSp @("中の位置"))))
        $absolute = "<xdr:absoluteAnchor><xdr:pos x=`"0`" y=`"0`"/><xdr:ext cx=`"1`" cy=`"1`"/>$(chartFrame 'rId1')<xdr:clientData/></xdr:absoluteAnchor>"
        $path = newBook @(
            @{ Name = "売上"; Target = "worksheets/sheet1.xml" }
            @{ Name = "隠し"; Target = "worksheets/sheet2.xml"; State = "hidden" }
            @{ Name = "グラフ"; Target = "chartsheets/sheet1.xml"; Kind = "chartsheet" }
            @{ Name = "隠しグラフ"; Target = "chartsheets/sheet1.xml"; Kind = "chartsheet"; State = "veryHidden" }
            @{ Name = "空"; Target = "worksheets/sheet3.xml" }
            @{ Name = "ダイアログ"; Target = "dialogsheets/sheet1.xml"; Kind = "dialogsheet" }
            @{ Name = "部品なし"; Target = "worksheets/none.xml" }
            @{ Name = "売上"; Target = "worksheets/sheet1.xml" }
        ) @{
            "xl/worksheets/sheet1.xml"            = sheetXml
            "xl/worksheets/_rels/sheet1.xml.rels" = rels @(@("rId1", "drawing", "../drawings/drawing1.xml"), @("rId2", "comments", "../comments1.xml"), @("rId3", $threadedRel, "../threadedComments/t1.xml"), @("rId4", "image", "../media/bg.png"))
            "xl/drawings/drawing1.xml"            = drawing ((xAnchor 1 4 (xSp @("下の図形"))) + (xAnchor 5 1 (xSp @("1段落目", "2段落目"))) + (xAnchor 2 1 (xSp @("引用&quot;あり", "タブ`tあり"))) +
                $group + $alternate + (xAnchor 0 12 ((xSp @("参照の無いグラフ")) + (chartFrame "rIdMissing"))) + (xAnchor 0 15 (smartArtFrame "rId21")) + (xAnchor 1 1 (xSp @("同じセル1"))) + (xAnchor 1 1 (xSp @("同じセル2"))) + $oneCell + $noRow + $nested + (xAnchor 0 30 (xSp @(" ", ""))))
            "xl/drawings/_rels/drawing1.xml.rels" = rels @(@("rId20", "chart", "../charts/chart1.xml"), @("rId21", "diagramData", "../diagrams/data1.xml"))
            "xl/charts/chart1.xml"                = $chartXml
            "xl/diagrams/data1.xml"               = $diagramXml
            "xl/comments1.xml"                    = "<comments $xNs><authors><author>test</author></authors><commentList>" +
                "<comment ref=`"B3`" authorId=`"0`"><text><r><t>test:</t></r><r><t xml:space=`"preserve`">`n価格は税抜</t></r><rPh sb=`"0`" eb=`"1`"><t>ふりがな</t></rPh></text></comment>" +
                "<comment ref=`"A2`" authorId=`"0`"><text><t>メモ</t></text></comment>" +
                "<comment ref=`"c1`" authorId=`"0`"><text><t>[スレッド化されたコメント] 古い版向けの案内文</t></text></comment>" +
                "<comment ref=`"`$AB`$10`" authorId=`"0`"><text><t>`"引用`"とタブ`tあり</t></text></comment>" +
                "<comment ref=`"D4`" authorId=`"0`"><text><t xml:space=`"preserve`">   </t></text></comment>" +
                "<comment ref=`"E5`" authorId=`"0`"><text><t>&#173;</t></text></comment>" +
                "<comment ref=`"`" authorId=`"0`"><text><t>番地なし</t></text></comment>" +
                "<comment ref=`"名前`" authorId=`"0`"><text><t>番地でない</t></text></comment>" +
                "<comment ref=`"A2`" authorId=`"0`"><text><t>同じセルの 2 つ目</t></text></comment>" +
                "</commentList></comments>"
            "xl/threadedComments/t1.xml"          = "<ThreadedComments $threadedNs><threadedComment ref=`"C1`" id=`"{1}`"><text>確認してください</text></threadedComment>" +
                "<threadedComment ref=`"C1`" id=`"{2}`" parentId=`"{1}`"><text>確認`r`nしました</text></threadedComment><threadedComment ref=`"F6`" id=`"{3}`"><text> </text></threadedComment></ThreadedComments>"
            "xl/worksheets/sheet2.xml"            = sheetXml
            "xl/worksheets/_rels/sheet2.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing2.xml"))
            "xl/drawings/drawing2.xml"            = drawing (xAnchor 0 0 (xSp @("非表示シートの図形")))
            "xl/chartsheets/sheet1.xml"           = "<chartsheet $xNs/>"
            "xl/chartsheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing3.xml"))
            "xl/drawings/drawing3.xml"            = drawing $absolute
            "xl/drawings/_rels/drawing3.xml.rels" = rels @(, @("rId1", "chart", "../charts/chart1.xml"))
            "xl/worksheets/sheet3.xml"            = sheetXml
            "xl/media/bg.png"                     = "x"
        }
        assertSame $path
        @((invokeNativeRead $path).Places) -join "|" | Should -Be "売上[図形]|売上[コメント]|グラフ[図形]"
    }

    It "ヘッダー・フッター（先頭・奇数・偶数の順、同じ部品を指すシート、接頭辞付き、大文字と小文字だけ違う部品、グラフシート）も同じ" {
        $manyRows = (1..300 | ForEach-Object { "<row r=`"$_`"><c r=`"A$_`" t=`"inlineStr`"><is><t>行$_</t></is></c></row>" }) -join ""
        $parts = New-Object "System.Collections.Generic.Dictionary[string,string]" ([StringComparer]::Ordinal)
        $parts["xl/worksheets/sheet1.xml"] = "<worksheet $xNs><sheetData>$manyRows</sheetData>" +
            (hf ([ordered]@{ oddHeader = '&L社外秘&C&"ＭＳ ゴシック,太字"&12見出し&R会議'; oddFooter = '&C&P / &N ページ'; evenHeader = '&C偶数ヘッダー'; evenFooter = '&C偶数の注記'; firstHeader = '&C表紙の見出し'; firstFooter = '&C社外秘' }) ' differentOddEven="1" differentFirst="TRUE"') + "</worksheet>"
        $parts["xl/worksheets/sheet2.xml"] = sheetXml (hf ([ordered]@{ oddHeader = '&C通常のみ'; firstHeader = '&C読まない先頭'; evenFooter = '&C読まない偶数'; ODDFOOTER = '&C大文字の名前' }))
        $parts["xl/worksheets/Sheet2.xml"] = sheetXml (hf ([ordered]@{ oddHeader = '&C大文字の部品' }))
        $parts["xl/worksheets/sheet3.xml"] = '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData/><x:headerFooter><x:oddHeader>&amp;C接頭辞付き</x:oddHeader><y:oddFooter xmlns:y="urn:other">&amp;C別の名前空間</y:oddFooter></x:headerFooter></x:worksheet>'
        $parts["xl/worksheets/sheet4.xml"] = sheetXml "<headerFooter/>"
        $parts["xl/worksheets/sheet5.xml"] = sheetXml (hf ([ordered]@{ oddHeader = '&C"至急" と "確認"'; oddFooter = "&C1行目`n2行目`r`n3行目&R  会社`t名  " }))
        $parts["xl/chartsheets/sheet1.xml"] = "<chartsheet $xNs><sheetViews/>$(hf ([ordered]@{ oddHeader = '&Cグラフの見出し'; oddFooter = '&R&Pページ' }))</chartsheet>"
        $path = newBook @(
            @{ Name = "売上"; Target = "worksheets/sheet1.xml" }
            @{ Name = "通常"; Target = "worksheets/sheet2.xml" }
            @{ Name = "大文字"; Target = "worksheets/Sheet2.xml" }
            @{ Name = "通常の写し"; Target = "worksheets/sheet2.xml" }
            @{ Name = "接頭辞"; Target = "worksheets/sheet3.xml" }
            @{ Name = "空"; Target = "worksheets/sheet4.xml" }
            @{ Name = "引用"; Target = "worksheets/sheet5.xml" }
            @{ Name = "グラフ"; Target = "chartsheets/sheet1.xml"; Kind = "chartsheet" }
        ) $parts
        assertSame $path
        @((invokeNativeRead $path).Lines[0]) -join "|" | Should -Be "表紙の見出し|社外秘|見出し|会議|偶数ヘッダー|/  ページ|偶数の注記"
    }

    It "ヘッダー・フッターの書式コード <code> も同じ" -TestCases @(
        @{ code = '&L左&C中&R右' }
        @{ code = '中央だけ&&&&' }
        @{ code = '&C&P+1 &P-2ページ&P+&P' }
        @{ code = '&L&D &T&C&Z&F&R&A&G&N' }
        @{ code = '&C&KFF0000赤&K04+000青&K12+3x&KGGGGGG' }
        @{ code = '&C&B&I&U&E&S&X&Y&O&H太字&l&c&r小文字' }
        @{ code = '&C&Q残る&' }
        @{ code = '&C&"壊れ' }
        @{ code = '&C&"ＭＳ ゴシック"&1234桁&9' }
        @{ code = '&C&１全角の数字&٣アラビアの数字&＆全角の＆' }
        @{ code = "&C&`"x`"&`"a$([char]0x301)`"結合文字" }
        @{ code = "&C&`"$([char]0xAD)`"ソフトハイフン&$([char]0xAD)" }
        @{ code = "&C$([char]0xAD)" }
        @{ code = '&L&C&R右だけ' }
    ) {
        param ($code)
        $path = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{ "xl/worksheets/sheet1.xml" = sheetXml (hf ([ordered]@{ oddHeader = $code })) }
        assertSame $path
    }

    It "読めない部品があるとき <label> は読まずに返し、通しの結果（ユニット・読めなかった部品・例外）は PowerShell の読み手と同じ" -TestCases @(
        @{ label = "壊れた図形の部品"; reason = "XmlException*"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL drawing ../drawings/drawing1.xml'; "xl/drawings/drawing1.xml" = "<xdr:wsDr" } }
        @{ label = "壊れたグラフ"; reason = "XmlException*"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL drawing ../drawings/drawing1.xml'; "xl/drawings/drawing1.xml" = 'DRAWING'; "xl/drawings/_rels/drawing1.xml.rels" = 'REL chart ../charts/chart1.xml'; "xl/charts/chart1.xml" = "<c:chartSpace><c:chart>" } }
        @{ label = "壊れた図形のリレーションシップ"; reason = "XmlException*"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL drawing ../drawings/drawing1.xml'; "xl/drawings/drawing1.xml" = 'DRAWING'; "xl/drawings/_rels/drawing1.xml.rels" = "<Relationships><Relationship" } }
        @{ label = "壊れたシートのリレーションシップ"; reason = "XmlException*"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = "<Relationships" } }
        @{ label = "壊れたシート（ヘッダー・フッター）"; reason = "XmlException*"; parts = @{ "xl/worksheets/sheet1.xml" = "<worksheet NS><sheetData/><headerFooter><oddHeader>&amp;C途中まで" } }
        @{ label = "DTD のあるシート"; reason = "XmlException*"; parts = @{ "xl/worksheets/sheet1.xml" = "<!DOCTYPE worksheet [<!ENTITY x `"x`">]><worksheet NS><sheetData/><headerFooter><oddHeader>&amp;C&x;</oddHeader></headerFooter></worksheet>" } }
        @{ label = "中に要素のあるヘッダー"; reason = "XmlException*"; parts = @{ "xl/worksheets/sheet1.xml" = "<worksheet NS><headerFooter><oddHeader>&amp;C<b>太</b></oddHeader></headerFooter></worksheet>" } }
        @{ label = "壊れたブック"; reason = "XmlException*"; parts = @{ "xl/workbook.xml" = "<workbook" } }
        @{ label = "壊れたコメント"; reason = "XmlException*"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL comments ../comments1.xml'; "xl/comments1.xml" = "<comments" } }
        @{ label = "1 つのシートに図形の部品が 2 つ"; reason = "relation order: /drawing"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL2 drawing ../drawings/drawing1.xml ../drawings/drawing1.xml'; "xl/drawings/drawing1.xml" = 'DRAWING' } }
        @{ label = "1 つのシートにコメントの部品が 2 つ"; reason = "relation order: /comments"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL2 comments ../c1.xml ../c2.xml' } }
        @{ label = "位置が同じコメント（A1 と `$A`$1）"; reason = "comment order"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL comments ../comments1.xml'; "xl/comments1.xml" = "<comments NS><commentList><comment ref=`"A1`"><text><t>一</t></text></comment><comment ref=`"`$A`$1`"><text><t>二</t></text></comment></commentList></comments>" } }
        @{ label = "番地でないコメントが 2 つ"; reason = "comment order"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL comments ../comments1.xml'; "xl/comments1.xml" = "<comments NS><commentList><comment ref=`"甲`"><text><t>一</t></text></comment><comment ref=`"乙`"><text><t>二</t></text></comment></commentList></comments>" } }
        @{ label = "全角の数字の番地"; reason = "number"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL comments ../comments1.xml'; "xl/comments1.xml" = "<comments NS><commentList><comment ref=`"A１`"><text><t>一</t></text></comment></commentList></comments>" } }
        @{ label = "数字だけでない図形の位置"; reason = "number"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = 'REL drawing ../drawings/drawing1.xml'; "xl/drawings/drawing1.xml" = "<xdr:wsDr XDR><xdr:twoCellAnchor><xdr:from><xdr:col>1.5</xdr:col><xdr:row>2</xdr:row></xdr:from><xdr:sp><xdr:txBody><a:p><a:r><a:t>小数</a:t></a:r></a:p></xdr:txBody></xdr:sp></xdr:twoCellAnchor></xdr:wsDr>" } }
        @{ label = "ASCII でないリレーションシップの種類"; reason = "relation type"; parts = @{ "xl/worksheets/_rels/sheet1.xml.rels" = "<Relationships RELNS><Relationship Id=`"rId1`" Type=`"http://example.com/ｄrawing`" Target=`"../x.xml`"/></Relationships>" } }
    ) {
        param ($label, $reason, $parts)
        $filled = @{ "xl/worksheets/sheet1.xml" = (sheetXml (hf ([ordered]@{ oddHeader = '&Cほかの所' }))) }
        foreach ($name in $parts.Keys) {
            $text = $parts[$name]
            if ($text -like "REL *") {
                $words = $text.Split(" ")
                $text = rels @(, @("rId1", $words[1], $words[2]))
            }
            if ($text -like "REL2 *") {
                # 同じ種類のリレーションシップを 2 つ（テストの表は発見のときに作るので、rels はここで呼ぶ）
                $words = $text.Split(" ")
                $text = rels @(@("rId1", $words[1], $words[2]), @("rId2", $words[1], $words[3]))
            }
            if ($text -eq "DRAWING") {
                $text = drawing ((xAnchor 0 0 (xSp @("図形"))) + (xAnchor 1 1 (chartFrame "rId1")))
            }
            $filled[$name] = $text.Replace(" NS>", " ${xNs}>").Replace(" XDR>", " ${xdrNs}>").Replace(" RELNS>", " ${relNs}>").Replace("<c:chartSpace>", "<c:chartSpace ${cNs}>").Replace("<Relationships>", "<Relationships ${relNs}>")
        }
        $path = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }, @{ Name = "T"; Target = "worksheets/sheet2.xml" }) $filled
        assertFallback $path $reason
    }

    Context "大きさ・入れ子の上限" {
        BeforeEach {
            $script:savedLimits = @($script:zipPartMaxBytes, $script:zipTotalMaxBytes, $script:zipSheetStreamMaxBytes, $script:xmlMaxDepth)
        }
        AfterEach {
            $script:zipPartMaxBytes, $script:zipTotalMaxBytes, $script:zipSheetStreamMaxBytes, $script:xmlMaxDepth = $script:savedLimits
        }

        It "部品・合計の上限を超えたら読まずに返し、PowerShell の読み手と同じ例外・記録にする（<label>）" -TestCases @(
            @{ label = "図形の部品が部品の上限を超える"; part = 2000; total = 300MB; reason = "size: part" }
            @{ label = "グラフだけが部品の上限を超える"; part = 1500; total = 300MB; reason = "size: part" }
            @{ label = "合計の上限を超える"; part = 100MB; total = 2500; reason = "size: total" }
        ) {
            param ($label, $part, $total, $reason)
            # 図形の部品は約 1.1KB（図形の場合だけ約 3.2KB）、グラフは約 1.9KB
            $path = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{
                "xl/worksheets/sheet1.xml"            = sheetXml
                "xl/worksheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing1.xml"))
                "xl/drawings/drawing1.xml"            = drawing ((xAnchor 0 0 (xSp @("小さい図形"))) + (xAnchor 1 1 (chartFrame "rId1")) + $(if ($label -like "図形*") { xAnchor 2 2 (xSp @("い" * 700)) } else { "" }))
                "xl/drawings/_rels/drawing1.xml.rels" = rels @(, @("rId1", "chart", "../charts/chart1.xml"))
                "xl/charts/chart1.xml"                = "<c:chartSpace $cNs><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>$('あ' * 500)</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>"
            }
            $script:zipPartMaxBytes = $part
            $script:zipTotalMaxBytes = $total
            assertFallback $path $reason
        }

        It "シートの流れ読みが上限を超えたら読まずに返す（申告で超える・申告を偽って読んだ量で超える・合計で超える）" -TestCases @(
            @{ label = "申告で超える"; fake = $false; sheets = 1 }
            @{ label = "申告を偽る"; fake = $true; sheets = 1 }
            @{ label = "合計で超える"; fake = $false; sheets = 2 }
        ) {
            param ($label, $fake, $sheets)
            $rows = "<row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>$('a' * 1500)</t></is></c></row>"
            $list = @(1..$sheets | ForEach-Object { @{ Name = "S$_"; Target = "worksheets/sheet$_.xml" } })
            $parts = @{}
            foreach ($i in 1..$sheets) { $parts["xl/worksheets/sheet$i.xml"] = "<worksheet $xNs><sheetData>$rows</sheetData>$(hf ([ordered]@{ oddHeader = "&Cシート$i" }))</worksheet>" }
            $path = newBook $list $parts
            if ($fake) { setDeclaredSize $path "xl/worksheets/sheet1.xml" 100 }
            $script:zipSheetStreamMaxBytes = $(if ($sheets -eq 1) { 1000 } else { 2500 })
            assertFallback $path "size: sheet stream"
            $script:zipSheetStreamMaxBytes = 1000MB
            if (!$fake) { assertSame $path }
        }

        It "部品の上限（100MB 相当）より大きいシートでも、流れ読みの上限の内ならヘッダー・フッターを同じに読む" {
            $rows = "<row r=`"1`"><c r=`"A1`" t=`"inlineStr`"><is><t>$('a' * 3000)</t></is></c></row>"
            $path = newBook @(@{ Name = "大"; Target = "worksheets/sheet1.xml" }) @{ "xl/worksheets/sheet1.xml" = "<worksheet $xNs><sheetData>$rows</sheetData>$(hf ([ordered]@{ oddHeader = '&C大きいシート' }))</worksheet>" }
            $script:zipPartMaxBytes = 2000
            assertSame $path
        }

        It "図形の部品の入れ子が上限ちょうどなら同じに読み、上限を超えたら読まずに返して、PowerShell の読み手と同じ例外にする" {
            $make = {
                param ($count)
                $inner = ("<xdr:grpSp>" * $count) + (xSp @("奥")) + ("</xdr:grpSp>" * $count)
                newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{
                    "xl/worksheets/sheet1.xml"            = sheetXml
                    "xl/worksheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing1.xml"))
                    "xl/drawings/drawing1.xml"            = drawing (xAnchor 0 0 $inner)
                }
            }
            # 根の wsDr・twoCellAnchor・grpSp の並び・sp・txBody・p・r・t。t が最も深い（sp の中は 5 段）
            $script:xmlMaxDepth = 40
            assertSame (& $make (40 - 2 - 5))
            $over = & $make (40 - 2 - 5 + 1)
            assertFallback $over "xml depth"
            (readWithPowerShell $over) | Should -Be "例外: RuntimeException: ${xmlTooDeepMessage}"
        }
    }

    It "巨大な入力（図形 3,000 個・数 MB の sheetData・長い書式コード・20 万段の入れ子）でも、時間が伸びずに同じ結果か読まずに返す" {
        $anchors = (1..3000 | ForEach-Object { xAnchor ($_ % 7) (3000 - $_) (xSp @("図形$_")) }) -join ""
        $rows = (1..40000 | ForEach-Object { "<row r=`"$_`"><c r=`"A$_`"><v>$_</v></c></row>" }) -join ""
        $longCode = "&C" + ("見出し&P&K000000&12" * 20000)
        $path = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{
            "xl/worksheets/sheet1.xml"            = "<worksheet $xNs><sheetData>$rows</sheetData>$(hf ([ordered]@{ oddHeader = $longCode }))</worksheet>"
            "xl/worksheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing1.xml"))
            "xl/drawings/drawing1.xml"            = drawing $anchors
        }
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $native = invokeNativeRead $path
        $watch.Stop()
        $native.Done | Should -BeTrue -Because "理由: $($native.Reason)"
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 20
        @($native.Lines[0]).Count | Should -Be 3000
        $native.Lines[1][0] | Should -BeLike "見出し*"

        $deep = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{
            "xl/worksheets/sheet1.xml"            = sheetXml
            "xl/worksheets/_rels/sheet1.xml.rels" = rels @(, @("rId1", "drawing", "../drawings/drawing1.xml"))
            "xl/drawings/drawing1.xml"            = drawing (xAnchor 0 0 (("<xdr:grpSp>" * 200000) + ("</xdr:grpSp>" * 200000)))
        }
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        (invokeNativeRead $deep).Reason | Should -Be "xml depth"
        $watch.Stop()
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 20
    }

    It "流れ読みの上限が 1 未満の頼みは引数の誤りにし、readNativeOfficeUnits は xlsx で上限を渡し忘れたら止める" {
        $path = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{ "xl/worksheets/sheet1.xml" = sheetXml }
        $saved = $script:zipSheetStreamMaxBytes
        try {
            $script:zipSheetStreamMaxBytes = 0
            { invokeNativeRead $path } | Should -Throw -ExpectedMessage "*シートの流れ読みの上限は 1 以上です*"
        } finally {
            $script:zipSheetStreamMaxBytes = $saved
        }
        { readNativeOfficeUnits $script:core (toLongPath $path) "xlsx" $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth } | Should -Throw -ExpectedMessage "*sheetStreamMaxBytes*"
        ($null -ne (readNativeOfficeUnits $script:core (toLongPath $path) "xlsx" $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth $script:zipSheetStreamMaxBytes).Units) | Should -BeTrue -Because "上限を渡せば読む"
    }

    It "ZIP でない・空・途中で切れたファイルも、例外にせず読まずに返す" {
        $text = Join-Path $TestDrive "テキスト.xlsx"
        [System.IO.File]::WriteAllText($text, "ZIP ではない")
        (invokeNativeRead $text).Done | Should -BeFalse
        $empty = Join-Path $TestDrive "空.xlsx"
        [System.IO.File]::WriteAllBytes($empty, [byte[]]@())
        (invokeNativeRead $empty).Done | Should -BeFalse
        $book = newBook @(@{ Name = "S"; Target = "worksheets/sheet1.xml" }) @{ "xl/worksheets/sheet1.xml" = sheetXml }
        $bytes = [System.IO.File]::ReadAllBytes($book)
        $cut = Join-Path $TestDrive "切れた.xlsx"
        [System.IO.File]::WriteAllBytes($cut, $bytes[0..([int]($bytes.Length / 2))])
        (invokeNativeRead $cut).Done | Should -BeFalse
    }

    It "Excel のブックでない ZIP（xl/workbook.xml が無い）は、何も無いユニットを返す（PowerShell の読み手と同じ）" {
        $path = Join-Path $TestDrive "binary.xlsb"
        newZip $path @{ "xl/workbook.bin" = "binary" }
        (invokeNativeRead $path).Done | Should -BeTrue
        @((invokeNativeRead $path).Places).Count | Should -Be 0
        (readXlsxObjectUnits $path).Count | Should -Be 0
    }
}
