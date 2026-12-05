# C# の部品の Word・PowerPoint の読み手（scripts\native\OfficeReader.cs）が、PowerShell の読み手（readDocxUnits・readPptxUnits）と
# 同じユニット・同じ TSV を返すことを、同じ入力の表で確かめる（docs/design/structure/native.md「2 つの実装が同じ結果を出すことの確かめ方」）。
# C# の読み手の表は、置き場（scripts\native）に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ流れる。
# 作業スレッドへの受け渡し（exportNativeCoreState・importNativeCoreState）と、読む所の切り替え（readDocumentUnits）は DLL が無くても流れる。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
    $dataRoot = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\..\testdata"))
    # tests\testdata の Word・PowerPoint の文書すべて（壊れたもの・パスワード付き・埋め込みのあるものも）
    $dataCases = @(Get-ChildItem -LiteralPath $dataRoot -Recurse -File | Where-Object { $_.Extension -match '(?i)^\.(doc|ppt)[xm]$' } | Sort-Object FullName | ForEach-Object {
        @{ name = $_.FullName.Substring($dataRoot.Length + 1); path = $_.FullName }
    })
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\office\office_reader.ps1"
    . "${scriptsDir}\shared\office\office_embedded.ps1"
    . "${scriptsDir}\shared\office\office_app.ps1"
    . "${scriptsDir}\tebunko\indexer\extract_office.ps1"

    $script:wNs = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    $script:pNs = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
    $script:relNs = 'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"'
    $script:officeRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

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

    function script:wPara([string]$text) { "<w:p><w:r><w:t xml:space=`"preserve`">${text}</w:t></w:r></w:p>" }
    function script:pShape([string]$text, [string]$placeholder = "") {
        $ph = $(if ($placeholder) { "<p:ph type=`"${placeholder}`"/>" } else { "" })
        "<p:sp><p:nvSpPr><p:cNvPr id=`"2`" name=`"s`"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>"
    }
    function script:rels([object[]]$items) {
        # items: @(Id, 種類の末尾, Target) の並び
        $body = ($items | ForEach-Object { "<Relationship Id=`"$($_[0])`" Type=`"${officeRel}/$($_[1])`" Target=`"$($_[2])`"/>" }) -join ""
        "<Relationships ${relNs}>${body}</Relationships>"
    }

    # 置き場の DLL を、このランスペースで使う（DLL が無ければ $null）
    function script:useProductCore {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        return (getNativeCore)
    }

    # C# の読み手の答え（Done・Reason・Places・Lines）をそのまま返す
    function script:invokeNativeRead([string]$path, [long]$partMax = $script:zipPartMaxBytes, [long]$totalMax = $script:zipTotalMaxBytes) {
        $core = getNativeCore
        $request = New-Object ($core.OfficeReader.Assembly.GetType("Tebunko.Native.OfficeReadRequest"))
        $request.Contract = $core.Contract
        $request.Path = toLongPath $path
        $request.Kind = $(if ($path -match '(?i)\.doc[xm]$') { "docx" } else { "pptx" })
        $request.PartMaxBytes = $partMax
        $request.TotalMaxBytes = $totalMax
        $request.XmlMaxDepth = $script:xmlMaxDepth
        $reader = $core.OfficeReader
        return $reader::Read($request)
    }

    # 入れ子の深い文書の部品（{DEEP} を $open … $close の $count 重の入れ子にする）。名前は入れ子を置く部品
    function script:deepEntries([string]$kind, [int]$count) {
        $chain = { param ($open, $close, $inner) ($open * $count) + $inner + ($close * $count) }
        $para = wPara '本文'
        switch ($kind) {
            "Word の本文" { return @{ "word/document.xml" = "<w:document ${wNs}><w:body>${para}$(& $chain '<w:sdt>' '</w:sdt>' (wPara '奥'))</w:body></w:document>" } }
            "Word のコメント" {
                $comment = '<w:comment w:id="1">' + (wPara '指摘')
                return [ordered]@{
                    "word/document.xml" = "<w:document ${wNs}><w:body><w:p><w:r><w:t>本文</w:t></w:r><w:r><w:commentReference w:id=`"1`"/></w:r></w:p></w:body></w:document>"
                    "word/comments.xml" = "<w:comments ${wNs}>$(& $chain $comment '</w:comment>' '')</w:comments>"
                }
            }
            "Word のグラフ" {
                return [ordered]@{
                    "word/document.xml"            = "<w:document ${wNs}><w:body>${para}<w:p><w:r><w:drawing><a:graphic><a:graphicData><c:chart r:id=`"rId5`"/></a:graphicData></a:graphic></w:drawing></w:r></w:p></w:body></w:document>"
                    "word/_rels/document.xml.rels" = (rels @(, @("rId5", "chart", "charts/chart1.xml")))
                    "word/charts/chart1.xml"       = "<c:chartSpace ${wNs}><c:chart><c:title><c:tx><c:strRef><c:strCache><c:pt idx=`"0`">$(& $chain '<c:v>' '</c:v>' '売上')</c:pt></c:strCache></c:strRef></c:tx></c:title></c:chart></c:chartSpace>"
                }
            }
            "PowerPoint のスライド" { return (deepSlideEntries "<p:sld ${pNs}><p:cSld><p:spTree>$(pShape '本文')$(& $chain '<p:grpSp>' '</p:grpSp>' (pShape '奥'))</p:spTree></p:cSld></p:sld>" $null) }
            "PowerPoint のコメント" { return (deepSlideEntries "<p:sld ${pNs}><p:cSld><p:spTree>$(pShape '本文')</p:spTree></p:cSld></p:sld>" "<p:cmLst ${pNs}><p:cm authorId=`"0`">$(& $chain '<p:text>' '</p:text>' '指摘')</p:cm></p:cmLst>") }
        }
    }

    # 入れ子を置く部品
    $script:deepParts = @{
        "Word の本文" = "word/document.xml"; "Word のコメント" = "word/comments.xml"; "Word のグラフ" = "word/charts/chart1.xml"
        "PowerPoint のスライド" = "ppt/slides/slide1.xml"; "PowerPoint のコメント" = "ppt/comments/comment1.xml"
    }

    function script:deepSlideEntries([string]$slide, [string]$comments) {
        $entries = [ordered]@{
            "ppt/presentation.xml"            = "<p:presentation ${pNs}><p:sldIdLst><p:sldId id=`"256`" r:id=`"rId2`"/></p:sldIdLst></p:presentation>"
            "ppt/_rels/presentation.xml.rels" = (rels @(, @("rId2", "slide", "slides/slide1.xml")))
            "ppt/slides/slide1.xml"           = $slide
        }
        if ($comments) {
            $entries["ppt/slides/_rels/slide1.xml.rels"] = (rels @(, @("rId1", "comments", "../comments/comment1.xml")))
            $entries["ppt/comments/comment1.xml"] = $comments
        }
        return $entries
    }

    # XML の最も深い要素の段（根の要素を 1 段と数える）
    function script:getMaxLevel([string]$xml) {
        $max = 0
        $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($xml)))
        try {
            while ($reader.Read()) {
                if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element -and $reader.Depth + 1 -gt $max) { $max = $reader.Depth + 1 }
            }
        } finally {
            $reader.Dispose()
        }
        return $max
    }

    # 入れ子を置く部品の最も深い要素が、ちょうど $level 段の文書を作る（入れ子の数を、1 重のときの段から決める）
    function script:newDeepDocument([string]$kind, [int]$level) {
        $part = $script:deepParts[$kind]
        $once = deepEntries $kind 1
        $count = 1 + $level - (getMaxLevel $once[$part])
        $entries = deepEntries $kind $count
        getMaxLevel $entries[$part] | Should -Be $level
        $path = Join-Path $TestDrive ("深い_" + [Guid]::NewGuid().ToString("N") + $(if ($kind -like "Word*") { ".docx" } else { ".pptx" }))
        newZip $path $entries
        return $path
    }

    # PowerShell の読み手の答え。例外なら @{ Error = 文言 }
    function script:readWithPowerShell([string]$path) {
        try {
            $units = $(if ($path -match '(?i)\.doc[xm]$') { readDocxUnits $path } else { readPptxUnits $path })
            return @{ Units = $units }
        } catch {
            return @{ Error = $_.Exception.Message }
        }
    }

    # ユニットを、場所と行が分かる 1 つの文字列にする（比べた結果の差が読めるように）
    function script:formatUnits($units) {
        $parts = foreach ($name in $units.Keys) { "[$name]`n" + (@($units[$name]) -join "`n") }
        return ($parts -join "`n")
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

    # 2 つの読み手で読み、C# が読んだときは同じユニットと同じ TSV か、読まなかったときは理由を返す
    function script:compareReaders([string]$path) {
        $expected = readWithPowerShell $path
        $native = invokeNativeRead $path
        if (!$native.Done) {
            return @{ Done = $false; Reason = $native.Reason; Expected = $expected }
        }
        $units = New-Object System.Collections.Specialized.OrderedDictionary
        for ($i = 0; $i -lt $native.Places.Length; $i++) { $units[$native.Places[$i]] = $native.Lines[$i] }
        return @{ Done = $true; Expected = $expected; Actual = $units }
    }

    function script:assertSame([string]$path) {
        $result = compareReaders $path
        $result.Done | Should -BeTrue -Because "C# の読み手が読むこと（理由: $($result.Reason)）"
        $result.Expected.Error | Should -BeNullOrEmpty
        (formatUnits $result.Actual) | Should -BeExactly (formatUnits $result.Expected.Units)
        (writeTsv $result.Actual) | Should -BeExactly (writeTsv $result.Expected.Units)
    }
}

Describe "Word・PowerPoint の読み手を作業スレッドへ渡す・切り替える" -Tag Io {
    BeforeEach {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
    }
    AfterEach {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "司令が決めた結果（切り替えを含む）を、作業スレッドがそのまま受け取る" {
        $script:nativeCoreState = @{ Core = $null; Reason = "no-dll"; Detail = "" }
        $script:nativeCoreDisabled = $true
        $exported = exportNativeCoreState
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        importNativeCoreState $exported
        $script:nativeCoreState.Reason | Should -Be "no-dll"
        $script:nativeCoreDisabled | Should -BeTrue
    }

    It "渡されなければ（$null）、何も変えない（そのスレッドで決める）" {
        $script:nativeCoreState = $null
        importNativeCoreState $null
        $script:nativeCoreState | Should -BeNullOrEmpty
    }

    It "C# の部品を使わないときは、PowerShell の読み手で読む" {
        $path = Join-Path $TestDrive "切り替え.docx"
        newZip $path @{ "word/document.xml" = "<w:document ${wNs}><w:body>$(wPara '本文')</w:body></w:document>" }
        $script:nativeCoreState = @{ Core = $null; Reason = "no-dll"; Detail = "" }
        $script:nativeCoreDisabled = $false
        $units = readDocumentUnits $true $path $null $null
        @($units.Keys) -join "|" | Should -Be "ページ001"
        @($units["ページ001"]) -join "|" | Should -Be "本文"
    }

}

Describe "入れ子の深い XML の文書（PowerShell の読み手。DLL が無くても流れる）" -Tag Io {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        $script:nativeCoreState = @{ Core = $null; Reason = "no-dll"; Detail = "" }
        $script:nativeCoreDisabled = $false
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "<kind>: 上限ちょうどの段は読み、上限を超えたら読めない文書の文言の例外にする" -TestCases @(
        @{ kind = "Word の本文"; place = "ページ001"; text = "奥" }
        @{ kind = "Word のコメント"; place = "ページ001[コメント]"; text = "指摘" }
        @{ kind = "Word のグラフ"; place = "ページ001[図形]"; text = "売上" }
        @{ kind = "PowerPoint のスライド"; place = "スライド001"; text = "奥" }
        @{ kind = "PowerPoint のコメント"; place = "スライド001[コメント]"; text = "指摘" }
    ) {
        param ($kind, $place, $text)
        $isWord = $kind -like "Word*"
        $units = readDocumentUnits $isWord (newDeepDocument $kind $script:xmlMaxDepth) $null $null
        @($units[$place]) -join "|" | Should -BeLike "*${text}*"
        { readDocumentUnits $isWord (newDeepDocument $kind ($script:xmlMaxDepth + 1)) $null $null } | Should -Throw -ExpectedMessage ${xmlTooDeepMessage}
    }

    It "コメントを 20 万段の入れ子にした文書も、数秒で読めない文書にする（入れ子ごとに読み直して 2 乗で伸びない）" {
        $path = Join-Path $TestDrive "深いコメント.docx"
        newZip $path (deepEntries "Word のコメント" 200000)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        { readDocumentUnits $true $path $null $null } | Should -Throw -ExpectedMessage ${xmlTooDeepMessage}
        $watch.Stop()
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 60  # 直す前は 156 秒。混んだ CI でも落ちないよう余裕を取る
    }

    It "150 万段の入れ子にした文書でも、プロセスが落ちずに読めない文書にする（子のプロセスで読む。DLL があれば C# の読み手も通る）" {
        # 直す前は、要素の文字（InnerText）の再帰でスタックオーバーフローになり、プロセスごと落ちた（テストの流しも止まるので子のプロセスで読む）。
        # グラフの値（段落を流して読む所で先に止まる）と、PowerPoint のコメントの文字（XmlDocument に読み込んでから深さを確かめる所を通る）の 2 つ
        $chart = Join-Path $TestDrive "深いグラフ.docx"
        newZip $chart (deepEntries "Word のグラフ" 1500000)
        $comment = Join-Path $TestDrive "深いコメント.pptx"
        newZip $comment (deepEntries "PowerPoint のコメント" 1500000)
        $probe = Join-Path $TestDrive "deep_probe.ps1"
        Set-Content -LiteralPath $probe -Encoding UTF8 -Value @'
param ([string]$tests, [string]$chart, [string]$comment, [string]$result)
. "$tests\helpers\load.ps1"
. "${scriptsDir}\shared\office\office_reader.ps1"
. "${scriptsDir}\shared\office\office_embedded.ps1"
. "${scriptsDir}\shared\office\office_app.ps1"
. "${scriptsDir}\tebunko\indexer\extract_office.ps1"
$messages = foreach ($item in @(@($true, $chart), @($false, $comment))) {
    try { [void](readDocumentUnits $item[0] $item[1] $null $null); "読めた" } catch { "例外: $($_.Exception.Message)" }
}
[System.IO.File]::WriteAllText($result, ($messages -join "|"), (New-Object System.Text.UTF8Encoding($false)))
'@
        $result = Join-Path $TestDrive "deep_probe.txt"
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe -tests (Resolve-Path "$PSScriptRoot\..\..").Path -chart $chart -comment $comment -result $result 2>&1
        $LASTEXITCODE | Should -Be 0 -Because ($output -join "`n")
        [System.IO.File]::ReadAllText($result) | Should -BeExactly "例外: ${xmlTooDeepMessage}|例外: ${xmlTooDeepMessage}"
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
        $script:core.OfficeReader | Should -Not -BeNullOrEmpty
    }

    It "試験の文書 <name>: 読んだときは同じユニットと同じ TSV、読まなかったときは埋め込みか、PowerShell の読み手も読めない入力" -TestCases $dataCases {
        param ($name, $path)
        $result = compareReaders $path
        if ($result.Done) {
            $result.Expected.Error | Should -BeNullOrEmpty -Because "PowerShell の読み手が読めない入力を、C# の読み手だけが読まない"
            (formatUnits $result.Actual) | Should -BeExactly (formatUnits $result.Expected.Units)
            (writeTsv $result.Actual) | Should -BeExactly (writeTsv $result.Expected.Units)
        } elseif ($result.Reason -ne "embed") {
            $result.Expected.Error | Should -Not -BeNullOrEmpty -Because "C# の読み手が読まなかった（$($result.Reason)）のは、PowerShell の読み手も読めない入力だけ"
        }
    }

    It "試験の文書の大半を、C# の読み手が読む（読み直しばかりにならない）" {
        $files = @(Get-ChildItem -LiteralPath $testDataDir -Recurse -File | Where-Object { $_.Extension -match '(?i)^\.(doc|ppt)[xm]$' })
        $done = @($files | Where-Object { (invokeNativeRead $_.FullName).Done }).Count
        $done | Should -BeGreaterOrEqual 25
    }

    It "DLL があれば、readDocumentUnits は PowerShell の読み手を呼ばずに C# の読み手で読み、同じユニットを返す（<name>）" -TestCases @(
        @{ name = "Word"; file = "基本.docx"; isWord = $true }
        @{ name = "PowerPoint"; file = "基本.pptx"; isWord = $false }
    ) {
        param ($name, $file, $isWord)
        $path = @(Get-ChildItem -LiteralPath (Join-Path $testDataDir "office") -Recurse -File -Filter $file)[0].FullName
        $expected = $(if ($isWord) { readDocxUnits $path } else { readPptxUnits $path })
        Mock readDocxUnits { throw "PowerShell の読み手を呼んではいけない" }
        Mock readPptxUnits { throw "PowerShell の読み手を呼んではいけない" }
        $timing = @{}
        $units = readDocumentUnits $isWord $path $null $null $timing
        (formatUnits $units) | Should -BeExactly (formatUnits $expected)
        $timing.Native | Should -Be "C#"
    }

    It "読み直したときは、理由の種類を timing に入れる" {
        $path = @(Get-ChildItem -LiteralPath $testDataDir -Recurse -File -Filter "見積書.docx" | Where-Object { $_.FullName -like "*embedded-objects*" })[0].FullName
        $timing = @{}
        [void](readDocumentUnits $true $path (New-Object System.Collections.Generic.List[string]) (New-Object System.Collections.Generic.List[object]) $timing)
        $timing.Native | Should -Be "embed"
    }

    It "埋め込みのある文書は、PowerShell の読み手で読み直す（読み手を通しで使っても結果は同じ）" {
        $path = @(Get-ChildItem -LiteralPath $testDataDir -Recurse -File -Filter "見積書.docx" | Where-Object { $_.FullName -like "*embedded-objects*" })[0].FullName
        (invokeNativeRead $path).Reason | Should -Be "embed"
        $units = readDocumentUnits $true $path (New-Object System.Collections.Generic.List[string]) (New-Object System.Collections.Generic.List[object])
        (formatUnits $units) | Should -BeExactly (formatUnits (readDocxUnits $path))
    }

    It "Word の細かい形 <label> も同じ" -TestCases @(
        @{ label = "段落・タブ・改行・ハイフン・削除・フィールド"; body = '<w:p><w:r><w:t xml:space="preserve">本文 </w:t></w:r><w:r><w:tab/><w:t>りんご</w:t><w:br/><w:t>x</w:t><w:noBreakHyphen/><w:cr/></w:r><w:del><w:r><w:delText>削除済み</w:delText></w:r></w:del><w:r><w:instrText>PAGE</w:instrText></w:r></w:p><w:p><w:r><w:noBreakHyphen/></w:r></w:p><w:p/>' }
        @{ label = "表・入れ子の表・空のセル・末尾の空セル"; body = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>品名</w:t></w:r></w:p></w:tc><w:tc/><w:tc><w:p><w:r><w:t>価格</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>複数</w:t></w:r></w:p><w:p><w:r><w:t>段落</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>内</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>側</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>' }
        @{ label = "保存時のページ区切り・手動の改ページ・段落前で改ページ"; body = '<w:p><w:r><w:t>1</w:t></w:r></w:p><w:p><w:r><w:lastRenderedPageBreak/><w:t>2</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:lastRenderedPageBreak/><w:t>3</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:pageBreakBefore w:val="false"/></w:pPr><w:r><w:t>4</w:t></w:r></w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>5</w:t></w:r><w:r><w:br w:type="column"/><w:t>6</w:t></w:r></w:p>' }
        @{ label = "セクション区切り（連続とそれ以外）"; body = '<w:p><w:r><w:t>A</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr><w:r><w:t>C</w:t></w:r></w:p><w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>D</w:t></w:r></w:p><w:p><w:r><w:t>E</w:t></w:r></w:p>' }
        @{ label = "テキストボックス（代替表示は読まない・中の表）"; body = '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><w:txbxContent><w:p><w:r><w:t>箱</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>箱の表</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>2</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict><w:txbxContent><w:p><w:r><w:t>箱</w:t></w:r></w:p></w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent><w:t>本文側</w:t></w:r></w:p>' }
        @{ label = "表の中のテキストボックス"; body = '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>セル</w:t></w:r><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>セルの箱</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p></w:tc></w:tr></w:tbl>' }
        @{ label = "書式・移動元・大文字の要素名"; body = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>太字</w:t></w:r><w:moveFrom><w:r><w:t>移動元</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>移動先</w:t></w:r></w:moveTo></w:p><w:P><w:R><w:T>大文字</w:T></w:R></w:P>' }
        # ソフトハイフン（U+00AD）は InvariantCulture の比べで無視される（PowerShell の -eq では "pa&#173;ge" と "page" が同じ）
        @{ label = "ソフトハイフン入りの改ページの種類"; body = '<w:p><w:r><w:t>前</w:t></w:r><w:r><w:br w:type="pa&#173;ge"/></w:r></w:p><w:p><w:r><w:t>後</w:t></w:r><w:r><w:br w:type="&#173;column"/><w:t>列</w:t></w:r></w:p>' }
        @{ label = "空白だけの文字と CDATA"; body = "<w:p><w:r><w:t xml:space=`"preserve`">   </w:t></w:r></w:p><w:p><w:r><w:t><![CDATA[a<b]]></w:t></w:r></w:p><w:p><w:r><w:t>改`r`n行</w:t></w:r></w:p>" }
    ) {
        param ($label, $body)
        $path = Join-Path $TestDrive "細かい形.docx"
        newZip $path @{ "word/document.xml" = "<w:document ${wNs}><w:body>${body}<w:sectPr/></w:body></w:document>" }
        assertSame $path
    }

    It "Word の図形・コメント・ヘッダー・フッター・脚注も同じ" {
        $smartArt = '<w:p><w:r><w:drawing><a:graphic><a:graphicData><dgm:relIds r:dm="rId4"/></a:graphicData></a:graphic></w:drawing></w:r></w:p>'
        $chart = '<w:p><w:r><w:lastRenderedPageBreak/><w:t>2 ページ</w:t></w:r><w:r><w:drawing><a:graphic><a:graphicData><c:chart r:id="rId5"/></a:graphicData></a:graphic></w:drawing></w:r></w:p>'
        $missing = '<w:p><w:r><w:drawing><a:graphic><a:graphicData><c:chart r:id="rId99"/></a:graphicData></a:graphic></w:drawing></w:r></w:p>'
        $comment = '<w:p><w:r><w:t>指摘の所</w:t></w:r><w:r><w:commentReference w:id="1"/></w:r><w:r><w:commentReference w:id="1"/></w:r><w:r><w:commentReference w:id="7"/></w:r></w:p>'
        $path = Join-Path $TestDrive "本文以外.docx"
        newZip $path ([ordered]@{
            "word/document.xml"            = "<w:document ${wNs}><w:body>${comment}${smartArt}${chart}${missing}<w:sectPr/></w:body></w:document>"
            "word/_rels/document.xml.rels" = (rels @(@("rId4", "diagramData", "diagrams/data1.xml"), @("rId5", "chart", "charts/chart1.xml"), @("rId6", "hyperlink", "http://example.com")))
            "word/diagrams/data1.xml"      = "<dgm:dataModel ${wNs}><dgm:ptLst><dgm:pt><dgm:t><a:p><a:r><a:t>工程1</a:t></a:r></a:p></dgm:t></dgm:pt><dgm:pt><dgm:t><a:p><a:r><a:t>工程2</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>"
            "word/charts/chart1.xml"       = "<c:chartSpace ${wNs}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>売上</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:tx><c:strRef><c:strCache><c:pt idx=`"0`"><c:v>東京</c:v></c:pt></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache><c:pt idx=`"0`"><c:v>項目</c:v></c:pt></c:strCache></c:strRef></c:cat></c:ser><c:ser><c:tx><c:v>売上</c:v></c:tx></c:ser></c:barChart><c:valAx><c:title><c:tx><c:strRef><c:strCache><c:pt idx=`"0`"><c:v> 金額 </c:v></c:pt></c:strCache></c:strRef></c:tx></c:title></c:valAx></c:plotArea></c:chart></c:chartSpace>"
            "word/comments.xml"            = "<w:comments ${wNs}><w:comment w:id=`"1`" w:author=`"test`">$(wPara 'コメント本文')$(wPara '2 段落目')</w:comment><w:comment w:id=`"3`">$(wPara '参照の無いコメント')</w:comment><w:comment w:id=`"2`">$(wPara '返信')</w:comment><w:comment w:id=`"5`"><w:p/></w:comment></w:comments>"
            "word/header2.xml"             = "<w:hdr ${wNs}>$(wPara '社外秘')$(wPara '2 番目のヘッダー')</w:hdr>"
            "word/header1.xml"             = "<w:hdr ${wNs}>$(wPara '社外秘')</w:hdr>"
            "word/footer10.xml"            = "<w:ftr ${wNs}>$(wPara 'フッター10')</w:ftr>"
            "word/footer1.xml"             = "<w:ftr ${wNs}>$(wPara 'フッター1')</w:ftr>"
            "word/Header3.xml"             = "<w:hdr ${wNs}>$(wPara '大文字のヘッダー')</w:hdr>"
            "word/footnotes.xml"           = "<w:footnotes ${wNs}><w:footnote w:type=`"separator`" w:id=`"-1`"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:id=`"1`">$(wPara '脚注本文')</w:footnote></w:footnotes>"
            "word/endnotes.xml"            = "<w:endnotes ${wNs}></w:endnotes>"
        })
        assertSame $path
    }

    It "グラフの値の名前空間にソフトハイフンが入っていても同じ（名前は序数で比べ、別の名前空間として読まない）" {
        # カルチャの比べ（-ceq）では、ソフトハイフン（U+00AD）入りの名前空間を同じと見てしまい、C# の読み手（序数）と結果が分かれた
        $chart = "<c:chartSpace ${wNs}><c:chart><c:plotArea><c:barChart>" +
            "<c:ser><c:tx><c:strRef><c:strCache><c:pt idx=`"0`"><c2:v xmlns:c2=`"http://schemas.openxmlformats.org/drawingml/2006/ch&#173;art`">偽の系列</c2:v></c:pt></c:strCache></c:strRef></c:tx></c:ser>" +
            "<c:ser><c:tx><c:v>本物の系列</c:v></c:tx></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"
        $path = Join-Path $TestDrive "ソフトハイフン.docx"
        newZip $path ([ordered]@{
            "word/document.xml"            = "<w:document ${wNs}><w:body>$(wPara '本文')<w:p><w:r><w:drawing><a:graphic><a:graphicData><c:chart r:id=`"rId5`"/></a:graphicData></a:graphic></w:drawing></w:r></w:p></w:body></w:document>"
            "word/_rels/document.xml.rels" = (rels @(, @("rId5", "chart", "charts/chart1.xml")))
            "word/charts/chart1.xml"       = $chart
        })
        assertSame $path
        @((readDocxUnits $path)["ページ001[図形]"]) -join "|" | Should -Be "本物の系列"
    }

    It "PowerPoint の細かい形も同じ（表示順・非表示・プレースホルダー・表・グループ・ノート・フッター・コメント・図形・マスター）" {
        $table = '<p:graphicFrame><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>項目</a:t></a:r></a:p></a:txBody></a:tc><a:tc/><a:tc><a:txBody><a:p><a:r><a:t>値</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
        $objects = '<p:graphicFrame><a:graphic><a:graphicData><dgm:relIds r:dm="rId7"/></a:graphicData></a:graphic></p:graphicFrame><p:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId8"/></a:graphicData></a:graphic></p:graphicFrame>'
        $emptyPh = '<p:sp><p:nvSpPr><p:cNvPr id="3" name="s"/><p:cNvSpPr/><p:nvPr><p:ph/></p:nvPr></p:nvSpPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>種類なし見本</a:t></a:r></a:p></p:txBody></p:sp>'
        $path = Join-Path $TestDrive "提案.pptx"
        newZip $path ([ordered]@{
            "ppt/presentation.xml"                         = "<p:presentation ${pNs}><p:notesMasterIdLst><p:notesMasterId r:id=`"rId20`"/></p:notesMasterIdLst><p:sldIdLst><p:sldId id=`"256`" r:id=`"rId3`"/><p:sldId id=`"257`" r:id=`"rId2`"/><p:sldId id=`"258`" r:id=`"rId9`"/><p:sldId id=`"259`" r:id=`"rId4`"/></p:sldIdLst></p:presentation>"
            "ppt/_rels/presentation.xml.rels"              = (rels @(@("rId2", "slide", "slides/slide1.xml"), @("rId3", "slide", "slides/slide2.xml"), @("rId4", "slide", "/ppt/slides/slide3.xml"), @("rId20", "notesMaster", "notesMasters/notesMaster1.xml")))
            "ppt/slides/slide2.xml"                        = "<p:sld ${pNs}><p:cSld><p:spTree>$(pShape '表紙' 'title')<p:grpSp>$(pShape 'グループ内')</p:grpSp>$(pShape '1' 'sldNum')$(pShape '社外秘' 'ftr')${table}${objects}</p:spTree></p:cSld></p:sld>"
            "ppt/slides/_rels/slide2.xml.rels"             = (rels @(@("rId1", "slideLayout", "../slideLayouts/slideLayout2.xml"), @("rId7", "diagramData", "../diagrams/data1.xml"), @("rId8", "chart", "../charts/chart1.xml"), @("rId9", "comments", "../comments/comment1.xml")))
            "ppt/slides/slide1.xml"                        = "<p:sld ${pNs} show=`"0`"><p:cSld><p:spTree>$(pShape '非表示の内容')$(pShape '社外秘' 'ftr')$(pShape '別のフッター' 'ftr')$(pShape '2026/09/19' 'dt')</p:spTree></p:cSld></p:sld>"
            "ppt/slides/_rels/slide1.xml.rels"             = (rels @(@("rId1", "notesSlide", "../notesSlides/notesSlide1.xml"), @("rId2", "slideLayout", "../slideLayouts/slideLayout1.xml"), @("rId3", "comments", "../comments/modernComment_1.xml")))
            "ppt/slides/slide3.xml"                        = "<p:sld ${pNs}><p:cSld><p:spTree></p:spTree></p:cSld></p:sld>"
            "ppt/notesSlides/notesSlide1.xml"              = "<p:notes ${pNs}><p:cSld><p:spTree>$(pShape 'ノート本文' 'body')$(pShape '2' 'sldNum')</p:spTree></p:cSld></p:notes>"
            "ppt/diagrams/data1.xml"                       = "<dgm:dataModel ${pNs}><dgm:ptLst><dgm:pt><dgm:t><a:p><a:r><a:t>工程</a:t></a:r></a:p></dgm:t></dgm:pt></dgm:ptLst></dgm:dataModel>"
            "ppt/charts/chart1.xml"                        = "<c:chartSpace ${pNs}><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>推移</a:t></a:r></a:p></c:rich></c:tx></c:title></c:chart></c:chartSpace>"
            "ppt/comments/comment1.xml"                    = "<p:cmLst ${pNs}><p:cm authorId=`"0`"><p:text> 旧形式のコメント </p:text></p:cm><p:cm authorId=`"0`"><p:text>  </p:text></p:cm></p:cmLst>"
            "ppt/comments/modernComment_1.xml"             = "<p188:cmLst xmlns:p188=`"http://schemas.microsoft.com/office/powerpoint/2018/8/main`" ${pNs}><p188:cm id=`"{1}`"><p188:replyLst><p188:reply id=`"{2}`"><p188:txBody><a:p><a:r><a:t>返信</a:t></a:r></a:p></p188:txBody></p188:reply></p188:replyLst><p188:txBody><a:p><a:r><a:t>新形式のコメント</a:t></a:r></a:p><a:p><a:r><a:t>2 段落</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>"
            "ppt/slideLayouts/slideLayout1.xml"            = "<p:sldLayout ${pNs}><p:cSld><p:spTree>$(pShape 'レイアウト見本' 'body')$(pShape 'レイアウト1の文字')$(pShape '社外秘 営業部')</p:spTree></p:cSld></p:sldLayout>"
            "ppt/slideLayouts/slideLayout2.xml"            = "<p:sldLayout ${pNs}><p:cSld><p:spTree>$(pShape 'レイアウト2の文字')</p:spTree></p:cSld></p:sldLayout>"
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels" = (rels @(, @("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")))
            "ppt/slideLayouts/_rels/slideLayout2.xml.rels" = "<Relationships ${relNs}><broken"
            "ppt/slideMasters/slideMaster1.xml"            = "<p:sldMaster ${pNs}><p:cSld><p:spTree>$(pShape 'マスター見本' 'title')${emptyPh}$(pShape '社外秘 営業部')<p:grpSp>$(pShape 'ロゴ')</p:grpSp>${table}$(pShape '1' 'sldNum')</p:spTree></p:cSld></p:sldMaster>"
            "ppt/notesMasters/notesMaster1.xml"            = "<p:notesMaster ${pNs}><p:cSld><p:spTree>$(pShape 'ノート見本' 'body')$(pShape 'ノートマスターの文字')</p:spTree></p:cSld></p:notesMaster>"
        })
        assertSame $path
    }

    It "読み直すとき <label> も、通しの結果（ユニットか例外）は PowerShell の読み手と同じ" -TestCases @(
        # 部品の中身の NS は、名前空間の宣言（テストの用意で決める）に置き換える
        @{ label = "壊れた XML"; entries = @{ "word/document.xml" = "<w:document NS><w:body><w:p>" } }
        @{ label = "本文が無い"; entries = @{ "word/other.xml" = "<x/>" } }
        @{ label = "埋め込み（Word）"; entries = @{ "word/document.xml" = '<w:document NS><w:body><w:p><w:r><w:object><o:OLEObject Type="Embed" r:id="rId9"/></w:object></w:r></w:p></w:body></w:document>' } }
        @{ label = "大文字と小文字だけ違うヘッダーの部品（並びが Sort-Object で決まる）"; entries = @{ "word/document.xml" = '<w:document NS><w:body><w:p><w:r><w:t>本文</w:t></w:r></w:p></w:body></w:document>'; "word/header1.xml" = '<w:hdr NS><w:p><w:r><w:t>小文字</w:t></w:r></w:p></w:hdr>' }; extra = @("word/HEADER1.xml", '<w:hdr NS><w:p><w:r><w:t>大文字</w:t></w:r></w:p></w:hdr>') }
        @{ label = "参照の無いコメントの番号が同じ"; entries = @{ "word/document.xml" = '<w:document NS><w:body><w:p><w:r><w:t>本文</w:t></w:r></w:p></w:body></w:document>'; "word/comments.xml" = '<w:comments NS><w:comment w:id="a"><w:p><w:r><w:t>x</w:t></w:r></w:p></w:comment><w:comment w:id="b"><w:p><w:r><w:t>y</w:t></w:r></w:p></w:comment></w:comments>' } }
    ) {
        param ($label, $entries, $extra)
        $path = Join-Path $TestDrive "読み直し.docx"
        $filled = @{}
        foreach ($name in $entries.Keys) { $filled[$name] = $entries[$name].Replace(" NS>", " ${wNs}>") }
        newZip $path $filled
        if ($extra) {
            # hashtable では大文字と小文字だけ違う名前を並べられないので、ZIP に後から足す
            $zip = [System.IO.Compression.ZipFile]::Open($path, [System.IO.Compression.ZipArchiveMode]::Update)
            try {
                $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($extra[0]).Open(), (New-Object System.Text.UTF8Encoding($false)))
                $writer.Write($extra[1].Replace(" NS>", " ${wNs}>"))
                $writer.Dispose()
            } finally {
                $zip.Dispose()
            }
        }
        (invokeNativeRead $path).Done | Should -BeFalse
        $expected = readWithPowerShell $path
        $actual = try { @{ Units = (readDocumentUnits $true $path (New-Object System.Collections.Generic.List[string]) (New-Object System.Collections.Generic.List[object])) } } catch { @{ Error = $_.Exception.Message } }
        $actual.Error | Should -Be $expected.Error
        if ($null -eq $expected.Error) {
            (formatUnits $actual.Units) | Should -BeExactly (formatUnits $expected.Units)
        }
    }

    It "1 つのスライドに同じ種類のリレーションシップが 2 つあるときは、PowerShell の読み手で読み直す（並びが hashtable で決まるため）" {
        $path = Join-Path $TestDrive "二重.pptx"
        newZip $path ([ordered]@{
            "ppt/presentation.xml"            = "<p:presentation ${pNs}><p:sldIdLst><p:sldId id=`"256`" r:id=`"rId2`"/></p:sldIdLst></p:presentation>"
            "ppt/_rels/presentation.xml.rels" = (rels @(, @("rId2", "slide", "slides/slide1.xml")))
            "ppt/slides/slide1.xml"           = "<p:sld ${pNs}><p:cSld><p:spTree>$(pShape '本文')</p:spTree></p:cSld></p:sld>"
            "ppt/slides/_rels/slide1.xml.rels" = (rels @(@("rId1", "comments", "../comments/comment1.xml"), @("rId2", "comments", "../comments/comment2.xml")))
        })
        (invokeNativeRead $path).Reason | Should -BeLike "relation order*"
    }

    It "ヘッダー・フッターの部品が多くても（8,000 個）、並べと名前の重なりの確かめで時間が伸びない" {
        # 名前の重なりを総当たりで調べると部品の数の 2 乗で伸びる（8,000 個で 70 秒を超えた）。並べた後の隣どうしだけを見る
        $path = Join-Path $TestDrive "ヘッダー多数.docx"
        $entries = [ordered]@{ "word/document.xml" = "<w:document ${wNs}><w:body>$(wPara '本文')</w:body></w:document>" }
        for ($i = 1; $i -le 4000; $i++) {
            $entries["word/header$i.xml"] = "<w:hdr ${wNs}>$(wPara '社外秘')</w:hdr>"
            $entries["word/footer$i.xml"] = "<w:ftr ${wNs}>$(wPara 'フッター')</w:ftr>"
        }
        newZip $path $entries
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $result = invokeNativeRead $path
        $watch.Stop()
        $result.Done | Should -BeTrue -Because "理由: $($result.Reason)"
        $watch.Elapsed.TotalSeconds | Should -BeLessThan 15
        $at = [Array]::IndexOf($result.Places, "ヘッダー・フッター")
        ($result.Lines[$at] -join "|") | Should -Be "社外秘|フッター"
    }

    It "部品が上限を超えたら読まずに返し、PowerShell の読み手と同じ大きさの例外にする" {
        $path = Join-Path $TestDrive "大きい.docx"
        newZip $path @{ "word/document.xml" = "<w:document ${wNs}><w:body>$((1..200 | ForEach-Object { wPara "行$_" }) -join '')</w:body></w:document>" }
        (invokeNativeRead $path 1000 300MB).Reason | Should -Be "size: part"
        (invokeNativeRead $path 100MB 1000).Reason | Should -Be "size: total"
        $saved = $script:zipPartMaxBytes
        try {
            $script:zipPartMaxBytes = 1000
            { readDocumentUnits $true $path $null $null } | Should -Throw -ExceptionType ([ZipSizeLimitException])
        } finally {
            $script:zipPartMaxBytes = $saved
        }
    }

    It "部品の申告の大きさを偽った ZIP は、申告の大きさを超えて読まずに返す" {
        $path = Join-Path $TestDrive "偽り.docx"
        $xml = [System.Text.Encoding]::UTF8.GetBytes("<w:document ${wNs}><w:body>$(wPara '本文')</w:body></w:document>")
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        $entryStream = $zip.CreateEntry("word/document.xml", [System.IO.Compression.CompressionLevel]::NoCompression).Open()
        $entryStream.Write($xml, 0, $xml.Length)
        $entryStream.Dispose()
        $zip.Dispose()
        $stream.Dispose()
        # 中央ディレクトリの「展開後の大きさ」（名前の前 46 バイトの見出しの 24 バイト目から 4 バイト）を 10 に書き換える
        $raw = [System.IO.File]::ReadAllBytes($path)
        for ($i = 0; $i -le $raw.Length - 46; $i++) {
            if ($raw[$i] -eq 0x50 -and $raw[$i + 1] -eq 0x4B -and $raw[$i + 2] -eq 0x01 -and $raw[$i + 3] -eq 0x02) {
                [System.Array]::Copy([BitConverter]::GetBytes([uint32]10), 0, $raw, $i + 24, 4)
            }
        }
        [System.IO.File]::WriteAllBytes($path, $raw)
        (invokeNativeRead $path).Reason | Should -Be "size: part"
    }

    It "<kind>: 上限ちょうどの段は同じユニットを返し、上限を超えたら読まずに返して、通しでは PowerShell の読み手と同じ例外にする" -TestCases @(
        @{ kind = "Word の本文" }
        @{ kind = "Word のコメント" }
        @{ kind = "Word のグラフ" }
        @{ kind = "PowerPoint のスライド" }
        @{ kind = "PowerPoint のコメント" }
    ) {
        param ($kind)
        assertSame (newDeepDocument $kind $script:xmlMaxDepth)
        $path = newDeepDocument $kind ($script:xmlMaxDepth + 1)
        (invokeNativeRead $path).Reason | Should -Be "xml depth"
        $expected = readWithPowerShell $path
        $expected.Error | Should -Be ${xmlTooDeepMessage}
        { readDocumentUnits ($kind -like "Word*") $path $null $null } | Should -Throw -ExpectedMessage ${xmlTooDeepMessage}
    }

    It "入れ子の上限が 1 未満の頼みは、引数の誤りにする" {
        $path = Join-Path $TestDrive "上限なし.docx"
        newZip $path @{ "word/document.xml" = "<w:document ${wNs}><w:body>$(wPara '本文')</w:body></w:document>" }
        $saved = $script:xmlMaxDepth
        try {
            $script:xmlMaxDepth = 0
            { invokeNativeRead $path } | Should -Throw -ExpectedMessage "*XML の入れ子の上限は 1 以上です*"
        } finally {
            $script:xmlMaxDepth = $saved
        }
    }

    It "ZIP でないファイル・空のファイルは、読まずに返す（例外にしない）" {
        $text = Join-Path $TestDrive "テキスト.docx"
        [System.IO.File]::WriteAllText($text, "ZIP ではない")
        (invokeNativeRead $text).Done | Should -BeFalse
        $empty = Join-Path $TestDrive "空.pptx"
        [System.IO.File]::WriteAllBytes($empty, [byte[]]@())
        (invokeNativeRead $empty).Done | Should -BeFalse
    }
}
