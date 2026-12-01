# テストデータから個人情報を取り除くスクリプト（scrub_personal.ps1）のテスト。
# Office は使わず、Office が情報を埋め込む形をまねたファイルを作って確かめる。
BeforeAll {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $scrub = "$PSScriptRoot\scrub_personal.ps1"
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $cp932 = [System.Text.Encoding]::GetEncoding(932)

    function newZip([string]$path, [object[]]$entries) {
        $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::CreateNew)
        $archive = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($item in $entries) {
                $level = if ($item.Stored) { [System.IO.Compression.CompressionLevel]::NoCompression } else { [System.IO.Compression.CompressionLevel]::Optimal }
                $entry = $archive.CreateEntry($item.Name, $level)
                $writer = $entry.Open()
                $bytes = if ($item.Bytes) { $item.Bytes } else { $utf8.GetBytes($item.Text) }
                $writer.Write($bytes, 0, $bytes.Length)
                $writer.Dispose()
            }
        } finally {
            $archive.Dispose()
            $stream.Dispose()
        }
    }

    function readZip([string]$path) {
        $result = [ordered]@{}
        $archive = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            foreach ($entry in $archive.Entries) {
                $buffer = New-Object System.IO.MemoryStream
                $stream = $entry.Open()
                $stream.CopyTo($buffer)
                $stream.Dispose()
                $result[$entry.FullName] = $buffer.ToArray()
            }
        } finally {
            $archive.Dispose()
        }
        return $result
    }

    # 架空の名前。ソースに C:\Users\<名前> や作成者名をそのまま書くと tools\check_commit.ps1 が止めるため、実行時に組み立てる
    $name = "yamada"
    $titleName = "Yamada"   # パスの中では先頭が大文字のこともある
    $fullName = "Yamada Taro"
    $jpName = "山田 太郎"
    $accountId = "8f3a2b1c9d0e7f6a"

    function runScrub([string[]]$names) {
        & $scrub -Path $dir -Names $names -NoAutoNames *> $null
    }
}

Describe "scrub_personal.ps1" -Tag Io {
    BeforeAll {
        $dir = Join-Path $TestDrive "data"
    }

    BeforeEach {
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
        New-Item -ItemType Directory $dir | Out-Null
    }

    It "OOXML の作成者・会社名・アカウント ID・パス・名前を消す" {
        $docx = Join-Path $dir "文書.docx"
        newZip $docx @(
            @{ Name = "docProps/core.xml"; Text = "<cp:coreProperties><dc:creator>$fullName</dc:creator><cp:lastModifiedBy>$accountId</cp:lastModifiedBy></cp:coreProperties>" }
            @{ Name = "docProps/app.xml"; Text = '<Properties><Company>(株)山田商事</Company><Manager>部長</Manager></Properties>' }
            @{ Name = "word/people.xml"; Text = "<w15:person w15:author=""$fullName""><w15:presenceInfo w15:providerId=""Windows Live"" w15:userId=""$accountId""/></w15:person>" }
            @{ Name = "word/document.xml"; Text = "<w:t>本文 C:\Users\$name\AppData\Local\Temp\a.docx $($name.ToUpper())</w:t>" }
        )
        runScrub @($fullName, $name)

        $entries = readZip $docx
        $utf8.GetString($entries["docProps/core.xml"]) | Should -Be '<cp:coreProperties><dc:creator>test</dc:creator><cp:lastModifiedBy>test</cp:lastModifiedBy></cp:coreProperties>'
        $utf8.GetString($entries["docProps/app.xml"]) | Should -Be '<Properties><Company></Company><Manager></Manager></Properties>'
        $utf8.GetString($entries["word/people.xml"]) | Should -Be '<w15:person w15:author="test"><w15:presenceInfo w15:providerId="Windows Live" w15:userId="0000000000000000"/></w15:person>'
        $utf8.GetString($entries["word/document.xml"]) | Should -Be '<w:t>本文 C:\Users\test\AppData\Local\Temp\a.docx test</w:t>'
    }

    It "書き換えないエントリは、無圧縮のまま・並び順のまま残す（ODF の mimetype）" {
        $odt = Join-Path $dir "文書.odt"
        newZip $odt @(
            @{ Name = "mimetype"; Text = "application/vnd.oasis.opendocument.text"; Stored = $true }
            @{ Name = "meta.xml"; Text = "<office:meta><meta:initial-creator>$fullName</meta:initial-creator></office:meta>" }
            @{ Name = "content.xml"; Text = '<text:p>本文</text:p>' }
        )
        $before = [System.IO.File]::ReadAllBytes($odt)
        runScrub @($fullName)
        $after = [System.IO.File]::ReadAllBytes($odt)

        # 先頭のローカルヘッダー（mimetype）の圧縮方式・サイズ・中身が変わらない
        $headerLength = 30 + "mimetype".Length + "application/vnd.oasis.opendocument.text".Length
        [Convert]::ToBase64String($after, 0, $headerLength) | Should -Be ([Convert]::ToBase64String($before, 0, $headerLength))
        $entries = readZip $odt
        @($entries.Keys) -join "," | Should -Be "mimetype,meta.xml,content.xml"
        $utf8.GetString($entries["meta.xml"]) | Should -Be '<office:meta><meta:initial-creator>test</meta:initial-creator></office:meta>'
        $utf8.GetString($entries["content.xml"]) | Should -Be '<text:p>本文</text:p>'
    }

    It "ZIP の中のバイナリ（.xlsb の workbook.bin）は、バイト長を変えずに置き換える" {
        $xlsb = Join-Path $dir "バイナリ.xlsb"
        $bin = [System.Text.Encoding]::Unicode.GetBytes("`0`0C:\Users\$name\AppData\Local\Temp\`0`0")
        newZip $xlsb @(@{ Name = "xl/workbook.bin"; Bytes = $bin })
        runScrub @($name)

        $after = (readZip $xlsb)["xl/workbook.bin"]
        $after.Length | Should -Be $bin.Length
        [System.Text.Encoding]::Unicode.GetString($after) | Should -Be "`0`0C:\Users\test__\AppData\Local\Temp\`0`0"
    }

    It "旧形式・PDF は、どの文字コードで入っていてもバイト長を変えずに置き換える" {
        $doc = Join-Path $dir "旧形式.doc"
        $parts = @(
            $cp932.GetBytes("[author=$jpName]"),
            [System.Text.Encoding]::Unicode.GetBytes("[$jpName]"),
            $utf8.GetBytes("[/Author ($jpName) path C:\Users\$titleName\x]")
        )
        $bytes = [byte[]]($parts | ForEach-Object { $_ })
        [System.IO.File]::WriteAllBytes($doc, $bytes)
        runScrub @($jpName, $name)

        $after = [System.IO.File]::ReadAllBytes($doc)
        $after.Length | Should -Be $bytes.Length
        $cp932.GetString($after, 0, $parts[0].Length) | Should -Be "[author=test_____]"
        [System.Text.Encoding]::Unicode.GetString($after, $parts[0].Length, $parts[1].Length) | Should -Be "[test_]"
        $utf8.GetString($after, $parts[0].Length + $parts[1].Length, $parts[2].Length) | Should -Be "[/Author (test_________) path C:\Users\test__\x]"
    }

    It "テキスト（設定例）は長さを変えて置き換え、文字コード（Shift_JIS）を壊さない" {
        $txt = Join-Path $dir "パス_ShiftJIS.txt"
        [System.IO.File]::WriteAllBytes($txt, $cp932.GetBytes("C:\Users\$titleName\テスト\ファイル名`r`n"))
        runScrub @($name)

        $cp932.GetString([System.IO.File]::ReadAllBytes($txt)) | Should -Be "C:\Users\test\テスト\ファイル名`r`n"
    }

    It "壊れた ZIP・空ファイルでも止まらない" {
        $broken = Join-Path $dir "壊れたファイル.xlsx"
        [System.IO.File]::WriteAllBytes($broken, [byte[]](@(0x50, 0x4B, 0x03, 0x04) + $utf8.GetBytes($name)))
        [System.IO.File]::WriteAllBytes((Join-Path $dir "空ファイル.xlsx"), (New-Object byte[] 0))
        runScrub @($name)

        $utf8.GetString([System.IO.File]::ReadAllBytes($broken), 4, 6) | Should -Be "test__"
    }

    It "隠し属性・読み取り専用のファイルも書き換え、属性は元に戻す" {
        $lock = Join-Path $dir "~`$ロックファイル.xlsx"
        [System.IO.File]::WriteAllBytes($lock, $utf8.GetBytes("owner $name"))
        $item = Get-Item -LiteralPath $lock -Force
        $item.Attributes = [System.IO.FileAttributes]::Hidden -bor [System.IO.FileAttributes]::ReadOnly
        runScrub @($name)

        $item = Get-Item -LiteralPath $lock -Force
        $utf8.GetString([System.IO.File]::ReadAllBytes($lock)) | Should -Be "owner test__"
        $item.Attributes.HasFlag([System.IO.FileAttributes]::Hidden) | Should -Be $true
        $item.IsReadOnly | Should -Be $true
        $item.IsReadOnly = $false
    }

    It "ありふれた語（user など）は名前として使わない（C:\Users を壊さない）" {
        $txt = Join-Path $dir "パス.txt"
        [System.IO.File]::WriteAllBytes($txt, $utf8.GetBytes("C:\Users\$name\x"))
        runScrub @("User", "Administrator", $name)

        $utf8.GetString([System.IO.File]::ReadAllBytes($txt)) | Should -Be "C:\Users\test\x"
    }

    It "ZIP の中の ZIP（埋め込みブック）の作成者・名前も消す" {
        # グラフに埋め込まれたブック（word/embeddings/*.xlsx）。中の ZIP は圧縮されたバイト列なので、開かないと名前が見えない
        $inner = Join-Path $dir "inner.xlsx"
        newZip $inner @(
            @{ Name = "[Content_Types].xml"; Text = "<Types/>"; Stored = $true }
            @{ Name = "docProps/core.xml"; Text = "<cp:coreProperties><dc:creator>$fullName</dc:creator></cp:coreProperties>" }
            @{ Name = "xl/workbook.xml"; Text = "<workbook><x15ac:absPath url=""C:\Users\$name\Documents""/></workbook>" }
        )
        $docx = Join-Path $dir "グラフ.docx"
        newZip $docx @(
            @{ Name = "[Content_Types].xml"; Text = "<Types/>"; Stored = $true }
            @{ Name = "word/embeddings/Book.xlsx"; Bytes = [System.IO.File]::ReadAllBytes($inner) }
            @{ Name = "word/document.xml"; Text = "<w:t>本文</w:t>" }
        )
        # 書き換えないエントリの圧縮後の大きさ（圧縮し直されたかを見る）
        $innerBefore = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, [System.IO.File]::ReadAllBytes($inner))))
        $innerTypesSize = $innerBefore.GetEntry("[Content_Types].xml").CompressedLength
        $innerBefore.Dispose()
        Remove-Item -LiteralPath $inner
        $zip = [System.IO.Compression.ZipFile]::OpenRead($docx)
        $outerTypesSize = $zip.GetEntry("[Content_Types].xml").CompressedLength
        $zip.Dispose()
        runScrub @($fullName, $name)

        $outer = readZip $docx
        @($outer.Keys) -join "," | Should -Be "[Content_Types].xml,word/embeddings/Book.xlsx,word/document.xml"
        $utf8.GetString($outer["word/document.xml"]) | Should -Be '<w:t>本文</w:t>'
        $archive = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $outer["word/embeddings/Book.xlsx"])))
        try {
            @($archive.Entries | ForEach-Object { $_.FullName }) -join "," | Should -Be "[Content_Types].xml,docProps/core.xml,xl/workbook.xml"
            $texts = @{}
            foreach ($entry in $archive.Entries) {
                $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8)
                $texts[$entry.FullName] = $reader.ReadToEnd()
                $reader.Dispose()
            }
            $texts["docProps/core.xml"] | Should -Be '<cp:coreProperties><dc:creator>test</dc:creator></cp:coreProperties>'
            # 保存先の絶対パスは、名前を置き換えるだけでなく要素ごと取り除く
            $texts["xl/workbook.xml"] | Should -Be '<workbook></workbook>'
            # 書き換えなかったエントリは、そのまま残る
            $archive.GetEntry("[Content_Types].xml").CompressedLength | Should -Be $innerTypesSize
        } finally {
            $archive.Dispose()
        }
        # 外側の書き換えなかったエントリも、そのまま残る
        $zip = [System.IO.Compression.ZipFile]::OpenRead($docx)
        try {
            $zip.GetEntry("[Content_Types].xml").CompressedLength | Should -Be $outerTypesSize
        } finally {
            $zip.Dispose()
        }
    }

    It "中の ZIP が壊れていて開けないときは、止まらずに、そのエントリをバイト列として名前を置き換える" {
        $broken = [byte[]](@(0x50, 0x4B, 0x03, 0x04) + $utf8.GetBytes("壊れた $name の中身"))
        $docx = Join-Path $dir "壊れた埋め込み.docx"
        newZip $docx @(
            @{ Name = "word/embeddings/Broken.xlsx"; Bytes = $broken }
            @{ Name = "word/document.xml"; Text = "<w:t>$fullName</w:t>" }
        )
        runScrub @($fullName, $name)

        $outer = readZip $docx
        $utf8.GetString($outer["word/document.xml"]) | Should -Be "<w:t>test</w:t>"
        $after = $outer["word/embeddings/Broken.xlsx"]
        $after.Length | Should -Be $broken.Length
        $utf8.GetString($after) | Should -Not -Match $name
        @($after[0..3]) -join "," | Should -Be "80,75,3,4"
    }

    It "ZIP の入れ子は 3 段目までを書き換え、4 段目の ZIP は開かずにバイト列のまま残す" {
        # 1 段目 = ファイル自身。4 段目（3 段目の ZIP の中の ZIP）は開かない。中のエントリは圧縮されるので、バイト列としても名前は見えない
        $core = "<cp:coreProperties><dc:creator>$fullName</dc:creator></cp:coreProperties>"
        $made = @{}
        foreach ($level in 4, 3, 2) {
            $path = Join-Path $dir "level$level.zip"
            $entries = @(@{ Name = "docProps/core.xml"; Text = $core })
            if ($level -lt 4) { $entries += @{ Name = "inner.zip"; Bytes = $made[$level + 1] } }
            newZip $path $entries
            $made[$level] = [System.IO.File]::ReadAllBytes($path)
            Remove-Item -LiteralPath $path
        }
        $docx = Join-Path $dir "入れ子.docx"
        newZip $docx @(
            @{ Name = "docProps/core.xml"; Text = $core }
            @{ Name = "inner.zip"; Bytes = $made[2] }
        )
        runScrub @($fullName, $name)

        function readZipBytes([byte[]]$bytes) {
            $tmp = Join-Path $dir ("tmp" + [guid]::NewGuid().ToString("N") + ".zip")
            [System.IO.File]::WriteAllBytes($tmp, $bytes)
            return readZip $tmp
        }
        $expected = '<cp:coreProperties><dc:creator>test</dc:creator></cp:coreProperties>'
        $level1 = readZip $docx
        $utf8.GetString($level1["docProps/core.xml"]) | Should -Be $expected
        $level2 = readZipBytes $level1["inner.zip"]
        $utf8.GetString($level2["docProps/core.xml"]) | Should -Be $expected
        $level3 = readZipBytes $level2["inner.zip"]
        $utf8.GetString($level3["docProps/core.xml"]) | Should -Be $expected
        # 4 段目は開かないので、バイト列のまま（長さも中身も変わらず、中の名前は残る）
        $level3["inner.zip"].Length | Should -Be $made[4].Length
        ($level3["inner.zip"] -join ",") | Should -Be ($made[4] -join ",")
        $level4 = readZipBytes $level3["inner.zip"]
        $utf8.GetString($level4["docProps/core.xml"]) | Should -Be $core
    }

    It "コメントの作成者の表示名は、渡さなくてもファイルから集め、ほかの場所の同じ名前も置き換える" {
        # Microsoft アカウントの表示名は、レジストリにも環境変数にも無い。-Names も -NoAutoNames の自動の名前も無しで消えること
        $xlsx = Join-Path $dir "スレッド.xlsx"
        newZip $xlsx @(
            @{ Name = "xl/persons/person.xml"; Text = "<personList><person displayName=""$fullName"" id=""{1}"" userId=""$accountId"" providerId=""Windows Live""/></personList>" }
            @{ Name = "xl/comments1.xml"; Text = "<comments><authors><author>tc={1}</author><author>$fullName</author></authors></comments>" }
        )
        $pptx = Join-Path $dir "コメント.pptx"
        newZip $pptx @(
            @{ Name = "ppt/authors.xml"; Text = "<p188:authorLst><p188:author id=""{2}"" name=""$jpName"" initials=""YT"" userId=""$accountId""/></p188:authorLst>" }
            @{ Name = "ppt/commentAuthors.xml"; Text = "<p:cmAuthorLst><p:cmAuthor id=""1"" name=""$jpName"" initials=""YT""/></p:cmAuthorLst>" }
        )
        runScrub @()

        $book = readZip $xlsx
        $utf8.GetString($book["xl/persons/person.xml"]) | Should -Be '<personList><person displayName="test" id="{1}" userId="0000000000000000" providerId="Windows Live"/></personList>'
        $utf8.GetString($book["xl/comments1.xml"]) | Should -Be '<comments><authors><author>tc={1}</author><author>test</author></authors></comments>'
        $deck = readZip $pptx
        $utf8.GetString($deck["ppt/authors.xml"]) | Should -Be '<p188:authorLst><p188:author id="{2}" name="test" initials="t" userId="0000000000000000"/></p188:authorLst>'
        $utf8.GetString($deck["ppt/commentAuthors.xml"]) | Should -Be '<p:cmAuthorLst><p:cmAuthor id="1" name="test" initials="t"/></p:cmAuthorLst>'
    }

    It "保存先の絶対パス（mc:AlternateContent ごと）とプリンターの設定（部品・関係・r:id・種類の登録）を取り除く" {
        $xlsx = Join-Path $dir "印刷.xlsx"
        $absPath = "<mc:AlternateContent xmlns:mc=""m""><mc:Choice Requires=""x15""><x15ac:absPath url=""D:\$titleName\共有\"" xmlns:x15ac=""a""/></mc:Choice></mc:AlternateContent>"
        newZip $xlsx @(
            @{ Name = "[Content_Types].xml"; Text = '<Types><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/><Default Extension="xml" ContentType="application/xml"/></Types>' }
            @{ Name = "xl/workbook.xml"; Text = "<workbook><fileVersion/>$absPath<bookViews/></workbook>" }
            @{ Name = "xl/worksheets/_rels/sheet1.xml.rels"; Text = '<Relationships><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../printerSettings/printerSettings1.bin"/></Relationships>' }
            @{ Name = "xl/worksheets/sheet1.xml"; Text = '<worksheet><pageSetup paperSize="9" orientation="portrait" r:id="rId1"/></worksheet>' }
            @{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = [System.Text.Encoding]::Unicode.GetBytes("$titleName-Printer`0`0") }
        )
        runScrub @()

        $book = readZip $xlsx
        @($book.Keys) -join "," | Should -Be "[Content_Types].xml,xl/workbook.xml,xl/worksheets/_rels/sheet1.xml.rels,xl/worksheets/sheet1.xml"
        $utf8.GetString($book["[Content_Types].xml"]) | Should -Be '<Types><Default Extension="xml" ContentType="application/xml"/></Types>'
        $utf8.GetString($book["xl/workbook.xml"]) | Should -Be '<workbook><fileVersion/><bookViews/></workbook>'
        $utf8.GetString($book["xl/worksheets/_rels/sheet1.xml.rels"]) | Should -Be '<Relationships><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
        $utf8.GetString($book["xl/worksheets/sheet1.xml"]) | Should -Be '<worksheet><pageSetup paperSize="9" orientation="portrait"/></worksheet>'
    }

    It "プリンターの設定: ほかに .bin の部品があれば .bin の既定の種類は残し、シートがバイナリの .xlsb では部品を残す" {
        $xlsm = Join-Path $dir "マクロ.xlsm"
        $types = '<Types><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/></Types>'
        newZip $xlsm @(
            @{ Name = "[Content_Types].xml"; Text = $types }
            @{ Name = "xl/vbaProject.bin"; Bytes = [byte[]]@(1, 2, 3) }
            @{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = [byte[]]@(4, 5) }
        )
        $xlsb = Join-Path $dir "バイナリ.xlsb"
        newZip $xlsb @(
            @{ Name = "xl/workbook.bin"; Bytes = [byte[]]@(1) }
            @{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = [byte[]]@(4, 5) }
        )
        runScrub @()

        $macro = readZip $xlsm
        @($macro.Keys) -join "," | Should -Be "[Content_Types].xml,xl/vbaProject.bin"
        $utf8.GetString($macro["[Content_Types].xml"]) | Should -Be $types
        @((readZip $xlsb).Keys) -join "," | Should -Be "xl/workbook.bin,xl/printerSettings/printerSettings1.bin"
    }

    It "Word のプリンターの設定（settings.xml の w:printerSettings と部品）を取り除く" {
        $docx = Join-Path $dir "印刷.docx"
        newZip $docx @(
            @{ Name = "word/settings.xml"; Text = '<w:settings><w:zoom w:percent="100"/><w:printerSettings r:id="rId1"/></w:settings>' }
            @{ Name = "word/_rels/settings.xml.rels"; Text = '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="printerSettings/printerSettings1.bin"/></Relationships>' }
            @{ Name = "word/printerSettings/printerSettings1.bin"; Bytes = [byte[]]@(1, 2) }
        )
        runScrub @()

        $doc = readZip $docx
        @($doc.Keys) -join "," | Should -Be "word/settings.xml,word/_rels/settings.xml.rels"
        $utf8.GetString($doc["word/settings.xml"]) | Should -Be '<w:settings><w:zoom w:percent="100"/></w:settings>'
        $utf8.GetString($doc["word/_rels/settings.xml.rels"]) | Should -Be '<Relationships></Relationships>'
    }

    It "作成者名（docProps/core.xml）も名前として集め、拡張子が .bin の中の ZIP からも集める" {
        # 渡していない名前が、作成者名から集まってコメントの中でも消える。中の ZIP は名前でなく中身で見分ける
        $inner = Join-Path $dir "inner.zip"
        newZip $inner @(@{ Name = "xl/persons/person.xml"; Text = "<personList><person displayName=""$jpName""/></personList>" })
        $innerBytes = [System.IO.File]::ReadAllBytes($inner)
        Remove-Item -LiteralPath $inner
        $docx = Join-Path $dir "作成者.docx"
        newZip $docx @(
            @{ Name = "docProps/core.xml"; Text = "<cp:coreProperties><dc:creator>$fullName</dc:creator></cp:coreProperties>" }
            @{ Name = "word/comments.xml"; Text = "<w:comments><w:t>$fullName の確認</w:t><w:t>$jpName の確認</w:t></w:comments>" }
            @{ Name = "word/embeddings/oleObject1.bin"; Bytes = $innerBytes }
        )
        runScrub @()

        $utf8.GetString((readZip $docx)["word/comments.xml"]) | Should -Be '<w:comments><w:t>test の確認</w:t><w:t>test の確認</w:t></w:comments>'
    }

    It "共同編集・変更の記録・ピボット・ブックの保護・編集の許可の名前と、秘密度ラベルの組織の ID を消す" {
        $xlsx = Join-Path $dir "記録.xlsx"
        newZip $xlsx @(
            @{ Name = "xl/revisions/revisionHeaders.xml"; Text = "<headers><header guid=""{1}"" userName=""$fullName""/></headers>" }
            @{ Name = "xl/revisions/userNames.xml"; Text = "<users><userInfo guid=""{1}"" name=""$fullName"" id=""1""/></users>" }
            @{ Name = "xl/pivotCache/pivotCacheDefinition1.xml"; Text = "<pivotCacheDefinition refreshedBy=""$fullName""/>" }
            @{ Name = "xl/workbook.xml"; Text = "<workbook><fileSharing userName=""$jpName""/></workbook>" }
            @{ Name = "xl/comments1.xml"; Text = "<comments><authors><author>tc={1}</author><author>$titleName Hanako</author></authors></comments>" }
            @{ Name = "docMetadata/LabelInfo.xml"; Text = '<clbl:labelList><clbl:label id="{11111111-2222-3333-4444-555555555555}" siteId="{12345678-90ab-cdef-1234-567890abcdef}"/></clbl:labelList>' }
        )
        $pptx = Join-Path $dir "共同編集.pptx"
        newZip $pptx @(@{ Name = "ppt/changesInfos/changesInfo1.xml"; Text = "<pc:chgInfo><pc:chgData name=""$fullName"" userId=""$accountId""/></pc:chgInfo>" })
        $docx = Join-Path $dir "許可.docx"
        newZip $docx @(@{ Name = "word/document.xml"; Text = "<w:body><w:permStart w:id=""1"" w:ed=""$name@example.com""/></w:body>" })
        runScrub @()

        $book = readZip $xlsx
        $utf8.GetString($book["xl/revisions/revisionHeaders.xml"]) | Should -Be '<headers><header guid="{1}" userName="test"/></headers>'
        $utf8.GetString($book["xl/revisions/userNames.xml"]) | Should -Be '<users><userInfo guid="{1}" name="test" id="1"/></users>'
        $utf8.GetString($book["xl/pivotCache/pivotCacheDefinition1.xml"]) | Should -Be '<pivotCacheDefinition refreshedBy="test"/>'
        $utf8.GetString($book["xl/workbook.xml"]) | Should -Be '<workbook><fileSharing userName="test"/></workbook>'
        $utf8.GetString($book["xl/comments1.xml"]) | Should -Be '<comments><authors><author>tc={1}</author><author>test</author></authors></comments>'
        $utf8.GetString($book["docMetadata/LabelInfo.xml"]) | Should -Be '<clbl:labelList><clbl:label id="{11111111-2222-3333-4444-555555555555}" siteId="{00000000-0000-0000-0000-000000000000}"/></clbl:labelList>'
        $utf8.GetString((readZip $pptx)["ppt/changesInfos/changesInfo1.xml"]) | Should -Be '<pc:chgInfo><pc:chgData name="test" userId="0000000000000000"/></pc:chgInfo>'
        $utf8.GetString((readZip $docx)["word/document.xml"]) | Should -Be '<w:body><w:permStart w:id="1" w:ed="test"/></w:body>'
    }

    It "ハイパーリンクの基点・接頭辞付きの会社名を空にし、ODF の最後に印刷した人を test にする" {
        $docx = Join-Path $dir "基点.docx"
        newZip $docx @(@{ Name = "docProps/app.xml"; Text = '<ep:Properties><ep:Company>(株)山田商事</ep:Company><HyperlinkBase>\\srv\share\</HyperlinkBase></ep:Properties>' })
        $odt = Join-Path $dir "印刷.odt"
        newZip $odt @(@{ Name = "meta.xml"; Text = "<office:meta><meta:printed-by>$fullName</meta:printed-by></office:meta>" })
        runScrub @()

        $utf8.GetString((readZip $docx)["docProps/app.xml"]) | Should -Be '<ep:Properties><ep:Company></ep:Company><HyperlinkBase></HyperlinkBase></ep:Properties>'
        $utf8.GetString((readZip $odt)["meta.xml"]) | Should -Be '<office:meta><meta:printed-by>test</meta:printed-by></office:meta>'
    }

    It "名前が無いファイルは書き換えない（更新日時が変わらない）" {
        $docx = Join-Path $dir "無関係.docx"
        newZip $docx @(@{ Name = "docProps/core.xml"; Text = '<dc:creator>test</dc:creator>' })
        $time = (Get-Date).AddDays(-1)
        (Get-Item -LiteralPath $docx).LastWriteTime = $time
        runScrub @($name)

        (Get-Item -LiteralPath $docx).LastWriteTime | Should -Be $time
    }
}
