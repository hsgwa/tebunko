# 公開してよい内容かを確かめるスクリプト（tools\check_commit.ps1）のテスト。
# 一時の git リポジトリに check_commit.ps1 を写し、ステージした Office ファイルを調べさせる。
# check_commit.ps1 が頼るのは、自分の 1 つ上のフォルダ（調べるリポジトリ）と git と、同じフォルダの cp932.ps1 だけ
BeforeAll {
    . "$PSScriptRoot\..\helpers\git_repo.ps1"
    Add-Type -AssemblyName System.IO.Compression
    $script:savedGitEnv = clearGitEnv
    $utf8 = New-Object System.Text.UTF8Encoding($false)

    # ZIP のバイト列を作る。entries は名前と中身（文字列かバイト列）の組
    function newZipBytes([object[]]$entries) {
        $stream = New-Object System.IO.MemoryStream
        $archive = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($item in $entries) {
                $bytes = if ($item.Bytes) { $item.Bytes } else { $utf8.GetBytes($item.Text) }
                $level = if ($item.Stored) { [System.IO.Compression.CompressionLevel]::NoCompression } else { [System.IO.Compression.CompressionLevel]::Optimal }
                $writer = $archive.CreateEntry($item.Name, $level).Open()
                $writer.Write($bytes, 0, $bytes.Length)
                $writer.Dispose()
            }
        } finally {
            $archive.Dispose()
        }
        return , $stream.ToArray()
    }

    # 一時のリポジトリの tools\ に、check_commit.ps1 と、それが読み込む cp932.ps1 を写す
    function copyCheckTools([string]$repo) {
        foreach ($name in @("check_commit.ps1", "cp932.ps1")) {
            Copy-Item -LiteralPath "$PSScriptRoot\..\..\tools\$name" -Destination (Join-Path $repo "tools\$name")
        }
    }

    # 一時のリポジトリに、埋め込みブックを持つ docx を 1 つだけステージして check_commit.ps1 -Staged を流す。終了コードと出力を返す
    function checkEmbedded([byte[]]$inner) {
        $repo = Join-Path $TestDrive "repo"
        if (Test-Path -LiteralPath $repo) { Remove-Item -LiteralPath $repo -Recurse -Force }
        initTestRepo $repo $TestDrive
        New-Item -ItemType Directory (Join-Path $repo "tools") | Out-Null
        copyCheckTools $repo
        git -C $repo config user.email "1+test@users.noreply.github.com"
        git -C $repo config user.name "test"
        $docx = newZipBytes @(
            @{ Name = "docProps/core.xml"; Text = "<cp:coreProperties><dc:creator>test</dc:creator></cp:coreProperties>" }
            @{ Name = "word/embeddings/Book.xlsx"; Bytes = $inner }
        )
        [System.IO.File]::WriteAllBytes((Join-Path $repo "グラフ.docx"), $docx)
        git -C $repo add "グラフ.docx"
        $out = & (Join-Path $repo "tools\check_commit.ps1") -Staged *>&1 | Out-String
        return @{ Code = $LASTEXITCODE; Out = $out }
    }

    # 一時のリポジトリに、entries の部品を持つブックを 1 つだけステージして check_commit.ps1 -Staged を流す。終了コードと出力を返す
    function checkBook([object[]]$entries) {
        $repo = Join-Path $TestDrive "repo"
        if (Test-Path -LiteralPath $repo) { Remove-Item -LiteralPath $repo -Recurse -Force }
        initTestRepo $repo $TestDrive
        New-Item -ItemType Directory (Join-Path $repo "tools") | Out-Null
        copyCheckTools $repo
        git -C $repo config user.email "1+test@users.noreply.github.com"
        git -C $repo config user.name "test"
        [System.IO.File]::WriteAllBytes((Join-Path $repo "ブック.xlsx"), (newZipBytes $entries))
        git -C $repo add "ブック.xlsx"
        $out = & (Join-Path $repo "tools\check_commit.ps1") -Staged *>&1 | Out-String
        return @{ Code = $LASTEXITCODE; Out = $out }
    }

    # 複合ドキュメント（CFB）のバイト列を作る。streams は名前とバイト列の組（3 つまで）。どのストリームも 4096 バイトに埋め、
    # ミニストリームを使わない形にする（セクター 0 = FAT、1 = ディレクトリ、2 から = ストリーム）
    function newCfbBytes([object[]]$streams) {
        $sector = 512
        $data = New-Object System.IO.MemoryStream
        $header = New-Object byte[] 512
        [Array]::Copy([byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1), $header, 8)
        $put = { param ([byte[]]$target, [int]$offset, [uint32]$value) [Array]::Copy([BitConverter]::GetBytes($value), 0, $target, $offset, 4) }
        [Array]::Copy([BitConverter]::GetBytes([uint16]0x3E), 0, $header, 24, 2)
        [Array]::Copy([BitConverter]::GetBytes([uint16]3), 0, $header, 26, 2)
        [Array]::Copy([BitConverter]::GetBytes([uint16]0xFFFE), 0, $header, 28, 2)
        [Array]::Copy([BitConverter]::GetBytes([uint16]9), 0, $header, 30, 2)
        [Array]::Copy([BitConverter]::GetBytes([uint16]6), 0, $header, 32, 2)
        & $put $header 44 1; & $put $header 48 1; & $put $header 56 4096
        & $put $header 60 0xFFFFFFFEL; & $put $header 68 0xFFFFFFFEL
        for ($i = 0; $i -lt 109; $i++) { & $put $header (76 + $i * 4) $(if ($i -eq 0) { 0 } else { 0xFFFFFFFFL }) }
        $fat = New-Object byte[] $sector
        for ($i = 0; $i -lt 128; $i++) { & $put $fat ($i * 4) 0xFFFFFFFFL }
        & $put $fat 0 0xFFFFFFFDL; & $put $fat 4 0xFFFFFFFEL
        $directory = New-Object byte[] $sector
        $entry = {
            param ([int]$index, [string]$name, [byte]$type, [uint32]$start, [uint32]$size)
            $nameBytes = [System.Text.Encoding]::Unicode.GetBytes($name + [char]0)
            [Array]::Copy($nameBytes, 0, $directory, $index * 128, $nameBytes.Length)
            [Array]::Copy([BitConverter]::GetBytes([uint16]$nameBytes.Length), 0, $directory, $index * 128 + 64, 2)
            $directory[$index * 128 + 66] = $type
            foreach ($o in 68, 72, 76) { & $put $directory ($index * 128 + $o) 0xFFFFFFFFL }
            & $put $directory ($index * 128 + 116) $start; & $put $directory ($index * 128 + 120) $size
        }
        & $entry 0 "Root Entry" 5 0xFFFFFFFEL 0
        $next = 2
        $bodies = New-Object System.IO.MemoryStream
        for ($s = 0; $s -lt $streams.Count; $s++) {
            $body = New-Object byte[] 4096
            [Array]::Copy($streams[$s].Bytes, $body, $streams[$s].Bytes.Length)
            & $entry ($s + 1) $streams[$s].Name 2 $next 4096
            for ($k = 0; $k -lt 8; $k++) { & $put $fat (($next + $k) * 4) $(if ($k -eq 7) { 0xFFFFFFFEL } else { $next + $k + 1 }) }
            $next += 8
            $bodies.Write($body, 0, $body.Length)
        }
        foreach ($part in @($header, $fat, $directory, $bodies.ToArray())) { $data.Write($part, 0, $part.Length) }
        return , $data.ToArray()
    }

    # 一時のリポジトリに 1 つのファイルを置いて check_commit.ps1 を流す。-Full ならコミットしてから全部を調べ、そうでなければステージして -Staged。
    # -Verified を渡すと、写した check_commit.ps1 の「確かめて通す」一覧に、そのファイルの blob を足す
    function checkFile([string]$name, [byte[]]$bytes, [switch]$Full, [switch]$Verified) {
        $repo = Join-Path $TestDrive "repo"
        if (Test-Path -LiteralPath $repo) { Remove-Item -LiteralPath $repo -Recurse -Force }
        initTestRepo $repo $TestDrive
        New-Item -ItemType Directory (Join-Path $repo "tools") | Out-Null
        git -C $repo config user.email "1+test@users.noreply.github.com"
        git -C $repo config user.name "test"
        New-Item -ItemType Directory -Force (Split-Path (Join-Path $repo $name)) | Out-Null
        [System.IO.File]::WriteAllBytes((Join-Path $repo $name), $bytes)
        $script = [System.IO.File]::ReadAllText("$PSScriptRoot\..\..\tools\check_commit.ps1")
        if ($Verified) {
            $sha = (git -C $repo hash-object (Join-Path $repo $name)).Trim()
            $script = $script.Replace('$verifiedEncryptedBlobs = @{', "`$verifiedEncryptedBlobs = @{`r`n    ""$sha"" = ""$name""")
        }
        copyCheckTools $repo
        [System.IO.File]::WriteAllText((Join-Path $repo "tools\check_commit.ps1"), $script, (New-Object System.Text.UTF8Encoding($true)))
        git -C $repo add $name
        if ($Full) {
            git -C $repo commit -q -m "test: x" 2>$null | Out-Null
            $out = & (Join-Path $repo "tools\check_commit.ps1") *>&1 | Out-String
        } else {
            $out = & (Join-Path $repo "tools\check_commit.ps1") -Staged *>&1 | Out-String
        }
        return @{ Code = $LASTEXITCODE; Out = $out }
    }

    # 埋め込みブック（xlsx）のバイト列。作成者名を引数で変える。名前は実行時に組み立てる（ソースに書くと自分自身が止まる）
    function newBook([string]$creator) {
        return , (newZipBytes @(
                @{ Name = "docProps/core.xml"; Text = "<cp:coreProperties><dc:creator>$creator</dc:creator></cp:coreProperties>" }
                @{ Name = "xl/workbook.xml"; Text = "<workbook/>" }
            ))
    }
}

AfterAll {
    restoreGitEnv $script:savedGitEnv
}

Describe "check_commit.ps1 の findInZip（ZIP の中の ZIP）" -Tag Io {
    It "ZIP の中の ZIP の作成者名を見つける" {
        # 埋め込みブックの作成者だけに名前がある（外側の core.xml は test）。中の ZIP は圧縮されたバイト列なので、開かないと見えない
        $result = checkEmbedded (newBook ("Yamada" + " Taro"))
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("グラフ.docx: word/embeddings/Book.xlsx の docProps/core.xml の 作成者名:"))

        # 作成者が test なら通る
        (checkEmbedded (newBook "test")).Code | Should -Be 0
    }

    It "Office の部品の中の、コメントの作成者の表示名・保存先のパス・外部を指す関係・プリンター名を止める: <label>" -TestCases @(
        # 名前・サーバー名は実行時に組み立てる（ソースに書くと自分自身が止まる）
        @{ label = "スレッドのコメントの作成者"; part = "xl/persons/person.xml"; text = '<personList><person displayName="{0}" id="{{1}}"/></personList>'; expected = "作成者・利用者の名前" }
        @{ label = "Word の people.xml"; part = "word/people.xml"; text = '<w15:person w15:author="{0}"/>'; expected = "作成者・利用者の名前" }
        @{ label = "Word のコメント"; part = "word/comments.xml"; text = '<w:comment w:id="0" w:author="{0}"/>'; expected = "作成者・利用者の名前" }
        @{ label = "PowerPoint の authors.xml"; part = "ppt/authors.xml"; text = '<p188:author id="{{2}}" name="{0}" initials="YT"/>'; expected = "作成者・利用者の名前" }
        @{ label = "PowerPoint の作成者の頭文字"; part = "ppt/authors.xml"; text = '<p188:author id="{{2}}" name="test" initials="{0}"/>'; expected = "作成者の頭文字" }
        @{ label = "PowerPoint の共同編集の記録"; part = "ppt/changesInfos/changesInfo1.xml"; text = '<pc:chgInfo><pc:chgData name="{0}" userId="0"/></pc:chgInfo>'; expected = "作成者・利用者の名前" }
        @{ label = "Excel のコメントの作成者"; part = "xl/comments1.xml"; text = '<comments><authors><author>tc={{1}}</author><author>{0}</author></authors></comments>'; expected = "コメントの作成者" }
        @{ label = "ピボットの更新者"; part = "xl/pivotCache/pivotCacheDefinition1.xml"; text = '<pivotCacheDefinition refreshedBy="{0}"/>'; expected = "作成者・利用者の名前" }
        @{ label = "ブックの保護の利用者"; part = "xl/workbook.xml"; text = '<workbook><fileSharing readOnlyRecommended="1" userName="{0}"/></workbook>'; expected = "作成者・利用者の名前" }
        @{ label = "会社名"; part = "docProps/app.xml"; text = '<Properties><Company>{0} 商事</Company></Properties>'; expected = "会社・管理者・ハイパーリンクの基点" }
        @{ label = "管理者"; part = "docProps/app.xml"; text = '<Properties><Manager>{0}</Manager></Properties>'; expected = "会社・管理者・ハイパーリンクの基点" }
        @{ label = "外部データの接続（中身を問わない）"; part = "xl/connections.xml"; text = '<connections><connection id="1" name="{0}" type="1"/></connections>'; expected = "外部データの接続" }
        @{ label = "知らないスキームの外部の関係"; part = "word/_rels/document.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="onenote:{0}" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
        @{ label = "一重引用符と = の前後の空白"; part = "word/_rels/document.xml.rels"; text = "<Relationships><Relationship Id='rId1' Target = 'https://{0}.co.jp/a' TargetMode = 'External'/></Relationships>"; expected = "外部を指す関係" }
        @{ label = "一重引用符の表示名"; part = "xl/persons/person.xml"; text = "<personList><person id='1' displayName = '{0}'/></personList>"; expected = "作成者・利用者の名前" }
        @{ label = "秘密度ラベルの組織の ID"; part = "docMetadata/LabelInfo.xml"; text = '<clbl:labelList><clbl:label id="{{11111111-2222-3333-4444-555555555555}}" enabled="1" siteId="{{12345678-90ab-cdef-1234-567890abcdef}}"/></clbl:labelList>'; expected = "秘密度ラベルの組織の ID" }
        @{ label = "編集の許可の利用者"; part = "word/document.xml"; text = '<w:body><w:permStart w:id="1" w:ed="{0}"/></w:body>'; expected = "作成者・利用者の名前" }
        @{ label = "接頭辞付きの person の表示名"; part = "xl/persons/person.xml"; text = '<x18tc:personList><x18tc:person displayName="{0}" id="{{1}}"/></x18tc:personList>'; expected = "作成者・利用者の名前" }
        @{ label = "変更の記録の利用者"; part = "xl/revisions/revisionHeaders.xml"; text = '<headers><header guid="{{1}}" dateTime="2026-01-01T00:00:00" userName="{0}"/></headers>'; expected = "作成者・利用者の名前" }
        @{ label = "変更の記録の利用者の一覧"; part = "xl/revisions/userNames.xml"; text = '<users><userInfo guid="{{1}}" name="{0}" id="1"/></users>'; expected = "作成者・利用者の名前" }
        @{ label = "ユーザー設定のプロパティ"; part = "docProps/custom.xml"; text = '<Properties><property name="担当" pid="2"><vt:lpwstr>{0}</vt:lpwstr></property></Properties>'; expected = "ユーザー設定のプロパティ" }
        @{ label = "ユーザー設定のプロパティの名前だけ"; part = "docProps/custom.xml"; text = '<Properties><property name="{0}" pid="2"><vt:bool>true</vt:bool></property></Properties>'; expected = "ユーザー設定のプロパティ" }
        @{ label = "ハイパーリンクの基点"; part = "docProps/app.xml"; text = '<Properties><HyperlinkBase>\\{0}-srv\share\</HyperlinkBase></Properties>'; expected = "会社・管理者・ハイパーリンクの基点" }
        @{ label = "接頭辞付きの会社名"; part = "docProps/app.xml"; text = '<ep:Properties><ep:Company>{0} 商事</ep:Company></ep:Properties>'; expected = "会社・管理者・ハイパーリンクの基点" }
        @{ label = "接頭辞付きのコメントの作成者"; part = "xl/comments1.xml"; text = '<x:comments><x:authors><x:author>{0}</x:author></x:authors></x:comments>'; expected = "コメントの作成者" }
        @{ label = "値に > を含む属性の後の表示名"; part = "xl/persons/person.xml"; text = '<personList><person id="a>b" displayName="{0}"/></personList>'; expected = "作成者・利用者の名前" }
        @{ label = "@ の無い mailto"; part = "word/_rels/document.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="mailto:{0}" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
        @{ label = "ODF の最後に印刷した人"; part = "meta.xml"; text = '<office:meta><meta:printed-by>{0}</meta:printed-by></office:meta>'; expected = "最後に印刷した人" }
        @{ label = "C:\Users の外の absPath"; part = "xl/workbook.xml"; text = '<workbook><x15ac:absPath url="D:\{0}\共有\"/></workbook>'; expected = "保存先の絶対パス" }
        @{ label = "共有フォルダを指す外部の関係"; part = "xl/externalLinks/_rels/externalLink1.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="file:///\\{0}-srv\share\a.xlsx" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
        @{ label = "例示用でない URL"; part = "xl/worksheets/_rels/sheet1.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="https://{0}.co.jp/a" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
    ) {
        $result = checkBook @(@{ Name = $part; Text = ($text -f ("Yamada" + "Taro")) })
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("ブック.xlsx: $part の $expected"))
    }

    It "UTF-16 で書いた部品の名前も止める" {
        $result = checkBook @(@{ Name = "xl/persons/person.xml"; Bytes = [byte[]](@(0xFF, 0xFE) + [System.Text.Encoding]::Unicode.GetBytes("<personList><person displayName=""$("Yamada" + "Taro")""/></personList>")) })
        $result.Code | Should -Be 1
        $result.Out | Should -Match "作成者・利用者の名前"
    }

    It "関係が指すプリンターの設定は、部品の名前が printerSettings でなくても調べる" {
        $device = [System.Text.Encoding]::Unicode.GetBytes(("Yamada" + "-Printer") + "`0`0`0`0")
        $result = checkBook @(
            @{ Name = "xl/worksheets/_rels/sheet1.xml.rels"; Text = '<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings" Target="../custom/setting1.bin"/></Relationships>' }
            @{ Name = "xl/custom/setting1.bin"; Bytes = $device }
        )
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("xl/custom/setting1.bin の プリンター名"))
    }

    It "文書の中の場所（#bookmark）と相対パスを指す関係は通す" {
        $result = checkBook @(@{ Name = "word/_rels/document.xml.rels"; Text = '<Relationships><Relationship Id="rId1" Target="#見出し1" TargetMode="External"/><Relationship Id="rId2" Target="資料/a.xlsx" TargetMode="External"/><Relationship Id="rId3" Target="..\資料\b.docx" TargetMode="External"/></Relationships>' })
        $result.Out | Should -Match "問題なし"
        $result.Code | Should -Be 0
    }

    It "プリンターの設定は、どの PC にもあるプリンター名なら通し、ほかの名前なら止める" {
        $device = { param ([string]$name) [System.Text.Encoding]::Unicode.GetBytes($name + "`0`0`0`0") }
        (checkBook @(@{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = (& $device "Microsoft Print to PDF") })).Code | Should -Be 0
        $result = checkBook @(@{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = (& $device ("Yamada" + "-Printer")) })
        $result.Code | Should -Be 1
        $result.Out | Should -Match "プリンター名"
    }

    It "test の作成者・C:\Users\test の absPath・例示用のドメインと相対パスと test の下を指す外部の関係は通す" {
        $result = checkBook @(
            @{ Name = "xl/persons/person.xml"; Text = '<personList><person displayName="test" id="{1}" userId="0000"/></personList>' }
            @{ Name = "xl/comments1.xml"; Text = '<comments><authors><author>tc={1}</author><author>test</author></authors></comments>' }
            @{ Name = "xl/workbook.xml"; Text = '<workbook><x15ac:absPath url="C:\Users\test\Documents\"/></workbook>' }
            @{ Name = "xl/worksheets/_rels/sheet1.xml.rels"; Text = '<Relationships><Relationship Id="rId1" Target="https://example.com/a" TargetMode="External"/><Relationship Id="rId2" Target="../../Documents/a.xlsx" TargetMode="External"/><Relationship Id="rId3" Target="file:///C:\Users\test\a.xlsx" TargetMode="External"/><Relationship Id="rId4" Target="/Users/test/a.xlsx" TargetMode="External"/></Relationships>' }
        )
        $result.Out | Should -Match "問題なし"
        $result.Code | Should -Be 0
    }

    It "暗号化されていて中を調べられない Office ファイルを止める: <label>" -TestCases @(
        @{ label = "パスワード付きの新形式"; name = "a.xlsx"; streams = @(@{ Name = "EncryptionInfo"; Bytes = [byte[]]@(4, 0, 4, 0) }, @{ Name = "EncryptedPackage"; Bytes = [byte[]]@(1, 2, 3) }); expected = "EncryptedPackage" }
        @{ label = "パスワード付きの .doc"; name = "a.doc"; streams = @(@{ Name = "WordDocument"; Bytes = [byte[]]@(0xEC, 0xA5, 0xC1, 0, 0, 0, 0, 0, 0, 0, 0x00, 0x01) }); expected = "fEncrypted" }
        @{ label = "パスワード付きの .xls"; name = "a.xls"; streams = @(@{ Name = "Workbook"; Bytes = [byte[]]@(0x09, 0x08, 2, 0, 0, 6, 0x2F, 0, 2, 0, 0, 0) }); expected = "FILEPASS" }
        @{ label = "パスワード付きの .ppt"; name = "a.ppt"; streams = @(@{ Name = "Current User"; Bytes = [byte[]]@(0, 0, 0xF6, 0x0F, 0x14, 0, 0, 0, 0x14, 0, 0, 0, 0xDF, 0xC4, 0xD1, 0xF3) }); expected = "Current User" }
    ) {
        $result = checkFile $name (newCfbBytes $streams)
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape($expected))
    }

    It "暗号化されていない旧形式は通す" {
        $plain = newCfbBytes @(
            @{ Name = "WordDocument"; Bytes = [byte[]]@(0xEC, 0xA5, 0xC1, 0, 0, 0, 0, 0, 0, 0, 0x00, 0x00) }
            @{ Name = "Workbook"; Bytes = [byte[]]@(0x09, 0x08, 2, 0, 0, 6, 0x0A, 0, 0, 0) }
            @{ Name = "Current User"; Bytes = [byte[]]@(0, 0, 0xF6, 0x0F, 0x14, 0, 0, 0, 0x14, 0, 0, 0, 0x5F, 0xC0, 0x91, 0xE3) }
        )
        (checkFile "a.doc" $plain).Code | Should -Be 0
    }

    It "確かめて通す一覧の blob は、コミットの前の検査でも全部の検査でも通し、一覧に無ければどちらでも止める" {
        $encrypted = newCfbBytes @(@{ Name = "EncryptedPackage"; Bytes = [byte[]]@(1) })
        (checkFile "a.docx" $encrypted -Verified).Code | Should -Be 0
        (checkFile "a.docx" $encrypted -Full -Verified).Code | Should -Be 0
        (checkFile "a.docx" $encrypted -Full).Code | Should -Be 1
    }

    It "暗号化を止める: <label>" -TestCases @(
        @{ label = "暗号化された PDF"; name = "a.pdf"; kind = "pdf"; expected = "暗号化された PDF" }
        @{ label = "暗号化された ODF"; name = "a.odt"; kind = "odf"; expected = "暗号化された ODF" }
        @{ label = "壊れていて読めない複合ドキュメント"; name = "a.doc"; kind = "brokencfb"; expected = "壊れていて読めない複合ドキュメント" }
        @{ label = "ZIP の中の暗号化された複合ドキュメント"; name = "a.docx"; kind = "inner"; expected = "word/embeddings/oleObject1.bin の パスワード付きの新形式" }
        @{ label = "プリンターの設定の場所に置いた暗号化された複合ドキュメント"; name = "a.xlsx"; kind = "printer"; expected = "xl/printerSettings/printerSettings1.bin の パスワード付きの新形式" }
        @{ label = "先頭が %PDF- でない暗号化された PDF"; name = "a.pdf"; kind = "pdfprefix"; expected = "暗号化された PDF" }
        @{ label = "BOM の後の %PDF- の暗号化された PDF"; name = "a.pdf"; kind = "pdfbom"; expected = "暗号化された PDF" }
        @{ label = "NUL の後の %PDF- の暗号化された PDF"; name = "a.pdf"; kind = "pdfnul"; expected = "暗号化された PDF" }
        @{ label = "CR だけの改行の後の %PDF- の暗号化された PDF"; name = "a.pdf"; kind = "pdfcr"; expected = "暗号化された PDF" }
        @{ label = "4 段目の ZIP"; name = "a.docx"; kind = "deep"; expected = "ZIP の入れ子が深すぎて" }
    ) {
        $bytes = switch ($kind) {
            "pdf" { [System.Text.Encoding]::ASCII.GetBytes("%PDF-1.7`r`n1 0 obj << >> endobj`r`ntrailer << /Root 1 0 R /Encrypt 2 0 R >>`r`n%%EOF") }
            "odf" { newZipBytes @(@{ Name = "mimetype"; Text = "application/vnd.oasis.opendocument.text" }, @{ Name = "META-INF/manifest.xml"; Text = '<manifest:manifest><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data manifest:checksum-type="SHA1"/></manifest:file-entry></manifest:manifest>' }) }
            "brokencfb" { [byte[]](@(0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + (New-Object byte[] 600)) }
            "printer" { newZipBytes @(@{ Name = "xl/workbook.xml"; Text = "<workbook/>" }, @{ Name = "xl/printerSettings/printerSettings1.bin"; Bytes = (newCfbBytes @(@{ Name = "EncryptedPackage"; Bytes = [byte[]]@(1) })) }) }
            "pdfbom" { [byte[]](@(0xEF, 0xBB, 0xBF) + [System.Text.Encoding]::ASCII.GetBytes("%PDF-1.7`r`ntrailer << /Encrypt 2 0 R >>`r`n%%EOF")) }
            "pdfnul" { [byte[]](@(0, 0, 0, 0) + [System.Text.Encoding]::ASCII.GetBytes("%PDF-1.7`r`ntrailer << /Encrypt 2 0 R >>`r`n%%EOF")) }
            "pdfcr" { [System.Text.Encoding]::ASCII.GetBytes("junk`r%PDF-1.7`rtrailer << /Encrypt 2 0 R >>`r%%EOF") }
            "pdfprefix" { [System.Text.Encoding]::ASCII.GetBytes("junk`r`n%PDF-1.7`r`ntrailer << /Root 1 0 R /Encrypt 2 0 R >>`r`n%%EOF") }
            "deep" {
                $level4 = newZipBytes @(@{ Name = "a.xml"; Text = "<a/>" })
                $level3 = newZipBytes @(@{ Name = "inner.xlsx"; Bytes = $level4 })
                $level2 = newZipBytes @(@{ Name = "inner.xlsx"; Bytes = $level3 })
                newZipBytes @(@{ Name = "word/embeddings/a.xlsx"; Bytes = $level2 })
            }
            "inner" { newZipBytes @(@{ Name = "word/document.xml"; Text = "<w:t>本文</w:t>" }, @{ Name = "word/embeddings/oleObject1.bin"; Bytes = (newCfbBytes @(@{ Name = "EncryptedPackage"; Bytes = [byte[]]@(1) })) }) }
        }
        $result = checkFile $name $bytes
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape($expected))
    }

    It "%PDF- と /Encrypt を書いたテキスト（スクリプト）は、PDF とみなさずに通す" {
        $script = [System.Text.Encoding]::UTF8.GetBytes("# PDF を作る`r`n`$head = ""%PDF-1.7""`r`n`$trailer = ""trailer << /Encrypt 2 0 R >>""`r`n")
        (checkFile "pdf_helper.ps1" ([byte[]](@(0xEF, 0xBB, 0xBF) + $script))).Code | Should -Be 0
    }

    It "先頭の 1024 バイトに %PDF- が見える暗号化された ODF も、ODF として調べる" {
        # 無圧縮のエントリの中身は、ZIP のバイト列にそのまま出る（PDF の見分けを先にすると、PDF とみなして素通りする）
        $odf = newZipBytes @(
            @{ Name = "mimetype"; Text = "`n%PDF-1.7`n"; Stored = $true }
            @{ Name = "META-INF/manifest.xml"; Text = '<manifest:manifest><manifest:file-entry manifest:full-path="content.xml"><manifest:encryption-data manifest:checksum-type="SHA1"/></manifest:file-entry></manifest:manifest>' }
        )
        $result = checkFile "a.odt" $odf
        $result.Code | Should -Be 1
        $result.Out | Should -Match "暗号化された ODF"
    }

    It "先頭の 1024 バイトの中に %PDF- がある複合ドキュメントも、複合ドキュメントとして調べる" {
        $cfb = newCfbBytes @(@{ Name = "EncryptedPackage"; Bytes = [System.Text.Encoding]::ASCII.GetBytes("`n%PDF-1.7") })
        # ディレクトリの後（600 バイト目あたり）に %PDF- を置く
        [Array]::Copy([System.Text.Encoding]::ASCII.GetBytes("`n%PDF-1.7`n"), 0, $cfb, 600, 10)
        $result = checkFile "a.docx" $cfb
        $result.Code | Should -Be 1
        $result.Out | Should -Match "EncryptedPackage"
    }

    It "暗号化されていない PDF・ODF は通す" {
        (checkFile "a.pdf" ([System.Text.Encoding]::ASCII.GetBytes("%PDF-1.7`r`ntrailer << /Root 1 0 R /EncryptMetadata false >>`r`n%%EOF"))).Code | Should -Be 0
        (checkFile "a.odt" (newZipBytes @(@{ Name = "META-INF/manifest.xml"; Text = '<manifest:manifest><manifest:file-entry manifest:full-path="content.xml"/></manifest:manifest>' }))).Code | Should -Be 0
    }

    It "absPath は x15ac:absPath の url だけを見る（ほかの名前空間の absPath は見ない）" {
        $result = checkBook @(@{ Name = "xl/workbook.xml"; Text = '<workbook><x15ac:absPath url="C:\Users\test\a\"/><other:absPath url="D:\x\"/></workbook>' })
        $result.Code | Should -Be 0
    }

    It "開けない中の ZIP（壊れたデータ）は、バイト列として調べて止まらない" {
        $broken = [byte[]]@(0x50, 0x4B, 0x03, 0x04, 1, 2, 3, 4, 5, 6, 7, 8)
        (checkEmbedded $broken).Code | Should -Be 0
    }
}

Describe "check_commit.ps1 の findControlCharProblems（タブ・CR・LF 以外の制御文字と、LF の無い CR）" -Tag Io {
    BeforeAll {
        # 前後を文字で挟んだ 1 行のバイト列（code が制御文字。UTF-8 の日本語も入れる）
        function newLineBytes([int]$code) {
            $head = $utf8.GetBytes("# パスは C:")
            $tail = $utf8.GetBytes("a.bat の例`r`n")
            return [byte[]]($head + @([byte]0x5C, [byte]$code) + $tail)
        }
    }

    It "<Name>" -TestCases @(
        @{ Name = ".md の BEL（\a の化け）を止める"; Path = "a.md"; Code = 0x07; Expected = 1 }
        @{ Name = ".md の BS（\b の化け）を止める"; Path = "docs/a.md"; Code = 0x08; Expected = 1 }
        @{ Name = ".yml の ESC を止める"; Path = "a.yml"; Code = 0x1B; Expected = 1 }
        @{ Name = ".json の DEL を止める"; Path = "a.json"; Code = 0x7F; Expected = 1 }
        @{ Name = "tests/testdata/ の .md も止める"; Path = "tests/testdata/README.md"; Code = 0x08; Expected = 1 }
        @{ Name = "tests/testdata/ の .ps1 も止める"; Path = "tests/testdata/a.ps1"; Code = 0x07; Expected = 1 }
        @{ Name = "LF の無い CR（\r の化け）を止める"; Path = "a.md"; Code = 0x0D; Expected = 1 }
        @{ Name = "拡張子の無い tools/hooks/ のフックも止める"; Path = "tools/hooks/pre-commit"; Code = 0x08; Expected = 1 }
        @{ Name = ".gitattributes も止める"; Path = ".gitattributes"; Code = 0x07; Expected = 1 }
        @{ Name = ".gitignore も止める"; Path = ".gitignore"; Code = 0x07; Expected = 1 }
        @{ Name = "拡張子の無いファイル（LICENSE など）も止める"; Path = "LICENSE"; Code = 0x0C; Expected = 1 }
        @{ Name = ".md のタブは通す"; Path = "a.md"; Code = 0x09; Expected = 0 }
        @{ Name = "tests/testdata/ のテストの材料（.txt の 0x1E）は通す"; Path = "tests/testdata/snapshot/a.txt"; Code = 0x1E; Expected = 0 }
        @{ Name = "バイナリの拡張子のファイルは調べない"; Path = "a.png"; Code = 0x00; Expected = 0 }
    ) {
        $result = checkFile $Path (newLineBytes $Code)
        $result.Code | Should -Be $Expected
        if ($Expected -eq 1) {
            $result.Out | Should -Match ([regex]::Escape("${Path}: 制御文字（タブ・CR・LF 以外か、LF の無い CR）が 1 個ある（最初は 1 行目の 0x{0:X2}" -f $Code))
        }
    }

    It "UTF-16 のテキストのファイルも、NUL を含むので止める" {
        $result = checkFile "a.txt" ([System.Text.Encoding]::Unicode.GetBytes("abc`r`n"))
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("a.txt: 制御文字（タブ・CR・LF 以外か、LF の無い CR）が 6 個ある（最初は 1 行目の 0x00"))
    }

    It ".ps1（BOM 付き UTF-8・CRLF）の 2 行目の制御文字を、行と個数で知らせる" {
        $bytes = [byte[]](@([byte]0xEF, [byte]0xBB, [byte]0xBF) + $utf8.GetBytes("# 1 行目`r`n") + (newLineBytes 0x07) + (newLineBytes 0x08))
        $result = checkFile "a.ps1" $bytes
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("a.ps1: 制御文字（タブ・CR・LF 以外か、LF の無い CR）が 2 個ある（最初は 2 行目の 0x07"))
    }
}

Describe "check_commit.ps1 の findCp932Problems（scripts/ の CP932 で表せない文字）" -Tag Io {
    BeforeAll {
        # BOM 付き UTF-8・CRLF の 2 行。2 行目に字を入れる（CP932 に無い字は、ソースに書くと自分の検査に掛かるので文字コードで渡す）
        function newScriptBytes([int]$code) {
            $text = "# 1 行目`r`n# 期間は 1" + [char]::ConvertFromUtf32($code) + "3 月`r`n"
            return [byte[]](@([byte]0xEF, [byte]0xBB, [byte]0xBF) + $utf8.GetBytes($text))
        }
    }

    It "<Name>" -TestCases @(
        @{ Name = "scripts/ の .ps1 の波ダッシュ（U+301C）を止める"; Path = "scripts/tebunko/a.ps1"; Code = 0x301C; Expected = 1 }
        @{ Name = "scripts/ の .xaml のチェックの記号（U+2713）を止める"; Path = "scripts/tebunko/ui/a.xaml"; Code = 0x2713; Expected = 1 }
        @{ Name = "scripts/ の .txt の CP932 に無い漢字（U+20BB7。サロゲートペア）を止める"; Path = "scripts/a.txt"; Code = 0x20BB7; Expected = 1 }
        @{ Name = "全角チルダ（U+FF5E）は通す"; Path = "scripts/tebunko/a.ps1"; Code = 0xFF5E; Expected = 0 }
        @{ Name = "scripts/ の外の .ps1 は調べない"; Path = "tools/a.ps1"; Code = 0x301C; Expected = 0 }
        @{ Name = "scripts/ の .md は調べない"; Path = "scripts/a.md"; Code = 0x301C; Expected = 0 }
    ) {
        $result = checkFile $Path (newScriptBytes $Code)
        $result.Code | Should -Be $Expected
        if ($Expected -eq 1) {
            # サロゲートペアの字も 1 個と数え、U+XXXXX の 1 つの符号位置で知らせる
            $result.Out | Should -Match ([regex]::Escape("${Path}: CP932（Shift_JIS）で表せない文字が 1 個ある（最初は 2 行目の $([char]::ConvertFromUtf32($Code))（U+$('{0:X4}' -f $Code)）"))
        } else {
            $result.Out | Should -Not -Match "CP932"
        }
    }

    It "個数と最初の字の行・文字コードを知らせる" {
        $text = "# 1 行目`r`n# 1" + [char]0x301C + "3 と 4" + [char]0x301C + "5`r`n"
        $result = checkFile "scripts/a.ps1" ([byte[]](@([byte]0xEF, [byte]0xBB, [byte]0xBF) + $utf8.GetBytes($text)))
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("scripts/a.ps1: CP932（Shift_JIS）で表せない文字が 2 個ある（最初は 2 行目の $([char]0x301C)（U+301C）"))
    }

    It "UTF-8 として読めないバイト（U+FFFD になる）は、そう知らせる" {
        $bytes = [byte[]](@([byte]0xEF, [byte]0xBB, [byte]0xBF) + $utf8.GetBytes("# 1 行目`r`n# ") + @([byte]0x82, [byte]0xA0) + $utf8.GetBytes("`r`n"))
        $result = checkFile "scripts/a.ps1" $bytes
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("scripts/a.ps1: CP932（Shift_JIS）で表せない文字が 2 個ある（最初は 2 行目に UTF-8 として読めないバイトがある（U+FFFD）"))
    }

    It "CI の全ファイルの検査（-Staged なし）でも止める" {
        $result = checkFile "scripts/a.ps1" (newScriptBytes 0x301C) -Full
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("scripts/a.ps1: CP932（Shift_JIS）で表せない文字が 1 個ある"))
    }
}
