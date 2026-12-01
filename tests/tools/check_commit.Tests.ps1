# 公開してよい内容かを確かめるスクリプト（tools\check_commit.ps1）のテスト。
# 一時の git リポジトリに check_commit.ps1 を写し、ステージした Office ファイルを調べさせる。
# check_commit.ps1 が頼るのは、自分の 1 つ上のフォルダ（調べるリポジトリ）と git だけ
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
                $writer = $archive.CreateEntry($item.Name).Open()
                $writer.Write($bytes, 0, $bytes.Length)
                $writer.Dispose()
            }
        } finally {
            $archive.Dispose()
        }
        return , $stream.ToArray()
    }

    # 一時のリポジトリに、埋め込みブックを持つ docx を 1 つだけステージして check_commit.ps1 -Staged を流す。終了コードと出力を返す
    function checkEmbedded([byte[]]$inner) {
        $repo = Join-Path $TestDrive "repo"
        if (Test-Path -LiteralPath $repo) { Remove-Item -LiteralPath $repo -Recurse -Force }
        initTestRepo $repo $TestDrive
        New-Item -ItemType Directory (Join-Path $repo "tools") | Out-Null
        Copy-Item -LiteralPath "$PSScriptRoot\..\..\tools\check_commit.ps1" -Destination (Join-Path $repo "tools\check_commit.ps1")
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
        Copy-Item -LiteralPath "$PSScriptRoot\..\..\tools\check_commit.ps1" -Destination (Join-Path $repo "tools\check_commit.ps1")
        git -C $repo config user.email "1+test@users.noreply.github.com"
        git -C $repo config user.name "test"
        [System.IO.File]::WriteAllBytes((Join-Path $repo "ブック.xlsx"), (newZipBytes $entries))
        git -C $repo add "ブック.xlsx"
        $out = & (Join-Path $repo "tools\check_commit.ps1") -Staged *>&1 | Out-String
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
        @{ label = "スレッドのコメントの作成者"; part = "xl/persons/person.xml"; text = '<personList><person displayName="{0}" id="{{1}}"/></personList>'; expected = "コメントの作成者の表示名" }
        @{ label = "Word の people.xml"; part = "word/people.xml"; text = '<w15:person w15:author="{0}"/>'; expected = "コメントの作成者の表示名" }
        @{ label = "Word のコメント"; part = "word/comments.xml"; text = '<w:comment w:id="0" w:author="{0}"/>'; expected = "コメントの作成者の表示名" }
        @{ label = "PowerPoint の authors.xml"; part = "ppt/authors.xml"; text = '<p188:author id="{{2}}" name="{0}" initials="YT"/>'; expected = "コメントの作成者の表示名" }
        @{ label = "PowerPoint の作成者の頭文字"; part = "ppt/authors.xml"; text = '<p188:author id="{{2}}" name="test" initials="{0}"/>'; expected = "作成者の頭文字" }
        @{ label = "C:\Users の外の absPath"; part = "xl/workbook.xml"; text = '<workbook><x15ac:absPath url="D:\{0}\共有\"/></workbook>'; expected = "保存先の絶対パス" }
        @{ label = "共有フォルダを指す外部の関係"; part = "xl/externalLinks/_rels/externalLink1.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="file:///\\{0}-srv\share\a.xlsx" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
        @{ label = "例示用でない URL"; part = "xl/worksheets/_rels/sheet1.xml.rels"; text = '<Relationships><Relationship Id="rId1" Target="https://{0}.co.jp/a" TargetMode="External"/></Relationships>'; expected = "外部を指す関係" }
    ) {
        $result = checkBook @(@{ Name = $part; Text = ($text -f ("Yamada" + "Taro")) })
        $result.Code | Should -Be 1
        $result.Out | Should -Match ([regex]::Escape("ブック.xlsx: $part の $expected"))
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

    It "開けない中の ZIP（壊れたデータ）は、バイト列として調べて止まらない" {
        $broken = [byte[]]@(0x50, 0x4B, 0x03, 0x04, 1, 2, 3, 4, 5, 6, 7, 8)
        (checkEmbedded $broken).Code | Should -Be 0
    }
}
