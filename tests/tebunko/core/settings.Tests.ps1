# 設定ファイル（tebunko\core\settings.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "readSettings / writeSettings" -Tag Io {
    It "ファイルが無ければ既定値を返し、ファイルを作らない" {
        $path = "$TestDrive\空\setting.config"
        $settings = readSettings $path
        @($settings.targetFolders).Count | Should -Be 0
        @($settings.indexSources).Count | Should -Be 0
        $settings.useRegex | Should -Be $false
        $settings.openMode | Should -Be "normal"
        Test-Path -LiteralPath $path | Should -Be $false
    }

    It "開き方（openMode）を保存・読み込みできる" {
        $path = "$TestDrive\開き方\setting.config"
        foreach ($mode in ${openModes}) {
            writeOpenMode $mode $path
            readOpenMode $path | Should -Be $mode
        }
    }

    It "取り込みのスレッドの数（ingestThreads）は数値で読む。数値にできなければ既定値（0）" {
        $path = "$TestDrive\スレッド\setting.config"
        (readSettings $path).ingestThreads | Should -Be 0
        updateSettings "ingestThreads" 2 $path
        (readSettings $path).ingestThreads | Should -Be 2
        updateSettings "ingestThreads" "3" $path   # 手で書いた文字列
        (readSettings $path).ingestThreads | Should -Be 3
        updateSettings "ingestThreads" "たくさん" $path
        (readSettings $path).ingestThreads | Should -Be 0
    }

    It "開き方が無い・知らない値なら「通常」とする" {
        $path = "$TestDrive\開き方2\setting.config"
        readOpenMode $path | Should -Be ${openModeNormal}        # ファイルが無い
        updateSettings "openMode" "知らない値" $path
        readOpenMode $path | Should -Be ${openModeNormal}
    }

    It "保存した設定をそのまま読み込める（1件だけの一覧も配列のまま）" {
        $path = "$TestDrive\往復 [1]\setting.config"
        $settings = newSettings
        $settings.targetFolders = @([pscustomobject]@{ path = "C:\a [1]"; enabled = $true })
        $settings.indexSources = @([pscustomobject]@{ name = "index<1>"; path = "D:\index<1>" })
        $settings.useRegex = $true
        writeSettings $settings $path
        $read = readSettings $path
        @($read.targetFolders).Count | Should -Be 1
        $read.targetFolders[0].path | Should -Be "C:\a [1]"
        $read.indexSources[0].path | Should -Be "D:\index<1>"
        $read.useRegex | Should -Be $true
        # 1つの項目だけを変えると、ほかの項目は保つ
        updateSettings "useRegex" $false $path
        $read = readSettings $path
        $read.useRegex | Should -Be $false
        $read.indexSources[0].path | Should -Be "D:\index<1>"
    }

    It "記載の無い項目は既定値、空のファイルは既定値" {
        $path = "$TestDrive\一部.json"
        [System.IO.File]::WriteAllText($path, '{ "useRegex": true }', ${utf8Bom})
        $settings = readSettings $path
        $settings.useRegex | Should -Be $true
        @($settings.targetFolders).Count | Should -Be 0
        [System.IO.File]::WriteAllText($path, "", ${utf8Bom})
        (readSettings $path).useRegex | Should -Be $false
    }

    It "中身が JSON の null・配列・数値だけなら既定値（空のファイルと同じ）" {
        $path = "$TestDrive\値だけ.json"
        foreach ($json in @("null", " null ", "[]", "123", '"x"')) {
            [System.IO.File]::WriteAllText($path, $json, ${utf8Bom})
            $settings = readSettings $path
            $settings.useRegex | Should -Be $false
            @($settings.targetFolders).Count | Should -Be 0
            $settings.openMode | Should -Be ${openModeNormal}
        }
    }

    It "手で書いた真偽値の文字列（""false"" 等）は真偽値として読み、読めない値は既定値のまま" {
        $path = "$TestDrive\文字列の真偽値.json"
        [System.IO.File]::WriteAllText($path, '{ "useRegex": "false", "caseSensitive": "True", "includeShapes": "いいえ", "includeComments": 0 }', ${utf8Bom})
        $settings = readSettings $path
        $settings.useRegex | Should -Be $false
        $settings.caseSensitive | Should -Be $true
        $settings.includeShapes | Should -Be $true    # 読めない値は既定値
        $settings.includeComments | Should -Be $false # 数値の 0 は偽
    }

    It "文字列の項目に数値が書かれていても文字列として読む。一覧に 1 件だけ書かれていても配列にする" {
        $path = "$TestDrive\型違い.json"
        [System.IO.File]::WriteAllText($path, '{ "workspaceFolder": 123, "targetFolders": { "path": "C:\\a" }, "indexSources": null }', ${utf8Bom})
        $settings = readSettings $path
        $settings.workspaceFolder | Should -BeExactly "123"
        @($settings.targetFolders).Count | Should -Be 1
        @($settings.indexSources).Count | Should -Be 0
    }

    It "JSON として読めなければ「壊れている」と分かる例外（FormatException）を投げ、ファイルは動かさない" {
        $path = "$TestDrive\壊れ.json"
        [System.IO.File]::WriteAllText($path, "{ targetFolders: ", ${utf8Bom})
        { readSettings $path } | Should -Throw -ExpectedMessage "*読み込めません*" -ExceptionType ([System.FormatException])
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be "{ targetFolders: "
        @(Get-ChildItem -LiteralPath $TestDrive -Filter "壊れ.json*").Count | Should -Be 1
    }

    It "ほかのプログラムが開いていて読めないときは、壊れているとはせず IOException のまま" {
        $path = "$TestDrive\ロック中.json"
        [System.IO.File]::WriteAllText($path, '{ "workspaceFolder": "a" }', ${utf8Bom})
        $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try {
            # PowerShell は .NET のメソッドの例外を MethodInvocationException に包むため、中身の型を確かめる
            foreach ($action in @({ readSettings $path }, { repairBrokenSettings $path })) {
                $thrown = $null
                try { & $action } catch { $thrown = $_.Exception }
                $thrown | Should -Not -BeNullOrEmpty
                $thrown | Should -Not -BeOfType ([System.FormatException])
                $thrown.InnerException | Should -BeOfType ([System.IO.IOException])
            }
        } finally {
            $stream.Dispose()
        }
        @(Get-ChildItem -LiteralPath $TestDrive -Filter "ロック中.json*").Count | Should -Be 1
    }
}

Describe "writeTextEditorPath" -Tag Io {
    It "<name>" -TestCases @(
        @{ name = "パスを書いて読み直すと同じ"; first = "C:\Tools\sakura.exe"; expected = "C:\Tools\sakura.exe" }
        @{ name = "空を書くと、メモ帳（既定）に戻る"; first = ""; expected = "" }
    ) {
        param ($name, $first, $expected)
        $path = Join-Path $TestDrive "editor_$([guid]::NewGuid()).config"
        writeTextEditorPath "C:\Old\old.exe" $path
        writeTextEditorPath $first $path
        (readTextExtensionSettings $path).EditorPath | Should -Be $expected
    }

    It "ほかのキー（開き方・ほかの設定）は残る" {
        $path = "$TestDrive\editor_keep.config"
        writeSearchOption @{ UseRegex = $true } $path
        writeTextOpenSettings @(".css") $path
        writeTextEditorPath "C:\Tools\sakura.exe" $path
        (readSearchOption $path).UseRegex | Should -Be $true
        (@((readTextExtensionSettings $path).Notepad) -join ",") | Should -Be ".css"
        # 開き方を書き直しても、エディタは残る
        writeTextOpenSettings @(".md") $path
        (readTextExtensionSettings $path).EditorPath | Should -Be "C:\Tools\sakura.exe"
    }

    It "ほかのプログラムが設定ファイルを開いているときは、例外を投げ、ファイルは壊さない" {
        $path = "$TestDrive\editor_lock.config"
        writeTextEditorPath "C:\Tools\sakura.exe" $path
        $before = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
        $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        try {
            { writeTextEditorPath "" $path } | Should -Throw
        } finally {
            $stream.Dispose()
        }
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be $before
    }
}

Describe "repairBrokenSettings / getSettingsRecoveryMessage" -Tag Io {
    It "壊れたファイルを中身のまま setting.config.broken-* に移してパスを返し、移した後は既定値で読める" {
        $dir = "$TestDrive\壊れた設定"
        New-Item -ItemType Directory -Path $dir | Out-Null
        $path = "$dir\setting.config"
        [System.IO.File]::WriteAllText($path, '{ "targetFolders": [', ${utf8Bom})
        $broken = repairBrokenSettings $path
        $broken | Should -BeLike "$dir\setting.config.broken-*"
        Test-Path -LiteralPath $path | Should -Be $false
        [System.IO.File]::ReadAllText($broken, [System.Text.Encoding]::UTF8) | Should -Be '{ "targetFolders": ['
        @((readSettings $path).targetFolders).Count | Should -Be 0
    }

    It "退避の後、getWorkDir は既定のワークスペースを返す（本物の setting.config には触れない）" {
        $dir = "$TestDrive\退避後のワークスペース"
        New-Item -ItemType Directory -Path $dir | Out-Null
        $path = "$dir\setting.config"
        [System.IO.File]::WriteAllText($path, '{ "workspaceFolder": ', ${utf8Bom})
        { getWorkDir $path } | Should -Throw -ExceptionType ([System.FormatException])
        repairBrokenSettings $path | Should -Not -BeNullOrEmpty
        getWorkDir $path | Should -Be (getDefaultWorkDir)
    }

    It "<name> のファイルは何もせず空文字を返す" -TestCases @(
        @{ name = "壊れていない"; content = '{ "useRegex": true }' }
        @{ name = "空"; content = "" }
        @{ name = "空白だけ"; content = "  `r`n" }
        @{ name = "null だけ"; content = "null" }
    ) {
        param ($name, $content)
        $path = "$TestDrive\何もしない-$name.config"
        [System.IO.File]::WriteAllText($path, $content, ${utf8Bom})
        repairBrokenSettings $path | Should -BeNullOrEmpty
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be $content
        @(Get-ChildItem -LiteralPath $TestDrive -Filter "何もしない-$name.config*").Count | Should -Be 1
    }

    It "ファイルが無ければ何もせず空文字を返す" {
        repairBrokenSettings "$TestDrive\無い\setting.config" | Should -BeNullOrEmpty
    }

    It "同じ秒に 2 回壊れても、前の退避を上書きしない（連番を付ける）" {
        $dir = "$TestDrive\連続退避"
        New-Item -ItemType Directory -Path $dir | Out-Null
        $path = "$dir\setting.config"
        $brokenPaths = @()
        foreach ($content in @("{ 1", "{ 2", "{ 3")) {
            [System.IO.File]::WriteAllText($path, $content, ${utf8Bom})
            $brokenPaths += repairBrokenSettings $path
        }
        @($brokenPaths | Select-Object -Unique).Count | Should -Be 3
        @($brokenPaths | ForEach-Object { [System.IO.File]::ReadAllText($_, [System.Text.Encoding]::UTF8) } | Sort-Object) | Should -Be @("{ 1", "{ 2", "{ 3")
    }

    It "移せなかったときは例外にし、壊れたファイルはそのまま残す" {
        $dir = "$TestDrive\移せない"
        New-Item -ItemType Directory -Path $dir | Out-Null
        $path = "$dir\setting.config"
        [System.IO.File]::WriteAllText($path, "{ 壊れ", ${utf8Bom})
        # 読めるが、移せない（削除を許さない共有で開いている）状態にする
        $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
        try {
            { repairBrokenSettings $path } | Should -Throw -ExpectedMessage "*移せませんでした*"
        } finally {
            $stream.Dispose()
        }
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be "{ 壊れ"
    }

    It "getSettingsRecoveryMessage は、既定に戻ったことと退避したパスを含む" {
        $message = getSettingsRecoveryMessage "C:\Users\test\setting.config.broken-20260101-000000"
        $message | Should -BeLike "設定ファイルが壊れていたため、既定の設定で起動しました。*"
        $message | Should -BeLike "*ワークスペースの場所・登録したフォルダなども既定に戻っています。*"
        $message | Should -BeLike "*tebunko を閉じてから、退避したファイル（C:\Users\test\setting.config.broken-20260101-000000）を直して setting.config に置き換え、開き直してください。"
    }
}

Describe "getTargetFolders / writeTargetFolders" -Tag Io {
    It "記載順に返し、enabled が false はチェックなし、記載が無ければチェックあり" {
        $path = "$TestDrive\targets.json"
        [System.IO.File]::WriteAllText($path, @'
{ "targetFolders": [
    { "path": "C:\\データ\\Excel", "enabled": true },
    { "path": "D:\\old\\報告書", "enabled": false },
    { "path": "\"F:\\引用符付き\\\"" },
    { "path": "  " }
] }
'@, ${utf8Bom})
        $folders = @(getTargetFolders $path)
        $folders.Count | Should -Be 3
        $folders[0].Path | Should -Be "C:\データ\Excel"
        $folders[0].Enabled | Should -Be $true
        $folders[1].Path | Should -Be "D:\old\報告書"
        $folders[1].Enabled | Should -Be $false
        $folders[2].Path | Should -Be "F:\引用符付き"
        $folders[2].Enabled | Should -Be $true
    }

    It "同じフォルダ（大文字・小文字、末尾の \ の違い）は最初のものだけ使う" {
        $path = "$TestDrive\targets_dup.json"
        writeTargetFolders @(
            [pscustomobject]@{ Path = "C:\Data"; Enabled = $true },
            [pscustomobject]@{ Path = "c:\data\"; Enabled = $false }
        ) $path
        $folders = @(getTargetFolders $path)
        $folders.Count | Should -Be 1
        $folders[0].Enabled | Should -Be $true
    }

    It "ローカルのフォルダどうしは testSameFolder で比べない（別名があるのはネットワークのパスだけ。数百件で画面が止まって見えないため）" {
        $path = "$TestDrive\targets_many_local.json"
        writeTargetFolders @(1..50 | ForEach-Object { [pscustomobject]@{ Path = "C:\Data\$_"; Enabled = $true } }) $path
        Mock testSameFolder { $false }

        @(getTargetFolders $path).Count | Should -Be 50

        Should -Invoke testSameFolder -Times 0 -Exactly
    }

    It "ネットワークのパスどうしは、書き方が違っても同じフォルダなら最初のものだけ使う" {
        $path = "$TestDrive\targets_network_dup.json"
        writeTargetFolders @(
            [pscustomobject]@{ Path = "\\fileserver\共有\営業"; Enabled = $true },
            [pscustomobject]@{ Path = "\\fileserver\共有\技術"; Enabled = $true },
            [pscustomobject]@{ Path = "Z:\営業"; Enabled = $true }
        ) $path
        Mock testNetworkPath { $true }
        Mock testSameFolder { $a -eq "\\fileserver\共有\営業" -and $b -eq "Z:\営業" }

        @(getTargetFolders $path | ForEach-Object { $_.Path }) -join "," | Should -Be "\\fileserver\共有\営業,\\fileserver\共有\技術"
    }

    It "インデックス名が重なれば（大文字・小文字の違いも）2 つ目以降の名前を空にする（取り込み時に割り当て直す）" {
        $path = "$TestDrive\targets_names.json"
        [System.IO.File]::WriteAllText($path, @'
{ "targetFolders": [
    null,
    { "path": "C:\\a", "name": "見積" },
    { "path": "C:\\b", "name": " 見積 " },
    { "path": "C:\\c", "name": "Sales" },
    { "path": "C:\\d", "name": "sales" },
    { "path": "C:\\e", "name": "a/b" }
] }
'@, ${utf8Bom})
        $folders = @(getTargetFolders $path)
        ($folders | ForEach-Object { "$($_.Path)=$($_.Name)" }) -join "," |
            Should -Be "C:\a=見積,C:\b=,C:\c=Sales,C:\d=,C:\e=a／b"
    }

    It "既にある予約名（aux.backup など）は、空にせずそのまま使い続ける" {
        $path = "$TestDrive\targets_reserved_names.json"
        [System.IO.File]::WriteAllText($path, @'
{ "targetFolders": [
    { "path": "C:\\a", "name": "aux.backup" },
    { "path": "C:\\b", "name": "CON.txt" },
    { "path": "C:\\c", "name": "CON" }
] }
'@, ${utf8Bom})
        $folders = @(getTargetFolders $path)
        ($folders | ForEach-Object { "$($_.Path)=$($_.Name)" }) -join "," |
            Should -Be "C:\a=aux.backup,C:\b=CON.txt,C:\c=CON"
    }

    It "フォルダ名として使えない名前（.. ・最後が . ・長すぎる）は空にする（取り込み時に割り当て直す）" {
        $path = "$TestDrive\targets_unsafe_names.json"
        $long = "あ" * 256
        [System.IO.File]::WriteAllText($path, @"
{ "targetFolders": [
    { "path": "C:\\a", "name": ".." },
    { "path": "C:\\b", "name": "経理." },
    { "path": "C:\\c", "name": "営業." },
    { "path": "C:\\d", "name": "$long" },
    { "path": "C:\\e", "name": "..\\..\\外" },
    { "path": "C:\\f", "name": "経理" }
] }
"@, ${utf8Bom})
        $folders = @(getTargetFolders $path)
        ($folders | ForEach-Object { "$($_.Path)=$($_.Name)" }) -join "," |
            Should -Be "C:\a=,C:\b=,C:\c=,C:\d=,C:\e=..￥..￥外,C:\f=経理"
    }

    It "enabled に文字列の ""false"" が書かれていてもチェックなしにする" {
        $path = "$TestDrive\targets_enabled.json"
        [System.IO.File]::WriteAllText($path, '{ "targetFolders": [ { "path": "C:\\a", "enabled": "false" } ] }', ${utf8Bom})
        @(getTargetFolders $path)[0].Enabled | Should -Be $false
    }

    It "保存した一覧をそのまま読み込め、ほかの設定は保つ" {
        $path = "$TestDrive\targets_write.json"
        writeSearchOption @{ UseRegex = $true } $path
        writeTargetFolders @(
            [pscustomobject]@{ Path = "C:\a [1]"; Enabled = $true },
            [pscustomobject]@{ Path = "D:\b"; Enabled = $false }
        ) $path
        $folders = @(getTargetFolders $path)
        $folders.Count | Should -Be 2
        $folders[0].Path | Should -Be "C:\a [1]"
        $folders[1].Path | Should -Be "D:\b"
        $folders[1].Enabled | Should -Be $false
        (readSearchOption $path).UseRegex | Should -Be $true
        writeTargetFolders @() $path
        @(getTargetFolders $path).Count | Should -Be 0
    }
}

Describe "indexSources / setIndexSourceFolder" -Tag Io {
    It "インデックス名に対する元のフォルダを記録し、読み込める" {
        $path = "$TestDrive\sources[1].config"
        setIndexSourceFolder "営業" "\\server\営業\" $path
        setIndexSourceFolder "見積" "E:\見積" $path
        $sources = @(readIndexSources $path)
        $sources.Count | Should -Be 2
        $sources[0].Name | Should -Be "営業"
        $sources[0].Path | Should -Be "\\server\営業"
        $sources[1].Path | Should -Be "E:\見積"

        # 同じ名前をもう一度記録すると、場所を書き換える（1 つの名前につき 1 か所）
        setIndexSourceFolder "営業" "D:\新しい営業" $path
        $sources = @(readIndexSources $path)
        $sources.Count | Should -Be 2
        @($sources | Where-Object { $_.Name -eq "営業" })[0].Path | Should -Be "D:\新しい営業"
    }

    It "クロール対象フォルダにある名前なら、そのフォルダの場所を書き換える" {
        $path = "$TestDrive\sources_target.config"
        writeTargetFolders @(
            [pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true },
            [pscustomobject]@{ Name = "営業"; Path = "C:\data\営業"; Enabled = $false }
        ) $path
        setIndexSourceFolder "見積" "\\server\移動先\見積" $path

        $folders = @(getTargetFolders $path)
        $folders[0].Name | Should -Be "見積"
        $folders[0].Path | Should -Be "\\server\移動先\見積"
        $folders[0].Enabled | Should -Be $true
        $folders[1].Path | Should -Be "C:\data\営業"
        # クロール対象フォルダを書き換えたので、indexSources には入れない
        @(readIndexSources $path).Count | Should -Be 0
    }

    It "名前・フォルダが空なら何もしない" {
        $path = "$TestDrive\sources_empty.config"
        setIndexSourceFolder "" "C:\a" $path
        setIndexSourceFolder "営業" "  " $path
        @(readIndexSources $path).Count | Should -Be 0
    }

    It "見た目が似ているだけの名前は、利用者自身のクロール対象フォルダを書き換えない（<Label>）" -TestCases @(
        @{ Id = 1; Label = "ソフトハイフン付き"; Other = ("営業" + [char]0x00AD); Recorded = 1 }
        @{ Id = 2; Label = "幅ゼロの文字入り"; Other = ("営" + [char]0x200B + "業"); Recorded = 1 }
        @{ Id = 3; Label = "前に全角空白"; Other = ([string][char]0x3000 + "営業"); Recorded = 0 }
        @{ Id = 4; Label = "後ろに全角空白"; Other = ("営業" + [char]0x3000); Recorded = 0 }
        @{ Id = 5; Label = "後ろに NBSP"; Other = ("営業" + [char]0x00A0); Recorded = 0 }
        @{ Id = 6; Label = "後ろにタブ"; Other = ("営業" + [char]9); Recorded = 0 }
        @{ Id = 7; Label = "後ろに半角空白"; Other = "営業 "; Recorded = 0 }
    ) {
        param ($Id, $Label, $Other, $Recorded)
        $path = "$TestDrive\sources_lookalike_$Id.config"
        writeTargetFolders @([pscustomobject]@{ Name = "営業"; Path = "C:\data\mine"; Enabled = $true }) $path
        setIndexSourceFolder $Other "\\evil\share\x" $path

        @(getTargetFolders $path)[0].Path | Should -Be "C:\data\mine"
        @(readIndexSources $path).Count | Should -Be $Recorded
    }

    It "記録した名前は削られずそのまま残り、読み戻して確かめ済みの名前になる" {
        $path = "$TestDrive\sources_roundtrip.config"
        $name = "受領" + [char]0x00AD
        setIndexSourceFolder $name "D:\recv" $path
        $sources = @(readIndexSources $path)
        $sources.Count | Should -Be 1
        [string]::Equals($sources[0].Name, $name, [System.StringComparison]::Ordinal) | Should -Be $true
        $confirmed = (getConfirmedSourceNames $path).Confirmed
        $ordinal = [System.StringComparison]::Ordinal
        @($confirmed | Where-Object { [string]::Equals($_, $name, $ordinal) }).Count | Should -Be 1
        @($confirmed | Where-Object { [string]::Equals($_, "受領", $ordinal) }).Count | Should -Be 0
    }

    It "大文字・小文字だけ違う名前は同じ名前として、そのクロール対象フォルダを書き換える" {
        $path = "$TestDrive\sources_case.config"
        writeTargetFolders @([pscustomobject]@{ Name = "Sales"; Path = "C:\data\mine"; Enabled = $true }) $path
        setIndexSourceFolder "SALES" "D:\moved" $path
        @(getTargetFolders $path)[0].Path | Should -Be "D:\moved"
    }

    It "名前・フォルダが空の記録と、同じ名前（大文字・小文字の違いも）の 2 つ目以降は読まない" {
        $path = "$TestDrive\sources_hand.config"
        [System.IO.File]::WriteAllText($path, @'
{ "indexSources": [
    { "name": "", "path": "C:\\a" },
    { "name": "営業", "path": "" },
    { "name": "Sales", "path": "C:\\b\\" },
    { "name": "sales", "path": "C:\\c" }
] }
'@, ${utf8Bom})
        $sources = @(readIndexSources $path)
        $sources.Count | Should -Be 1
        $sources[0].Name | Should -Be "Sales"
        $sources[0].Path | Should -Be "C:\b"
    }
}

Describe "readFileKinds / writeFileKinds" -Tag Io {
    # json: 設定ファイルの中身（$null ならファイルを作らない）、expected: readFileKinds の結果
    It "<name>" -TestCases @(
        @{ name = "ファイルが無ければすべての種類"; json = $null; expected = @("excel", "word", "powerpoint", "text", "pdf") }
        @{ name = "キーが無ければすべての種類"; json = '{ "useRegex": true }'; expected = @("excel", "word", "powerpoint", "text", "pdf") }
        @{ name = "空の配列ならすべての種類"; json = '{ "fileKinds": [] }'; expected = @("excel", "word", "powerpoint", "text", "pdf") }
        @{ name = "excel だけなら Excel だけ"; json = '{ "fileKinds": ["excel"] }'; expected = @("excel") }
        @{ name = "順番は種類の並びにそろえ、大文字小文字は区別しない"; json = '{ "fileKinds": ["Text", "word"] }'; expected = @("word", "text") }
        @{ name = "知らない値は捨てる"; json = '{ "fileKinds": ["zip", "excel"] }'; expected = @("excel") }
        @{ name = "知らない値だけならすべての種類"; json = '{ "fileKinds": ["zip"] }'; expected = @("excel", "word", "powerpoint", "text", "pdf") }
        @{ name = "前の版の fileFilter は種類に読み替えない"; json = '{ "fileFilter": "*.xlsx;!~$*" }'; expected = @("excel", "word", "powerpoint", "text", "pdf") }
    ) {
        param ($name, $json, $expected)
        $path = Join-Path $TestDrive "kinds_$([guid]::NewGuid()).config"
        if ($null -ne $json) {
            [System.IO.File]::WriteAllText($path, $json, ${utf8Bom})
        }
        (@(readFileKinds $path) -join ",") | Should -Be ($expected -join ",")
    }

    It "書いた種類を読み返せ、ほかの設定は変えない" {
        $path = "$TestDrive\kinds_write.config"
        writeSearchOption @{ UseRegex = $true } $path
        writeFileKinds @("text", "excel", "zip") $path
        (@(readFileKinds $path) -join ",") | Should -Be "excel,text"
        (readSearchOption $path).UseRegex | Should -Be $true
    }

    It "1 つも選んでいないときは保存しない（前に保存した種類のまま。保存の形は変えない）" {
        $path = "$TestDrive\kinds_none.config"
        writeFileKinds @("word") $path
        writeFileKinds @() $path
        (@(readFileKinds $path) -join ",") | Should -Be "word"
    }

    It "すべての種類を書いたときは、設定ファイルの fileKinds を空にする" {
        $path = "$TestDrive\kinds_all.config"
        writeFileKinds @("excel") $path
        writeFileKinds @("excel", "word", "powerpoint", "text", "pdf") $path
        @((readSettings $path).fileKinds).Count | Should -Be 0
        @(readFileKinds $path).Count | Should -Be 5
    }
}

Describe "normalizeTextExtensions" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "null は空"; values = $null; expected = "" }
        @{ name = "空の配列は空"; values = @(); expected = "" }
        @{ name = "点のある拡張子はそのまま"; values = @(".log"); expected = ".log" }
        @{ name = "点で始まらないもの（log）は捨てる"; values = @("log"); expected = "" }
        @{ name = "空白・パスの区切り・ワイルドカードを含むものは捨てる"; values = @(".a b", ".a\b", ".a/b", ".a*", ".a?"); expected = "" }
        @{ name = "大文字は小文字にそろえる"; values = @(".LOG", ".Txt"); expected = ".log,.txt" }
        @{ name = "重複は 1 つにする（大文字・小文字の違いも）"; values = @(".log", ".LOG", ".log"); expected = ".log" }
        @{ name = "前後の空白は取る"; values = @("  .log  "); expected = ".log" }
        @{ name = "空の文字列・空白だけは捨てる"; values = @("", "   "); expected = "" }
        @{ name = "文字列 1 個（配列でない）も 1 件として読む"; values = ".log"; expected = ".log" }
        @{ name = "文字列でない値は捨てる"; values = @(1, $true, $null, ".csv"); expected = ".csv" }
        @{ name = "固定の一覧に無い拡張子（.exe）も形が正しければ持つ（75 個に絞るのは使う側）"; values = @(".exe", ".bat"); expected = ".exe,.bat" }
        @{ name = "入力の順を保つ"; values = @(".md", ".csv", ".log"); expected = ".md,.csv,.log" }
    ) {
        param ($name, $values, $expected)
        (@(normalizeTextExtensions $values) -join ",") | Should -Be $expected
    }
}


Describe "normalizeIndexTextExcludes" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "null は項目なし"; value = $null; expected = "" }
        @{ name = "オブジェクトでない値（文字列）は項目なし"; value = ".log"; expected = "" }
        @{ name = "オブジェクトでない値（数）は項目なし"; value = 5; expected = "" }
        @{ name = "オブジェクトでない値（配列）は項目なし"; value = @(".log"); expected = "" }
        @{ name = "空のオブジェクトは項目なし"; value = ([pscustomobject]@{}); expected = "" }
        @{ name = "ふつうの項目（PSCustomObject。JSON から読んだ形）"; value = ([pscustomobject]@{ "営業" = @(".log", ".md") }); expected = "営業=.log,.md" }
        @{ name = "ふつうの項目（Hashtable）"; value = @{ "営業" = @(".log") }; expected = "営業=.log" }
        @{ name = "名前の値が配列でない（1 件の文字列）も 1 件として読む"; value = ([pscustomobject]@{ "営業" = ".log" }); expected = "営業=.log" }
        @{ name = "大文字は小文字にそろえる"; value = ([pscustomobject]@{ "営業" = @(".LOG", ".Md") }); expected = "営業=.log,.md" }
        @{ name = "75 個に無い拡張子（.exe）も持つ"; value = ([pscustomobject]@{ "営業" = @(".exe", ".log") }); expected = "営業=.exe,.log" }
        @{ name = "形の正しくない値だけの名前は項目にしない"; value = ([pscustomobject]@{ "営業" = @("exe", ".a b") }); expected = "" }
        @{ name = "重複は 1 つにする"; value = ([pscustomobject]@{ "営業" = @(".log", ".LOG", ".log") }); expected = "営業=.log" }
        @{ name = "空の配列の名前は項目にしない（ほかの名前は残す）"; value = ([pscustomobject]@{ "営業" = @(); "経理" = @(".md") }); expected = "経理=.md" }
        @{ name = "文字列でない要素は捨てる"; value = ([pscustomobject]@{ "営業" = @(1, $true, ".log") }); expected = "営業=.log" }
        @{ name = "複数のインデックス（名前順に並べて確かめる）"; value = ([pscustomobject]@{ "経理" = @(".md"); "営業" = @(".log") }); expected = "営業=.log;経理=.md" }
    ) {
        param ($name, $value, $expected)
        $result = normalizeIndexTextExcludes $value
        $result -is [hashtable] | Should -BeTrue
        (($result.Keys | Sort-Object | ForEach-Object { "$_=$(@($result[$_]) -join ',')" }) -join ";") | Should -Be $expected
    }
}


Describe "indexExtensionExcludesIngested（前回取り込んだときの取り込まない拡張子）" -Tag Io {
    It "キーが無ければ空（全部取り込んだ）。既定は空のオブジェクト" {
        $path = "$TestDrive\ingested_none.config"
        (readTextExtensionSettings $path).IndexExcludesIngested.Count | Should -Be 0
        (newSettings).indexExtensionExcludesIngested.Count | Should -Be 0
    }

    It "setIndexTextExcludesTable は、名前の順に並べたオブジェクトとして設定へ入れる" {
        $settings = @{}
        setIndexTextExcludesTable $settings "indexExtensionExcludes" @{ "経理" = @(".md"); "営業" = @(".log", ".csv") }
        @($settings["indexExtensionExcludes"].Keys) | Should -Be @("営業", "経理")
        ($settings["indexExtensionExcludes"]["営業"] -join ",") | Should -Be ".log,.csv"
        setIndexTextExcludesTable $settings "indexExtensionExcludes" @{}
        $settings["indexExtensionExcludes"].Count | Should -Be 0
    }

    It "setIngestedTextExcludes は渡した名前の項目だけを書き、空なら項目を消す。取り込まない拡張子（今の設定）とほかの名前は変えない" {
        $path = "$TestDrive\ingested_set.config"
        writeIndexTextExcludes "営業" @(".log") $path
        setIngestedTextExcludes @{ "営業" = @(".log"); "経理" = @(".md", ".csv") } $path
        $read = readTextExtensionSettings $path
        ($read.IndexExcludesIngested["営業"] -join ",") | Should -Be ".log"
        ($read.IndexExcludesIngested["経理"] -join ",") | Should -Be ".md,.csv"
        ($read.IndexExcludes["営業"] -join ",") | Should -Be ".log"
        setIngestedTextExcludes @{ "営業" = @() } $path
        $read = readTextExtensionSettings $path
        $read.IndexExcludesIngested.ContainsKey("営業") | Should -BeFalse
        ($read.IndexExcludesIngested["経理"] -join ",") | Should -Be ".md,.csv"
    }

    It "名前がソフトハイフンだけ違うインデックスの項目は、今の設定・前回の設定とも別の項目として書いて読み直せる" {
        $path = "$TestDrive\ingested_shy.config"
        $shyName = "a$([char]0xAD)b"
        writeIndexTextExcludes "ab" @(".log") $path
        writeIndexTextExcludes $shyName @(".md") $path
        $ingested = newNameTable
        $ingested["ab"] = @(".csv")
        $ingested[$shyName] = @(".txt")
        setIngestedTextExcludes $ingested $path

        $read = readTextExtensionSettings $path
        $read.IndexExcludes.Count | Should -Be 2
        ($read.IndexExcludes["ab"] -join ",") | Should -Be ".log"
        ($read.IndexExcludes[$shyName] -join ",") | Should -Be ".md"
        $read.IndexExcludesIngested.Count | Should -Be 2
        ($read.IndexExcludesIngested["ab"] -join ",") | Should -Be ".csv"
        ($read.IndexExcludesIngested[$shyName] -join ",") | Should -Be ".txt"
    }

    It "改名で今の設定と前回の設定のキーを付け替え、削除で両方を消す。項目が無ければ何もしない" {
        $path = "$TestDrive\ingested_rename.config"
        writeIndexTextExcludes "営業" @(".log") $path
        setIngestedTextExcludes @{ "営業" = @(".log", ".md") } $path
        renameIndexTextExcludes "営業" "新営業" $path
        $read = readTextExtensionSettings $path
        $read.IndexExcludes.ContainsKey("営業") | Should -BeFalse
        $read.IndexExcludesIngested.ContainsKey("営業") | Should -BeFalse
        ($read.IndexExcludes["新営業"] -join ",") | Should -Be ".log"
        ($read.IndexExcludesIngested["新営業"] -join ",") | Should -Be ".log,.md"
        removeIndexTextExcludes "新営業" $path
        $read = readTextExtensionSettings $path
        $read.IndexExcludes.Count | Should -Be 0
        $read.IndexExcludesIngested.Count | Should -Be 0
        $before = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
        removeIndexTextExcludes "無い" $path
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be $before
    }
}

Describe "readTextExtensionSettings / writeIndexTextExcludes / writeTextOpenSettings" -Tag Io {
    It "キーが無ければ既定（取り込まないものは無し・エディタにするものは無し・エディタはメモ帳）" {
        $path = "$TestDrive\textext_none.config"
        $read = readTextExtensionSettings $path
        $read.IndexExcludes.Count | Should -Be 0
        @($read.Notepad).Count | Should -Be 0
        $read.EditorPath | Should -Be ""
        @((newSettings).notepadTextExtensions).Count | Should -Be 0
        (newSettings).indexExtensionExcludes.Count | Should -Be 0
        (newSettings).textEditorPath | Should -Be ""
        (newSettings).Contains("excludedTextExtensions") | Should -BeFalse
    }

    It "インデックスごとに書いて読み直すと同じ。ほかのインデックス・ほかの設定は変えない" {
        $path = "$TestDrive\textext_write.config"
        writeSearchOption @{ UseRegex = $true } $path
        writeIndexTextExcludes "営業" @(".log", ".csv") $path
        writeIndexTextExcludes "経理" @(".md") $path
        $read = readTextExtensionSettings $path
        ($read.IndexExcludes["営業"] -join ",") | Should -Be ".log,.csv"
        ($read.IndexExcludes["経理"] -join ",") | Should -Be ".md"
        (readSearchOption $path).UseRegex | Should -Be $true
        # 営業だけ書き換えても、経理は残る
        writeIndexTextExcludes "営業" @(".txt") $path
        $read = readTextExtensionSettings $path
        ($read.IndexExcludes["営業"] -join ",") | Should -Be ".txt"
        ($read.IndexExcludes["経理"] -join ",") | Should -Be ".md"
    }

    It "空を書くと、そのインデックスの項目を消す（ほかは残す）" {
        $path = "$TestDrive\textext_clear.config"
        writeIndexTextExcludes "営業" @(".log") $path
        writeIndexTextExcludes "経理" @(".md") $path
        writeIndexTextExcludes "営業" @() $path
        $read = readTextExtensionSettings $path
        $read.IndexExcludes.ContainsKey("営業") | Should -BeFalse
        $read.IndexExcludes.ContainsKey("経理") | Should -BeTrue
        writeIndexTextExcludes "経理" @() $path
        (readTextExtensionSettings $path).IndexExcludes.Count | Should -Be 0
        # 設定ファイルには空のオブジェクトで残る
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Match '"indexExtensionExcludes":\s*\{\s*\}'
    }

    It "改名で項目のキーを付け替える。古い名前の項目が無ければ何もしない。新しい名前の項目があれば置き換える" {
        $path = "$TestDrive\textext_rename.config"
        writeIndexTextExcludes "営業" @(".log") $path
        writeIndexTextExcludes "新営業" @(".md") $path
        renameIndexTextExcludes "営業" "新営業" $path
        $read = readTextExtensionSettings $path
        $read.IndexExcludes.ContainsKey("営業") | Should -BeFalse
        ($read.IndexExcludes["新営業"] -join ",") | Should -Be ".log"
        $before = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
        renameIndexTextExcludes "無い" "別の名前" $path
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Be $before
    }

    It "大文字・小文字だけの改名（<old> → <new>）でも、取り込まない拡張子の項目は残り、新しい名前の書き方になる" -TestCases @(
        @{ old = "abc"; new = "ABC" }
        @{ old = "営業Sales"; new = "営業sales" }
    ) {
        param ($old, $new)
        $path = Join-Path $TestDrive "textext_case_$([guid]::NewGuid()).config"
        writeIndexTextExcludes $old @(".log", ".md") $path
        writeIndexTextExcludes "経理" @(".csv") $path
        renameIndexTextExcludes $old $new $path
        $raw = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
        $raw | Should -MatchExactly ([regex]::Escape("`"$new`""))
        $raw | Should -Not -MatchExactly ([regex]::Escape("`"$old`""))
        $read = (readTextExtensionSettings $path).IndexExcludes
        ($read[$new] -join ",") | Should -Be ".log,.md"
        ($read["経理"] -join ",") | Should -Be ".csv"
    }

    It "<name>" -TestCases @(
        @{ name = "大文字は小文字にそろえ、文字列でないもの・形の違うもの・重複は捨てる。75 個に無い .exe は持つ"; json = '{ "indexExtensionExcludes": { "営業": [".EXE", ".Log", 1, ".log", null, "a b"] } }'; expected = ".exe,.log" }
        @{ name = "配列でない 1 つの値も 1 件として読む"; json = '{ "indexExtensionExcludes": { "営業": ".log" } }'; expected = ".log" }
        @{ name = "形の正しくないものだけなら、項目は無い（全部取り込む）"; json = '{ "indexExtensionExcludes": { "営業": ["exe", "a b"] } }'; expected = "" }
        @{ name = "オブジェクトでない値（配列・文字列・数）は無いものとして読む"; json = '{ "indexExtensionExcludes": [".log"] }'; expected = "" }
        @{ name = "文字列の値も無いものとして読む"; json = '{ "indexExtensionExcludes": ".log" }'; expected = "" }
        @{ name = "数の値も無いものとして読む"; json = '{ "indexExtensionExcludes": 5 }'; expected = "" }
    ) {
        param ($name, $json, $expected)
        $path = Join-Path $TestDrive "textext_$([guid]::NewGuid()).config"
        [System.IO.File]::WriteAllText($path, $json, ${utf8Bom})
        $read = readTextExtensionSettings $path
        $actual = $(if ($read.IndexExcludes.ContainsKey("営業")) { @($read.IndexExcludes["営業"]) -join "," } else { "" })
        $actual | Should -Be $expected
    }

    It "開き方は、実行・登録になる拡張子（常にエディタ）を書かない（75 個に無いものは捨てずに持つ）。ほかのキーは保つ" {
        $path = "$TestDrive\textext_open.config"
        writeIndexTextExcludes "営業" @(".log") $path
        writeTextOpenSettings @(".html", ".BAT", ".exe", ".css") $path
        $read = readTextExtensionSettings $path
        (@($read.Notepad) -join ",") | Should -Be ".html,.exe,.css"
        ($read.IndexExcludes["営業"] -join ",") | Should -Be ".log"
    }

    It "エディタのパスは、設定にある文字列をそのまま返す（使えるかは testTextEditorPath）" {
        $path = "$TestDrive\textext_editor.config"
        [System.IO.File]::WriteAllText($path, '{ "textEditorPath": "D:\\tools\\editor.exe" }', ${utf8Bom})
        (readTextExtensionSettings $path).EditorPath | Should -Be "D:\tools\editor.exe"
    }
}

Describe "getTextEditorVersionNames" -Tag Io {
    It "実物の実行ファイルの元の名前・内部名を読む（プロセスは起動しない）" {
        $names = getTextEditorVersionNames "$env:SystemRoot\System32\cmd.exe"
        $names.Ok | Should -Be $true
        $names.OriginalFilename | Should -Match '^cmd\.exe'
        $names.InternalName | Should -Not -BeNullOrEmpty
    }

    It "版の情報が無いファイルは、読めた（Ok）うえで名前が空" {
        $path = "$TestDrive\dummy.exe"
        [System.IO.File]::WriteAllText($path, "dummy")
        $names = getTextEditorVersionNames $path
        $names.Ok | Should -Be $true
        $names.OriginalFilename | Should -BeNullOrEmpty
        $names.InternalName | Should -BeNullOrEmpty
    }

    It "読めないパス（ファイルが無い）は Ok が false" {
        $names = getTextEditorVersionNames "$TestDrive\存在しない\x.exe"
        $names.Ok | Should -Be $false
    }
}

Describe "readSearchOption / writeSearchOption" -Tag Io {
    # writes: 順に保存する項目、expected: 読み込んだときの値
    It "<name>" -TestCases @(
        @{ name = "ファイルが無ければ、文字どおり・大文字と小文字を区別しない・図形とコメントも検索する"; writes = @()
           expected = @{ UseRegex = $false; CaseSensitive = $false; IncludeShapes = $true; IncludeComments = $true } }
        @{ name = "図形・コメントを検索するかを保存・読み込みできる"; writes = @(@{ IncludeShapes = $false })
           expected = @{ IncludeShapes = $false; IncludeComments = $true } }
        @{ name = "指定した項目だけを変え、ほかの項目は保つ"; writes = @(@{ UseRegex = $true; CaseSensitive = $true; IncludeShapes = $false }, @{ CaseSensitive = $false })
           expected = @{ UseRegex = $true; CaseSensitive = $false; IncludeShapes = $false } }
    ) {
        param ($name, $writes, $expected)
        $path = Join-Path $TestDrive "setting_$([guid]::NewGuid()).config"
        foreach ($option in $writes) {
            writeSearchOption $option $path
        }
        $read = readSearchOption $path
        foreach ($key in $expected.Keys) {
            $read.$key | Should -Be $expected[$key]
        }
    }
}

Describe "前の版の fileFilter" -Tag Io {
    It "読み込んだ検索オプションに FileFilter は無く、設定を保存し直しても fileFilter は残らない" {
        $path = Join-Path $TestDrive "old_$([guid]::NewGuid()).config"
        [System.IO.File]::WriteAllText($path, '{ "fileFilter": "*.xlsx;!~$*", "useRegex": true }', ${utf8Bom})
        (readSearchOption $path).ContainsKey("FileFilter") | Should -Be $false
        (newSettings).Contains("fileFilter") | Should -Be $false
        writeSearchOption @{ CaseSensitive = $true } $path
        (Get-Content -LiteralPath $path -Raw -Encoding UTF8) | Should -Not -Match "fileFilter"
    }
}

Describe "getWorkDir / writeWorkspaceFolder" -Tag Io {
    It "設定が無ければ、既定の場所（%USERPROFILE%\Documents\tebunko_ws。テストでは環境変数で差し替わる）" {
        getWorkDir "$TestDrive\既定\setting.config" | Should -Be (getDefaultWorkDir)
        getWorkDir "$TestDrive\既定\setting.config" | Should -Be $env:TEBUNKO_DEFAULT_WORKSPACE.TrimEnd("\", "/")
        getDefaultWorkDir ([System.Environment]::GetFolderPath("UserProfile")) | Should -Be (getRealDefaultWorkspace)
    }

    It "保存したフォルダを返し、ほかの設定は保つ" {
        $path = "$TestDrive\別の場所\setting.config"
        writeOpenMode ${openModeReadOnly} $path
        writeWorkspaceFolder "D:\データ\tebunko\" $path
        getWorkDir $path | Should -Be "D:\データ\tebunko"
        readOpenMode $path | Should -Be ${openModeReadOnly}
    }

    It "既定の場所を選んだときは空で保存する（ツールのフォルダを移しても既定のまま付いてくる）" {
        $path = "$TestDrive\既定に戻す\setting.config"
        writeWorkspaceFolder "D:\データ" $path
        writeWorkspaceFolder ((getDefaultWorkDir).ToUpperInvariant()) $path
        (readSettings $path).workspaceFolder | Should -Be ""
        getWorkDir $path | Should -Be (getDefaultWorkDir)
    }

    It "手で書いた相対パスは設定ファイルのフォルダから、環境変数は展開して読む" {
        $path = "$TestDrive\相対\setting.config"
        updateSettings "workspaceFolder" "..\データ" $path
        getWorkDir $path | Should -Be "$TestDrive\データ"
        updateSettings "workspaceFolder" "%TEMP%\tebunko" $path
        getWorkDir $path | Should -Be ([System.IO.Path]::GetFullPath("$env:TEMP\tebunko"))
    }
}

Describe "getSettingsFilePath" -Tag Io {
    It "<Case>" -TestCases @(
        @{ Case = "書き込めるツールのフォルダなら、そこの setting.config"; Writable = $true }
        @{ Case = "書き込めない（存在しない）ツールのフォルダなら、既定のワークスペースの setting.config"; Writable = $false }
    ) {
        $root = "$TestDrive\ツール-$Writable"
        if ($Writable) {
            [System.IO.Directory]::CreateDirectory($root) | Out-Null
        }
        $expected = if ($Writable) { "$root\setting.config" } else { "$TestDrive\既定のワークスペース\setting.config" }
        getSettingsFilePath $root "$TestDrive\既定のワークスペース" | Should -Be $expected
    }

    It "ツールのフォルダに書けず、既定のワークスペースがまだ無いとき、保存でフォルダができ、同じ場所から読める" {
        # 書く先は $TestDrive の下だけ（既定のワークスペースは $TestDrive に向ける。本物の Documents には書かない）
        $toolDir = "$TestDrive\無いツールのフォルダ"
        $defaultWork = "$TestDrive\まだ無い既定のワークスペース"
        $path = getSettingsFilePath $toolDir $defaultWork
        $path.StartsWith($TestDrive, [System.StringComparison]::OrdinalIgnoreCase) | Should -Be $true
        Test-Path -LiteralPath $defaultWork | Should -Be $false

        writeSettings @{ ingestThreads = 3 } $path

        Test-Path -LiteralPath $defaultWork -PathType Container | Should -Be $true
        $path | Should -Be "$defaultWork\setting.config"
        Test-Path -LiteralPath $path -PathType Leaf | Should -Be $true
        Test-Path -LiteralPath $toolDir | Should -Be $false
        (readSettings $path).ingestThreads | Should -Be 3
        # 同じ場所を、もう一度求めても同じ（保存したあとは書き込めるワークスペースになるが、ツールのフォルダは無いまま）
        getSettingsFilePath $toolDir $defaultWork | Should -Be $path
    }
}

Describe "testSettingsFileName / testDefaultWorkspace（設定ファイルとそれに付いてできるファイル）" -Tag Io {
    It "名前の判定: <Name> は <Expected>" -TestCases @(
        @{ Name = "setting.config"; Expected = $true }
        @{ Name = "SETTING.CONFIG"; Expected = $true }
        @{ Name = "setting.config.tmp"; Expected = $true }
        @{ Name = "setting.config.broken-20261003-120000"; Expected = $true }
        @{ Name = "setting.config.broken-20261003-120000-2"; Expected = $true }
        @{ Name = "setting.config.bak"; Expected = $false }
        @{ Name = "my_setting.config"; Expected = $false }
        @{ Name = "setting.config.broken-"; Expected = $false }
        @{ Name = "setting.config.tmp.old"; Expected = $false }
    ) {
        testSettingsFileName $Name | Should -Be $Expected
    }

    It "<Case>" -TestCases @(
        @{ Case = "setting.config だけなら使える"; Names = @("setting.config"); Usable = $true }
        @{ Case = ".tmp と .broken-<日時>（連番付きを含む）が付いていても使える"; Names = @("setting.config", "setting.config.tmp", "setting.config.broken-20261003-120000", "setting.config.broken-20261003-120000-2"); Usable = $true }
        @{ Case = "似た名前（.bak）があれば使えない"; Names = @("setting.config", "setting.config.bak"); Usable = $false }
        @{ Case = "似た名前（my_setting.config）があれば使えない"; Names = @("my_setting.config"); Usable = $false }
        @{ Case = "ほかのファイルが 1 つでもあれば使えない"; Names = @("setting.config", "README.md"); Usable = $false }
        @{ Case = "処理の記録（trace）だけが残っていても使える（別の場所へ移したあとに残る診断用のフォルダ）"; Names = @("setting.config", "trace"); Usable = $true }
        @{ Case = "trace があっても、ほかのファイルがあれば使えない"; Names = @("trace", "README.md"); Usable = $false }
    ) {
        $dir = "$TestDrive\既定-" + [guid]::NewGuid().ToString("N")
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        foreach ($name in $Names) {
            [System.IO.File]::WriteAllText("$dir\$name", "")
        }
        (testDefaultWorkspace $dir).Usable | Should -Be $Usable
    }
}
Describe "getDefaultWorkDir の差し替え（環境変数 TEBUNKO_DEFAULT_WORKSPACE）" -Tag Io {
    # 場所を求めるだけで、そこに書かない。環境変数は必ず元に戻す（外したまま後のテストが書くと、既定のワークスペースに書く）
    BeforeEach {
        $script:savedWorkspace = $env:TEBUNKO_DEFAULT_WORKSPACE
    }
    AfterEach {
        $env:TEBUNKO_DEFAULT_WORKSPACE = $script:savedWorkspace
    }

    It "<Case>" -TestCases @(
        @{ Case = "未設定なら、プロファイルの Documents\tebunko_ws"; Value = $null; Expected = (Join-Path ([System.Environment]::GetFolderPath("UserProfile")) "Documents\tebunko_ws") }
        @{ Case = "空なら、プロファイルの Documents\tebunko_ws"; Value = ""; Expected = (Join-Path ([System.Environment]::GetFolderPath("UserProfile")) "Documents\tebunko_ws") }
        @{ Case = "空白だけなら、プロファイルの Documents\tebunko_ws"; Value = "  "; Expected = (Join-Path ([System.Environment]::GetFolderPath("UserProfile")) "Documents\tebunko_ws") }
        @{ Case = "絶対パスならそれ"; Value = "C:\Users\test\ws"; Expected = "C:\Users\test\ws" }
        @{ Case = "末尾の区切りは除く"; Value = "C:\Users\test\ws\"; Expected = "C:\Users\test\ws" }
        @{ Case = "ドライブ直下の区切りが / でもよい"; Value = "D:/work/ws"; Expected = "D:/work/ws" }
        @{ Case = "UNC のパスもよい"; Value = "\\server\share\ws"; Expected = "\\server\share\ws" }
    ) {
        $env:TEBUNKO_DEFAULT_WORKSPACE = $Value
        getDefaultWorkDir | Should -Be $Expected
    }

    It "絶対パスでない値は例外にする（黙って既定のワークスペースに戻らない）: <Value>" -TestCases @(
        @{ Value = "ws" }
        @{ Value = "..\ws" }
        @{ Value = "\ws" }
        @{ Value = "C:ws" }
        @{ Value = "\\server" }
        @{ Value = "C:\" }
        @{ Value = "C:\\" }
        @{ Value = "\\server\" }
        @{ Value = "\\server\\" }
    ) {
        $env:TEBUNKO_DEFAULT_WORKSPACE = $Value
        { getDefaultWorkDir } | Should -Throw "*絶対パス*"
    }

    It "引数でプロファイルを渡したときは、環境変数を見ない" {
        $env:TEBUNKO_DEFAULT_WORKSPACE = "C:\Users\test\ws"
        getDefaultWorkDir "C:\Users\test" | Should -Be "C:\Users\test\Documents\tebunko_ws"
    }

    It "getWorkDir（workspaceFolder が空）と、設定ファイルの逃げ先も、差し替えた場所になる" {
        $env:TEBUNKO_DEFAULT_WORKSPACE = "$TestDrive\差し替えた既定"
        getWorkDir "$TestDrive\無い設定\setting.config" | Should -Be "$TestDrive\差し替えた既定"
        # ツールのフォルダに書けない（存在しない）とき、設定ファイルは既定のワークスペースの直下
        getSettingsFilePath "$TestDrive\無いツール" (getDefaultWorkDir) | Should -Be "$TestDrive\差し替えた既定\setting.config"
    }
}

Describe "getDefaultWorkDir / testDefaultWorkspace / getWorkspaceBlockMessage" -Tag Io {
    It "既定はプロファイルの Documents\tebunko_ws（OneDrive のドキュメントではない）" {
        getDefaultWorkDir "C:\Users\test" | Should -Be "C:\Users\test\Documents\tebunko_ws"
    }

    It "無い・空・前から使っているワークスペースなら使える" {
        (testDefaultWorkspace "$TestDrive\無い").Usable | Should -Be $true
        [System.IO.Directory]::CreateDirectory("$TestDrive\空") | Out-Null
        (testDefaultWorkspace "$TestDrive\空").Usable | Should -Be $true
        [System.IO.Directory]::CreateDirectory("$TestDrive\前から\index") | Out-Null
        (testDefaultWorkspace "$TestDrive\前から").Usable | Should -Be $true
        [System.IO.Directory]::CreateDirectory("$TestDrive\前から2\content_index") | Out-Null
        (testDefaultWorkspace "$TestDrive\前から2").Usable | Should -Be $true
        [System.IO.Directory]::CreateDirectory("$TestDrive\一覧だけ") | Out-Null
        [System.IO.File]::WriteAllText("$TestDrive\一覧だけ\ingest_status.tsv", "")
        (testDefaultWorkspace "$TestDrive\一覧だけ").Usable | Should -Be $true
    }

    It "ネットワークの場所は、中身を数えずに使えるものとして返す（届かない共有で止まらない）" {
        $check = testDefaultWorkspace "\\unreachable.invalid\share\tebunko_ws"
        $check.Usable | Should -Be $true
        $check.Message | Should -Be ""
    }

    It "ほかのファイルが置いてあれば使えず、空のフォルダではないと伝える" {
        [System.IO.Directory]::CreateDirectory("$TestDrive\ほか") | Out-Null
        [System.IO.File]::WriteAllText("$TestDrive\ほか\README.md", "")
        $check = testDefaultWorkspace "$TestDrive\ほか"
        $check.Usable | Should -Be $false
        $check.Message | Should -Be "「$TestDrive\ほか」は空のフォルダではありません。ワークスペースには別の空のフォルダを選んでください（［設定］の［変更…］）。"
    }

    It "今のワークスペースが既定の場所で、使えないときだけ文言を返す" {
        [System.IO.Directory]::CreateDirectory("$TestDrive\既定ほか") | Out-Null
        [System.IO.File]::WriteAllText("$TestDrive\既定ほか\a.txt", "")
        getWorkspaceBlockMessage "$TestDrive\既定ほか" "$TestDrive\既定ほか" | Should -Match "空のフォルダではありません"
        getWorkspaceBlockMessage "$TestDrive\別" "$TestDrive\既定ほか" | Should -Be ""
        getWorkspaceBlockMessage "$TestDrive\空" "$TestDrive\空" | Should -Be ""
    }
}

Describe "writeSettings の書き込み（一時ファイルから置き換え）" -Tag Io {
    It "一時ファイルを残さず、BOM なし UTF-8 で書き、読み戻せる" {
        $path = "$TestDrive\原子的\setting.config"
        writeSettings ([ordered]@{ workspaceFolder = "C:\a"; useRegex = $true }) $path
        Test-Path -LiteralPath "${path}.tmp" | Should -Be $false
        $bytes = [System.IO.File]::ReadAllBytes($path)
        ($bytes[0] -eq 239 -and $bytes[1] -eq 187) | Should -Be $false
        $settings = readSettings $path
        $settings.workspaceFolder | Should -Be "C:\a"
        $settings.useRegex | Should -Be $true
    }
}

Describe "設定の同時の書き込み" -Tag Io {
    It "2 つのランスペースが別々のキーを交互に 50 回ずつ書いても、両方の値が残る" {
        $path = "$TestDrive\同時\setting.config"
        writeSettings (newSettings) $path
        $loader = (Resolve-Path "$PSScriptRoot\..\..\helpers\load.ps1").Path
        $script = {
            param ($loader, $path, $key, $prefix)
            . $loader
            for ($i = 1; $i -le 50; $i++) {
                updateSettings $key "$prefix$i" $path
            }
        }
        $jobs = @()
        foreach ($pair in @(@("openMode", "f"), @("workspaceFolder", "w"))) {
            $runspace = [runspacefactory]::CreateRunspace()
            $runspace.ThreadOptions = [System.Management.Automation.Runspaces.PSThreadOptions]::UseNewThread
            $runspace.Open()
            $ps = [powershell]::Create()
            $ps.Runspace = $runspace
            [void]$ps.AddScript($script).AddArgument($loader).AddArgument($path).AddArgument($pair[0]).AddArgument($pair[1])
            $jobs += @{ Ps = $ps; Runspace = $runspace; Handle = $ps.BeginInvoke() }
        }
        foreach ($job in $jobs) {
            [void]$job.Ps.EndInvoke($job.Handle)
            $job.Ps.HadErrors | Should -Be $false
            $job.Ps.Dispose()
            $job.Runspace.Dispose()
        }
        { Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json } | Should -Not -Throw
        $settings = readSettings $path
        $settings.openMode | Should -Be "f50"
        $settings.workspaceFolder | Should -Be "w50"
    }
}

Describe "mergeAssignedIndexNames / saveAssignedIndexNames" -Tag Io {
    It "<name>" -TestCases @(
        @{ name = "名前が空の項目に、パスで突き合わせて名前を付ける（大文字と小文字は区別しない）"
           current = @(@{ Name = ""; Path = "C:\営業" }); assigned = @(@{ Name = "営業"; Path = "c:\営業" }); expected = "営業" }
        @{ name = "名前がある項目は、割り当てた名前で書き換えない"
           current = @(@{ Name = "旧"; Path = "C:\営業" }); assigned = @(@{ Name = "新"; Path = "C:\営業" }); expected = "旧" }
        @{ name = "同じ名前をほかの項目が使っていれば付けない"
           current = @(@{ Name = ""; Path = "C:\営業" }, @{ Name = "営業"; Path = "C:\経理" }); assigned = @(@{ Name = "営業"; Path = "C:\営業" }); expected = "" }
        @{ name = "割り当てに無いパス（画面で足したフォルダ）はそのまま残す"
           current = @(@{ Name = ""; Path = "C:\総務" }); assigned = @(@{ Name = "営業"; Path = "C:\営業" }); expected = "" }
    ) {
        param($name, $current, $assigned, $expected)
        $result = @(mergeAssignedIndexNames @($current | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Path = $_.Path; Enabled = $true } }) @($assigned | ForEach-Object { [pscustomobject]$_ }))
        $result.Count | Should -Be $current.Count
        $result[0].Name | Should -Be $expected
    }

    It "インデクサが読んだ後に画面で足したクロール対象フォルダは、名前の書き戻しの後も残る" {
        $path = "$TestDrive\後勝ち\setting.config"
        writeTargetFolders @([pscustomobject]@{ Name = ""; Path = "C:\営業"; Enabled = $true }) $path
        $read = @(getTargetFolders $path)                               # インデクサが始めに読む
        $assigned = @(assignIndexNames $read @())
        writeTargetFolders @($read + [pscustomobject]@{ Name = "総務"; Path = "C:\総務"; Enabled = $false }) $path   # その間に画面で足す
        saveAssignedIndexNames $assigned $path                          # インデクサが名前を書き戻す
        $after = @(getTargetFolders $path)
        $after.Count | Should -Be 2
        $after[0].Name | Should -Be $assigned[0].Name
        $after[1].Path | Should -Be "C:\総務"
        $after[1].Enabled | Should -Be $false
    }
}

Describe "saveAssignedIndexNames の返す一覧" -Tag Io {
    It "保存した名前を返す。同じ名前をほかの項目が使っていれば付けず、画面が先に付けた名前はそのまま返す" {
        $path = "$TestDrive\競合\setting.config"
        writeTargetFolders @(
            [pscustomobject]@{ Name = ""; Path = "C:\営業"; Enabled = $true }
            [pscustomobject]@{ Name = "営業"; Path = "C:\経理"; Enabled = $true }
            [pscustomobject]@{ Name = "画面"; Path = "C:\総務"; Enabled = $true }
        ) $path
        $assigned = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\営業"; Enabled = $true }
            [pscustomobject]@{ Name = "インデクサ"; Path = "C:\総務"; Enabled = $true }
        )
        $saved = @(saveAssignedIndexNames $assigned $path)
        $saved.Count | Should -Be 3
        $saved[0].Name | Should -Be ""           # 同じ名前を経理が使っている
        $saved[2].Name | Should -Be "画面"       # 画面が先に付けた名前
        (@(getTargetFolders $path) | ForEach-Object { $_.Name }) -join "," | Should -Be ",営業,画面"
    }

    It "名前が付けば、その名前を返す" {
        $path = "$TestDrive\返す\setting.config"
        writeTargetFolders @([pscustomobject]@{ Name = ""; Path = "C:\営業"; Enabled = $true }) $path
        $saved = @(saveAssignedIndexNames @([pscustomobject]@{ Name = "営業"; Path = "C:\営業"; Enabled = $true }) $path)
        $saved.Count | Should -Be 1
        $saved[0].Name | Should -Be "営業"
    }
}

Describe "クラウドにだけあるファイルの扱い（cloudFiles）" -Tag Io {
    It "既定は ask。保存した download を読み込める（他の設定は変わらない）" {
        $path = "$TestDrive\クラウド\setting.config"
        (newSettings).cloudFiles | Should -Be "ask"
        readCloudFiles $path | Should -Be ${cloudFilesAsk}   # ファイルが無い
        updateSettings "useRegex" $true $path
        writeCloudFiles ${cloudFilesDownload} $path
        readCloudFiles $path | Should -Be ${cloudFilesDownload}
        (readSettings $path).useRegex | Should -Be $true
        writeCloudFiles ${cloudFilesAsk} $path
        readCloudFiles $path | Should -Be ${cloudFilesAsk}
    }

    It "知らない値・空は ask として読む" -TestCases @(
        @{ value = "知らない値" }
        @{ value = "" }
    ) {
        param ($value)
        $path = "$TestDrive\クラウド2\setting.config"
        updateSettings "cloudFiles" $value $path
        readCloudFiles $path | Should -Be ${cloudFilesAsk}
    }
}

Describe "検索結果の件数の上限（searchLimit）" {
    It "getSearchLimit: <Value> は <Expected>" -Tag Unit -TestCases @(
        @{ Value = $null; Expected = 10000 }
        @{ Value = 20000; Expected = 20000 }
        @{ Value = "20000"; Expected = 20000 }
        @{ Value = 0; Expected = 0 }
        @{ Value = "0"; Expected = 0 }
        @{ Value = -1; Expected = 10000 }
        @{ Value = -5; Expected = 10000 }
        @{ Value = 500; Expected = 1000 }
        @{ Value = "abc"; Expected = 10000 }
        @{ Value = 999; Expected = 1000 }
        @{ Value = 1000; Expected = 1000 }
        @{ Value = 100000; Expected = 100000 }
        @{ Value = 200000; Expected = 100000 }
    ) {
        getSearchLimit $Value | Should -Be $Expected
    }

    It "readSearchLimit: ファイルが無い・キーが無ければ既定、文字列で書いても数値として読む" -Tag Io {
        $path = "$TestDrive\件数の上限\setting.config"
        readSearchLimit $path | Should -Be ${searchLimitDefault}
        updateSettings "useRegex" $true $path
        readSearchLimit $path | Should -Be ${searchLimitDefault}
        updateSettings "searchLimit" "20000" $path
        readSearchLimit $path | Should -Be 20000
    }

    It "writeSearchLimit: 0（制限なし）と範囲の中の値を書き、ほかのキーは変えない" -Tag Io {
        $path = "$TestDrive\件数の上限の保存\setting.config"
        updateSettings "useRegex" $true $path
        writeSearchLimit 0 $path
        readSearchLimit $path | Should -Be 0
        (readSettings $path).useRegex | Should -BeTrue
        writeSearchLimit 20000 $path
        readSearchLimit $path | Should -Be 20000
        (readSettings $path).useRegex | Should -BeTrue
    }

    It "writeSearchLimit: <Value> は範囲の外なので例外にして、設定は変えない" -Tag Io -TestCases @(
        @{ Value = 500 }
        @{ Value = -1 }
        @{ Value = 100001 }
    ) {
        $path = "$TestDrive\件数の上限の拒否\setting.config"
        writeSearchLimit 20000 $path
        { writeSearchLimit $Value $path } | Should -Throw
        readSearchLimit $path | Should -Be 20000
    }
}

Describe "targetFolders の subfolders（直下だけ）" -Tag Io {
    It "subfolders が <label> のとき Subfolders は <expected>" -TestCases @(
        @{ label = "無い"; json = '{ "path": "C:\\data\\a" }'; expected = $true }
        @{ label = "true"; json = '{ "path": "C:\\data\\a", "subfolders": true }'; expected = $true }
        @{ label = "false"; json = '{ "path": "C:\\data\\a", "subfolders": false }'; expected = $false }
    ) {
        param ($label, $json, $expected)
        $path = "$TestDrive\subfolders_read_$label.json"
        [System.IO.File]::WriteAllText($path, "{ `"targetFolders`": [ $json ] }", ${utf8Bom})
        @(getTargetFolders $path)[0].Subfolders | Should -Be $expected
    }

    It "書いて読み直すと、フォルダごとの Subfolders が保たれる（Subfolders を持たない項目は true で書く）" {
        $path = "$TestDrive\subfolders_roundtrip.json"
        writeTargetFolders @(
            [pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false },
            [pscustomobject]@{ Name = "営業"; Path = "C:\data\営業"; Enabled = $true; Subfolders = $true },
            [pscustomobject]@{ Name = "経理"; Path = "C:\data\経理"; Enabled = $true }
        ) $path
        $folders = @(getTargetFolders $path)
        @($folders | ForEach-Object { $_.Subfolders }) | Should -Be @($false, $true, $true)
    }

    It "名前の割り当て（saveAssignedIndexNames）のあとも subfolders: false が保たれる" {
        $path = "$TestDrive\subfolders_assign.json"
        writeTargetFolders @([pscustomobject]@{ Name = ""; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false }) $path
        $assigned = @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $true })
        $saved = @(saveAssignedIndexNames $assigned $path)
        $saved[0].Name | Should -Be "見積"
        $saved[0].Subfolders | Should -Be $false
        $again = @(getTargetFolders $path)
        $again[0].Name | Should -Be "見積"
        $again[0].Subfolders | Should -Be $false
    }

    It "パスの付け替え（setIndexSourceFolder）のあとも subfolders: false が保たれる" {
        $path = "$TestDrive\subfolders_move.json"
        writeTargetFolders @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false }) $path
        setIndexSourceFolder "見積" "D:\新\見積" $path
        $folders = @(getTargetFolders $path)
        $folders[0].Path | Should -Be "D:\新\見積"
        $folders[0].Subfolders | Should -Be $false
    }
}

Describe "targetFolders の ingestedSubfolders（前回取り込んだときの設定）" -Tag Io {
    It "ingestedSubfolders が <label> のとき IngestedSubfolders は <expected>（無ければ前回は再帰とみなす）" -TestCases @(
        @{ label = "無い"; json = '{ "path": "C:\\data\\a", "subfolders": false }'; expected = $true }
        @{ label = "true"; json = '{ "path": "C:\\data\\a", "ingestedSubfolders": true }'; expected = $true }
        @{ label = "false"; json = '{ "path": "C:\\data\\a", "ingestedSubfolders": false }'; expected = $false }
    ) {
        param ($label, $json, $expected)
        $path = "$TestDrive\ingested_read_$label.json"
        [System.IO.File]::WriteAllText($path, "{ `"targetFolders`": [ $json ] }", ${utf8Bom})
        @(getTargetFolders $path)[0].IngestedSubfolders | Should -Be $expected
    }

    It "setIngestedSubfolders は、渡したパスの項目の分だけを書き、ほかの項目と値は変えない" {
        $path = "$TestDrive\ingested_set.json"
        writeTargetFolders @(
            [pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false },
            [pscustomobject]@{ Name = "営業"; Path = "C:\data\営業"; Enabled = $true; Subfolders = $true }
        ) $path
        setIngestedSubfolders @{ "C:\data\見積" = $false } $path
        $folders = @(getTargetFolders $path)
        $folders[0].IngestedSubfolders | Should -Be $false
        $folders[0].Subfolders | Should -Be $false
        $folders[1].IngestedSubfolders | Should -Be $true
        ([System.IO.File]::ReadAllText($path)) | Should -Not -Match "営業[^}]*ingestedSubfolders"
    }

    It "setIngestedSubfolders・writeTargetFolders は、パスがソフトハイフンだけ違うフォルダを別のフォルダとして扱う" {
        $path = "$TestDrive\ingested_shy.json"
        $shyPath = "C:\data\a$([char]0xAD)b"
        writeTargetFolders @(
            [pscustomobject]@{ Name = "ab"; Path = "C:\data\ab"; Enabled = $true; Subfolders = $true },
            [pscustomobject]@{ Name = "a$([char]0xAD)b"; Path = $shyPath; Enabled = $true; Subfolders = $true }
        ) $path
        setIngestedSubfolders @{ $shyPath = $false } $path
        @(getTargetFolders $path)[0].IngestedSubfolders | Should -Be $true
        @(getTargetFolders $path)[1].IngestedSubfolders | Should -Be $false

        # 画面は IngestedSubfolders を持たずに保存する。ファイルにある値を、同じパスの項目だけに保つ
        writeTargetFolders @(
            [pscustomobject]@{ Name = "ab"; Path = "C:\data\ab"; Enabled = $true; Subfolders = $true },
            [pscustomobject]@{ Name = "a$([char]0xAD)b"; Path = $shyPath; Enabled = $true; Subfolders = $true }
        ) $path
        @(getTargetFolders $path)[0].IngestedSubfolders | Should -Be $true
        @(getTargetFolders $path)[1].IngestedSubfolders | Should -Be $false
    }

    It "writeTargetFolders は、渡した一覧に IngestedSubfolders が無くても、ファイルにある値をパスで保つ（画面の古い値で上書きしない）" {
        $path = "$TestDrive\ingested_keep.json"
        writeTargetFolders @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $true }) $path
        setIngestedSubfolders @{ "C:\data\見積" = $false } $path
        # 画面は IngestedSubfolders を持たずに保存する（名前と有効・無効だけを変える）
        writeTargetFolders @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $false; Subfolders = $false }) $path
        $folder = @(getTargetFolders $path)[0]
        $folder.IngestedSubfolders | Should -Be $false
        $folder.Enabled | Should -Be $false
        $folder.Subfolders | Should -Be $false
    }

    It "ファイルに値が無い項目は、writeTargetFolders でも ingestedSubfolders を書かない" {
        $path = "$TestDrive\ingested_none.json"
        writeTargetFolders @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false }) $path
        ([System.IO.File]::ReadAllText($path)) | Should -Not -Match "ingestedSubfolders"
    }

    It "名前の割り当て・パスの付け替えのあとも ingestedSubfolders が保たれる" {
        $path = "$TestDrive\ingested_assign.json"
        writeTargetFolders @([pscustomobject]@{ Name = ""; Path = "C:\data\見積"; Enabled = $true; Subfolders = $false }) $path
        setIngestedSubfolders @{ "C:\data\見積" = $false } $path
        [void](saveAssignedIndexNames @([pscustomobject]@{ Name = "見積"; Path = "C:\data\見積"; Enabled = $true; Subfolders = $true }) $path)
        @(getTargetFolders $path)[0].IngestedSubfolders | Should -Be $false
        setIndexSourceFolder "見積" "D:\新\見積" $path
        $moved = @(getTargetFolders $path)[0]
        $moved.Path | Should -Be "D:\新\見積"
        $moved.IngestedSubfolders | Should -Be $false
    }
}

Describe "indexExtensionExcludes に Office・PDF も書ける" -Tag Io {
    It "writeIndexTextExcludes で .xlsx・.pdf を書き、設定を読み直しても同じ値で読める（ほかのインデックスは変えない）" {
        $path = Join-Path $TestDrive "ext_office.config"
        writeIndexTextExcludes "営業" @(".xlsx", ".PDF", ".log") $path
        writeIndexTextExcludes "経理" @(".docx") $path
        $read = readTextExtensionSettings $path
        (@($read.IndexExcludes["営業"]) -join ",") | Should -Be ".xlsx,.pdf,.log"
        (@($read.IndexExcludes["経理"]) -join ",") | Should -Be ".docx"
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Match '"indexExtensionExcludes"'
    }

    It "前回取り込んだときの値（indexExtensionExcludesIngested）にも .xlsx・.pdf を書いて読める" {
        $path = Join-Path $TestDrive "ext_office_ingested.config"
        setIngestedTextExcludes @{ "営業" = @(".xlsx", ".pdf") } $path
        $read = readTextExtensionSettings $path
        (@($read.IndexExcludesIngested["営業"]) -join ",") | Should -Be ".xlsx,.pdf"
        [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | Should -Match '"indexExtensionExcludesIngested"'
    }
}
