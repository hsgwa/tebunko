# 本文の組み立て（convertFolderToContentIndex）の、C# の部品（scripts\native\ContentIndexBuilder.cs）の道と PowerShell の道が、
# 同じ本文インデックスのファイル（バイト単位）と同じ戻り値を作ることの表のテスト（docs/design/structure/native.md「2 つの実装が同じ結果を出すことの確かめ方」）。
# 同じ置き場を 2 つ写し、片方を C# の道（getNativeCore）、もう片方を PowerShell の道（setNativeCoreEnabled $false）でまとめて比べる。
# scripts\native\ に DLL を置いた run（CI の「DLL あり」）だけ流す。DLL の無い run では、既定のテストが PowerShell の道だけを通る。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newBookTsv {
        # 置き場のフォルダ dir に、元のファイル book の場所 place の TSV（中身は text。改行はそのまま）を、製品と同じ名前（toIndexFileName）で置く
        param ([string]$dir, [string]$book, [string]$place, [string]$text)
        $bookDir = Join-Path $dir $book
        [void][System.IO.Directory]::CreateDirectory($bookDir)
        [System.IO.File]::WriteAllText((Join-Path $bookDir (toIndexFileName $place)), $text, ${utf8Bom})
    }

    function script:copyFolder {
        param ([string]$from, [string]$to)
        if ([System.IO.Directory]::Exists($to)) { [System.IO.Directory]::Delete($to, $true) }
        [void][System.IO.Directory]::CreateDirectory($to)
        foreach ($dir in [System.IO.Directory]::GetDirectories($from, "*", [System.IO.SearchOption]::AllDirectories)) {
            [void][System.IO.Directory]::CreateDirectory($to + $dir.Substring($from.Length))
        }
        foreach ($file in [System.IO.Directory]::GetFiles($from, "*", [System.IO.SearchOption]::AllDirectories)) {
            [System.IO.File]::Copy($file, $to + $file.Substring($from.Length))
        }
    }

    function script:readFolderBytes {
        # フォルダの中のファイル（相対パス → 中身の Base64）。TSV のフォルダも含めて比べる
        param ([string]$dir)
        $files = [ordered]@{}
        $names = [string[]]@([System.IO.Directory]::GetFiles($dir, "*", [System.IO.SearchOption]::AllDirectories) | ForEach-Object { $_.Substring($dir.Length) })
        [System.Array]::Sort($names, [System.StringComparer]::Ordinal)
        foreach ($name in $names) { $files[$name] = [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($dir + $name)) }
        return $files
    }

    function script:invokeBothWays {
        # 置き場 source を 2 つに写し、C# の道と PowerShell の道でまとめ、@{ Native; PowerShell（戻り値）; NativeFiles; PowerShellFiles } を返す。
        # C# が組み立てずに PowerShell の道へ戻したら（buildNativeContentIndex が $null）、Built が $false
        param ([string]$source, [string[]]$removeBooks = @(), [long]$maxBytes = ${contentIndexFileMaxBytes})
        $a = "$source-cs"
        $b = "$source-ps"
        copyFolder $source $a
        copyFolder $source $b
        $core = getNativeCore
        $built = $null -ne (buildNativeContentIndex $core (newContentIndexRequestFields $a $a $removeBooks $maxBytes))
        $native = $null
        $nativeError = ""
        try { $native = convertFolderToContentIndex $a $a $removeBooks $true $maxBytes } catch { $nativeError = $_.Exception.Message }
        $ps = $null
        $psError = ""
        setNativeCoreEnabled $false
        try {
            try { $ps = convertFolderToContentIndex $b $b $removeBooks $true $maxBytes } catch { $psError = $_.Exception.Message }
        } finally {
            setNativeCoreEnabled $true
        }
        return @{ Built = $built; Native = $native; PowerShell = $ps; NativeError = $nativeError; PowerShellError = $psError; NativeFiles = (readFolderBytes $a); PowerShellFiles = (readFolderBytes $b) }
    }

    function script:assertSame {
        param ($both)
        (@($both.NativeFiles.Keys) -join "|") | Should -Be (@($both.PowerShellFiles.Keys) -join "|")
        foreach ($name in $both.PowerShellFiles.Keys) {
            $both.NativeFiles[$name] | Should -Be $both.PowerShellFiles[$name] -Because $name
        }
        $both.NativeError | Should -Be $both.PowerShellError
        if ($both.PowerShellError) {
            return
        }
        foreach ($key in @("Books", "Tsv", "Chars", "Files", "Written")) {
            $both.Native[$key] | Should -Be $both.PowerShell[$key] -Because $key
        }
        (@($both.Native.Texts) -join "`f") | Should -Be (@($both.PowerShell.Texts) -join "`f")
        (@($both.Native.Requeued) -join "|") | Should -Be (@($both.PowerShell.Requeued) -join "|")
        @($both.Native.Dropped).Count | Should -Be @($both.PowerShell.Dropped).Count
    }

    function script:newMixedFolder {
        # Excel・Word・PowerPoint・テキスト・PDF と、場所の名前・中身の変わった形を並べた置き場
        param ([string]$dir)
        newBookTsv $dir "見積.xlsx" "見積" "品名`t数量`r`n鉛筆`t3`r`n"
        newBookTsv $dir "見積.xlsx" "売上[図形]" "B2`t注意`r`n"
        newBookTsv $dir "見積.xlsx" "売上[コメント]" "C3`t確認`r`n"
        newBookTsv $dir "見積.xlsx" "売上[ヘッダー・フッター]" "社外秘`r`n"
        newBookTsv $dir "見積.xlsx" "a_b%c" "下線と百分率`r`n"
        newBookTsv $dir "見積.xlsx" "x`"y:z" "引用符とコロン`r`n"
        newBookTsv $dir "100%.xlsm" "Sheet1" "百分率の名前`n改行が LF`rCR だけ"
        newBookTsv $dir "UPPER.XLSX" "S" "大文字の拡張子"
        newBookTsv $dir "報告.docx" "ページ001" "本文 1`r`n"
        newBookTsv $dir "報告.docx" "ページ003[コメント]" "コメント`r`n"
        newBookTsv $dir "報告.docx" "ページ003[埋め込み2]" "埋め込みの中`r`n"
        newBookTsv $dir "報告.docx" "脚注" "脚注の文`r`n"
        newBookTsv $dir "報告.docx" "ヘッダー・フッター" "ヘッダー`r`n"
        newBookTsv $dir "報告.docx" "文書" "文書`r`n"
        newBookTsv $dir "報告.docx" "本文" "本文`r`n"
        newBookTsv $dir "報告.docx" "ページ1" "桁の違う番号`r`n"
        newBookTsv $dir "発表.pptx" "スライド001" "表題`r`n"
        newBookTsv $dir "発表.pptx" "スライド002（非表示）" "隠した`r`n"
        newBookTsv $dir "発表.pptx" "スライド003_ノート" "メモ`r`n"
        newBookTsv $dir "発表.pptx" "スライド004[図形]" "図形の文字`r`n"
        newBookTsv $dir "発表.pptx" "スライドマスター" "マスター`r`n"
        newBookTsv $dir "発表.pptx" "ノートマスター" "ノートの型`r`n"
        newBookTsv $dir "メモ.txt" "本文" ("区切り" + [char]0x1C + [char]0x1E + "を除く`r`n空の行の前`r`n`r`n")
        newBookTsv $dir "資料.pdf" "ページ001" "PDF の 1 ページ`r`n"
        newBookTsv $dir "資料.pdf" "ページ002" ""
        newBookTsv $dir "古い.xls" "旧" ("制御" + [char]0x01 + "文字`t%41`r`n")
        # 製品が作らない名前（大文字の固定名・種類）も、名前から場所に戻す決まりは同じ
        $odd = Join-Path $dir "変な名前.docx"
        [void][System.IO.Directory]::CreateDirectory($odd)
        [System.IO.File]::WriteAllText("$odd\PAGE_007.tsv", "大文字の固定名`r`n", ${utf8Bom})
        [System.IO.File]::WriteAllText("$odd\x[SHAPE].tsv", "大文字の種類`r`n", ${utf8Bom})
        [System.IO.File]::WriteAllText("$odd\y[embed].tsv", "番号の無い埋め込み`r`n", ${utf8Bom})
        [System.IO.File]::WriteAllText("$odd\z[shape3].tsv", "番号の付いた図形`r`n", ${utf8Bom})
        # 元のファイルのフォルダでないもの（入れない・消さない）
        [void][System.IO.Directory]::CreateDirectory("$dir\サブ.xlsx\下")
        [System.IO.File]::WriteAllText("$dir\サブ.xlsx\S.tsv", "下のフォルダがある`r`n", ${utf8Bom})
        [void][System.IO.Directory]::CreateDirectory("$dir\本物のフォルダ")
        [System.IO.File]::WriteAllText("$dir\本物のフォルダ\S.tsv", "拡張子で終わらない`r`n", ${utf8Bom})
    }
}

Describe "本文の組み立て: C# の道と PowerShell の道が同じ本文インデックスを作る" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:savedState = $script:nativeCoreState
        $script:savedDisabled = $script:nativeCoreDisabled
        setNativeCoreEnabled $true
        (getNativeCoreStatus).Reason | Should -Be "loaded"
    }
    AfterAll {
        $script:nativeCoreState = $script:savedState
        $script:nativeCoreDisabled = $script:savedDisabled
    }

    It "種類ごと・場所の名前ごとに、作りたての本文インデックスが同じ" {
        $dir = Join-Path $TestDrive "mixed"
        newMixedFolder $dir
        $both = invokeBothWays $dir
        $both.Built | Should -Be $true
        assertSame $both
        $both.Native.Books | Should -Be 9
        # 元のファイルのフォルダでないものは残る
        $both.NativeFiles.Contains("\サブ.xlsx\S.tsv") | Should -Be $true
        $both.NativeFiles.Contains("\本物のフォルダ\S.tsv") | Should -Be $true
    }

    It "前の本文インデックスとまぜる（入れ替える・足す・外す・変わらないファイルは書き直さない）" {
        $dir = Join-Path $TestDrive "merge"
        foreach ($i in 1..6) { newBookTsv $dir ("資料{0}.xlsx" -f $i) "S" (("行 $i " + ("あ" * 600)) + "`r`n単価 $i`r`n") }
        newBookTsv $dir "報告.docx" "ページ001" "文書`r`n"
        [void](convertFolderToContentIndex $dir $dir @() $true 2048)
        newBookTsv $dir "資料1.xlsx" "S" "更新した単価`r`n"
        newBookTsv $dir "資料7.xlsx" "S" "足した`r`n"
        newBookTsv $dir "報告.docx" "ページ002" "入れ替えた`r`n"
        $both = invokeBothWays $dir @("資料3.xlsx", "資料4.xlsx", "無い.xlsx") 2048
        $both.Built | Should -Be $true
        assertSame $both
        $both.Native.Written | Should -BeLessThan $both.Native.Files
    }

    It "元のファイルが全部無くなったファイルは消す" {
        $dir = Join-Path $TestDrive "gone"
        newBookTsv $dir "A.xlsx" "S" "a`r`n"
        newBookTsv $dir "B.docx" "ページ001" "b`r`n"
        [void](convertFolderToContentIndex $dir $dir @() $true)
        $both = invokeBothWays $dir @("B.docx")
        $both.Built | Should -Be $true
        assertSame $both
        $both.NativeFiles.Contains("\content_index.docx.001.tsv") | Should -Be $false
    }

    It "分けた塊のファイル（版 3）の元のファイルを入れ替えると、どの番号のファイルからも外して入れ直す" {
        $dir = Join-Path $TestDrive "split3"
        $mark = [string]${contentIndexMark}
        $chunk = "$mark ファイル名=大.xlsx`n$mark 種類=Excel`n$mark シート=S`n$mark 対象=本文`n大きい行`n"
        [void][System.IO.Directory]::CreateDirectory($dir)
        writeContentIndexFile "$dir\content_index.xlsx.001.tsv" (convertToContentIndexText @(@{ Name = "小.xlsx"; Block = "$mark ファイル名=小.xlsx`n$mark 種類=Excel`n$mark シート=S`n$mark 対象=本文`n小さい`n" }))
        writeContentIndexFile "$dir\content_index.xlsx.002.tsv" ("$mark 版=${contentIndexSplitVersion}`n" + $chunk)
        writeContentIndexFile "$dir\content_index.xlsx.003.tsv" ("$mark 版=${contentIndexSplitVersion}`n" + $chunk.Replace("大きい行", "続き"))
        newBookTsv $dir "大.xlsx" "S" "小さくなった`r`n"
        $both = invokeBothWays $dir
        $both.Built | Should -Be $true
        assertSame $both
    }

    It "空の前のファイル・番号が 4 桁のファイル・本文インデックスでない名前のファイルも同じに扱う" {
        $dir = Join-Path $TestDrive "oddparts"
        newBookTsv $dir "A.xlsx" "S" "a`r`n"
        [System.IO.File]::WriteAllText("$dir\content_index.xlsx.0002.tsv", "", [System.Text.UnicodeEncoding]::new($false, $true))
        [System.IO.File]::WriteAllText("$dir\content_index.xlsx.x01.tsv", "x", [System.Text.UnicodeEncoding]::new($false, $true))
        $both = invokeBothWays $dir
        $both.Built | Should -Be $true
        assertSame $both
    }

    It "C# が組み立てないとき（<label>）は PowerShell の道でやり直し、結果は同じ" -TestCases @(
        @{ label = "前のファイルの版が違う"; kind = "version" }
        @{ label = "前のファイルが検索の上限を超える"; kind = "oversize" }
        @{ label = "新しく入れる元のファイルが検索の上限を超える"; kind = "large" }
        @{ label = "場所の番号が整数にできない"; kind = "number" }
    ) {
        param ($kind)
        $dir = Join-Path $TestDrive "fallback-$kind"
        newBookTsv $dir "A.xlsx" "S" "a`r`n"
        # 上限は、この It の中だけで小さくする（呼んだ関数は、この値を見る）
        switch ($kind) {
            "version" { writeContentIndexFile "$dir\content_index.xlsx.001.tsv" "$([string]${contentIndexMark}) 版=9`n" }
            "oversize" {
                writeContentIndexFile "$dir\content_index.xlsx.001.tsv" (convertToContentIndexText @(@{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = ("い" * 400) }) }))
                ${contentIndexSearchMaxBytes} = 512
            }
            "large" {
                newBookTsv $dir "大.xlsx" "S" (("う" * 300) + "`r`n" + ("え" * 300) + "`r`n")
                ${contentIndexSearchMaxBytes} = 1024
            }
            "number" { newBookTsv $dir "B.docx" "ページ99999999999" "桁あふれ`r`n" }
        }
        $both = invokeBothWays $dir
        $both.Built | Should -Be $false
        assertSame $both
    }

    It "地域の設定が <culture> でも同じ（並べ方・大文字と小文字）" -TestCases @(
        @{ culture = "en-US" }
        @{ culture = "tr-TR" }
    ) {
        param ($culture)
        $dir = Join-Path $TestDrive "culture-$culture"
        newMixedFolder $dir
        foreach ($name in @("iota.xlsx", "Iota.docx", "ıi.xlsx", "İI.xlsx", "a-b.xlsx", "ab.xlsx", "B.xlsx")) { newBookTsv $dir $name "Sheet" "$name`r`n" }
        $thread = [System.Threading.Thread]::CurrentThread
        $saved = $thread.CurrentCulture
        try {
            $thread.CurrentCulture = [System.Globalization.CultureInfo]::new($culture)
            $both = invokeBothWays $dir
            $seen = $thread.CurrentCulture.Name
        } finally {
            $thread.CurrentCulture = $saved
        }
        $seen | Should -Be $culture
        $both.Built | Should -Be $true
        assertSame $both
    }

    It "足す・入れ替える・外すを乱数で繰り返しても、毎回同じ（種 <seed>）" -TestCases @(
        @{ seed = 1 }
        @{ seed = 2 }
        @{ seed = 3 }
    ) {
        param ($seed)
        $random = [System.Random]::new($seed)
        $cs = Join-Path $TestDrive "random-$seed-cs"
        $ps = Join-Path $TestDrive "random-$seed-ps"
        [void][System.IO.Directory]::CreateDirectory($cs)
        [void][System.IO.Directory]::CreateDirectory($ps)
        $names = @("甲.xlsx", "乙.xlsx", "丙.docx", "丁.pptx", "戊.txt", "己.pdf", "庚.xlsm", "辛.docx", "壬.xlsx", "癸.csv")
        $places = @{ ".xlsx" = @("S1", "S2[図形]"); ".xlsm" = @("S1"); ".docx" = @("ページ001", "ページ002[コメント]"); ".pptx" = @("スライド001", "スライド001_ノート"); ".txt" = @("本文"); ".csv" = @("本文"); ".pdf" = @("ページ001") }
        $core = getNativeCore
        for ($step = 1; $step -le 8; $step++) {
            $remove = New-Object System.Collections.Generic.List[string]
            foreach ($name in $names) {
                $dice = $random.Next(4)
                if ($dice -eq 0) {
                    $remove.Add($name)
                } elseif ($dice -eq 1) {
                    $extension = [System.IO.Path]::GetExtension($name)
                    foreach ($place in $places[$extension]) {
                        $text = (("行 $step " + ("お" * $random.Next(1, 300))) + "`r`n") * $random.Next(1, 4)
                        foreach ($root in @($cs, $ps)) { newBookTsv $root $name $place $text }
                    }
                }
            }
            $built = buildNativeContentIndex $core (newContentIndexRequestFields $cs $cs $remove.ToArray() 4096)
            $built | Should -Not -BeNullOrEmpty -Because "手順 $step"
            $native = convertFolderToContentIndex $cs $cs $remove.ToArray() $true 4096
            setNativeCoreEnabled $false
            try {
                $power = convertFolderToContentIndex $ps $ps $remove.ToArray() $true 4096
            } finally {
                setNativeCoreEnabled $true
            }
            assertSame @{ Native = $native; PowerShell = $power; NativeFiles = (readFolderBytes $cs); PowerShellFiles = (readFolderBytes $ps) }
        }
    }
}
