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
        # C# が組み立てずに PowerShell の道へ戻したら（buildNativeContentIndex の Done が偽）、Built が $false。
        # lockRel を渡すと、両方の写しのそのファイル（置き場からの相対パス）を共有なしで開いたままにしてまとめる（読めないファイル）
        param ([string]$source, [string[]]$removeBooks = @(), [long]$maxBytes = ${contentIndexFileMaxBytes}, [string]$lockRel = "")
        $a = "$source-cs"
        $b = "$source-ps"
        copyFolder $source $a
        copyFolder $source $b
        $locks = New-Object System.Collections.Generic.List[System.IDisposable]
        try {
            if ($lockRel) {
                foreach ($root in @($a, $b)) { $locks.Add([System.IO.File]::Open($root + $lockRel, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)) }
            }
            $core = getNativeCore
            $built = [bool](buildNativeContentIndex $core (newContentIndexRequestFields $a $a $removeBooks $maxBytes)).Done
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
        } finally {
            foreach ($lock in $locks) { $lock.Dispose() }
        }
        return @{ Built = $built; Native = $native; PowerShell = $ps; NativeError = $nativeError; PowerShellError = $psError; NativeFiles = (readFolderBytes $a); PowerShellFiles = (readFolderBytes $b) }
    }

    function script:moveBooksToMemory {
        # フォルダ folder の直下の元のファイルごとのフォルダ（<元のファイル名>\<場所>.tsv）を読み、本文のまとめにメモリで渡す形
        # （convertFolderToContentIndex の memoryBooks）にして返し、読んだフォルダを消す
        param ([string]$folder)
        $books = New-Object System.Collections.Generic.List[hashtable]
        foreach ($sub in [System.IO.Directory]::GetDirectories($folder)) {
            if (!(testIndexBookDir $sub)) { continue }
            $places = New-Object System.Collections.Generic.List[hashtable]
            foreach ($path in [System.IO.Directory]::GetFiles($sub, "*.tsv")) {
                $places.Add(@{ Place = (convertIndexFileNameToPlace ([System.IO.Path]::GetFileNameWithoutExtension($path))); Text = [System.IO.File]::ReadAllText($path) })
            }
            $books.Add(@{ Name = [System.IO.Path]::GetFileName($sub); Places = $places.ToArray() })
            [System.IO.Directory]::Delete($sub, $true)
        }
        return , $books.ToArray()
    }

    function script:invokeMemoryWays {
        # 置き場 source を 3 つに写し、1 つは置き場の TSV のまま C# の道で、残りの 2 つは元のファイルごとのフォルダを読んでメモリの本文にし（moveBooksToMemory）、
        # C# の道と PowerShell の道でまとめる。@{ Disk（置き場の TSV のときの assertSame の形）; Memory（メモリで渡したときの C# と PowerShell）; MemoryBuilt } を返す
        param ([string]$source, [string[]]$removeBooks = @(), [long]$maxBytes = ${contentIndexFileMaxBytes})
        $disk = invokeBothWays $source $removeBooks $maxBytes
        $a = "$source-mcs"
        $b = "$source-mps"
        copyFolder $source $a
        copyFolder $source $b
        $memoryA = moveBooksToMemory $a
        $memoryB = moveBooksToMemory $b
        $core = getNativeCore
        $built = [bool](buildNativeContentIndex $core (newContentIndexRequestFields $a $a $removeBooks $maxBytes $memoryA)).Done
        $native = convertFolderToContentIndex $a $a $removeBooks $true $maxBytes $memoryA
        setNativeCoreEnabled $false
        try {
            $ps = convertFolderToContentIndex $b $b $removeBooks $true $maxBytes $memoryB
        } finally {
            setNativeCoreEnabled $true
        }
        $memory = @{ Native = $native; PowerShell = $ps; NativeError = ""; PowerShellError = ""; NativeFiles = (readFolderBytes $a); PowerShellFiles = (readFolderBytes $b) }
        return @{ Disk = $disk; Memory = $memory; MemoryBuilt = $built }
    }

    function script:assertMemorySame {
        # メモリで渡した C# と PowerShell の道が同じで、置き場の TSV で渡したときとも同じ（ファイルの中身と戻り値）
        param ($ways)
        assertSame $ways.Memory
        assertSame @{ Native = $ways.Memory.Native; PowerShell = $ways.Disk.PowerShell; NativeError = ""; PowerShellError = ""; NativeFiles = $ways.Memory.NativeFiles; PowerShellFiles = $ways.Disk.PowerShellFiles }
    }

    function script:assertSame {
        param ($both)
        # 文字列は序数で比べる（Should -Be・-BeExactly はカルチャの比べで、ソフトハイフンなどだけが違う文字列を同じとみなすため）
        $sameOrdinal = { param ($a, $b, $because) [string]::CompareOrdinal([string]$a, [string]$b) | Should -Be 0 -Because $because }
        & $sameOrdinal (@($both.NativeFiles.Keys) -join "|") (@($both.PowerShellFiles.Keys) -join "|") "ファイルの並び"
        foreach ($name in $both.PowerShellFiles.Keys) {
            & $sameOrdinal $both.NativeFiles[$name] $both.PowerShellFiles[$name] $name
        }
        # 例外の文言の中のパスは、写しの名前（-cs・-ps）だけが違う
        & $sameOrdinal ($both.NativeError -replace '-(cs|ps)(?=\\)', '') ($both.PowerShellError -replace '-(cs|ps)(?=\\)', '') "例外の文言"
        if ($both.PowerShellError) {
            return
        }
        foreach ($key in @("Books", "Tsv", "Chars", "Files", "Written")) {
            $both.Native[$key] | Should -Be $both.PowerShell[$key] -Because $key
        }
        & $sameOrdinal (@($both.Native.Texts) -join "`f") (@($both.PowerShell.Texts) -join "`f") "Texts"
        & $sameOrdinal (@($both.Native.Requeued) -join "|") (@($both.PowerShell.Requeued) -join "|") "Requeued"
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
        # 改行の後ろが、カルチャの比べ方で無視される文字（ソフトハイフン U+00AD）で終わる中身
        newBookTsv $dir "幅なし.xlsx" "S" ("行`r`n" + [char]0x00AD)
        # 全角と半角・カタカナとひらがなだけが違う名前（大文字と小文字を区別しない比べ方でも別の名前）
        foreach ($name in @("ＡＢＣ.xlsx", "ABC.xlsx", "ｶﾅ.xlsx", "カナ.xlsx", "かな.xlsx")) { newBookTsv $dir $name "S" "$name`r`n" }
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
        $both.Native.Books | Should -Be 15
        $both.Native.Native | Should -Be "built"
        $both.PowerShell.Native | Should -Be ""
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

    It "名前が <case> だけ違う 2 つの元のファイルも、C# の道で組み立て、PowerShell の道と同じ（足す順・場所の順・前のファイルへの入れ替え）" -TestCases @(
        @{ case = "ハイフン"; first = "a-b.xlsx"; second = "ab.xlsx" }
        @{ case = "ソフトハイフン"; first = "ab.xlsx"; second = "a$([char]0xAD)b.xlsx" }
        @{ case = "全角半角"; first = "A1.xlsx"; second = "$([char]0xFF21)$([char]0xFF11).xlsx" }
        @{ case = "ひらがなとカタカナ"; first = "あ.xlsx"; second = "ア.xlsx" }
        @{ case = "アクセント"; first = "e.xlsx"; second = "$([char]0xE9).xlsx" }
        @{ case = "ß と ss"; first = "strasse.xlsx"; second = "stra$([char]0xDF)e.xlsx" }
        @{ case = "NFD と NFC"; first = "e$([char]0x301).xlsx"; second = "$([char]0xE9).xlsx" }
    ) {
        param ($case, $first, $second)
        $dir = Join-Path $TestDrive ("names-" + [guid]::NewGuid().ToString("N"))
        # 場所が交互に並ぶ形（first は A・B、second は A・C）
        newBookTsv $dir $first "A" "一の単価`r`n"
        newBookTsv $dir $first "B" "二の単価`r`n"
        newBookTsv $dir $second "A" "三の単価`r`n"
        newBookTsv $dir $second "C" "四の単価`r`n"
        $both = invokeBothWays $dir
        $both.Built | Should -Be $true
        assertSame $both
        $both.Native.Books | Should -Be 2
        # 前のファイルにある片方だけを入れ替え（どちらの向きも）、ほかの元のファイルを足す
        foreach ($target in @($first, $second)) {
            $next = Join-Path $TestDrive ("names-next-" + [guid]::NewGuid().ToString("N"))
            copyFolder "$dir-cs" $next
            newBookTsv $next $target "A" "入れ替えた`r`n"
            newBookTsv $next "z.xlsx" "S" "足した`r`n"
            $both = invokeBothWays $next
            $both.Built | Should -Be $true -Because $target
            assertSame $both
            $both.Native.Books | Should -Be 3 -Because $target
        }
    }

    It "C# が組み立てないとき（<label>）は PowerShell の道でやり直し、結果は同じ" -TestCases @(
        @{ label = "前のファイルの版が違う"; kind = "version" }
        @{ label = "前のファイルが検索の上限を超える"; kind = "oversize" }
        @{ label = "新しく入れる元のファイルが検索の上限を超える（TSV が上限の半分を超え、読まずに戻す）"; kind = "large" }
        @{ label = "新しく入れる元のファイルが検索の上限を超える（ASCII だけで TSV は上限の半分以下。組み立ててから戻す）"; kind = "largeascii" }
        @{ label = "場所の番号が整数にできない"; kind = "number" }
        @{ label = "同じ番号の前のファイルが 2 つ（001 と 0001）"; kind = "duplicate" }
        @{ label = "前のファイルの形が崩れている（ファイル名の行に改行が無い）"; kind = "broken" }
        @{ label = "前のファイルの番号が整数の上限で、次の番号が作れない"; kind = "maxnumber" }
        @{ label = "並べ替えの鍵が序数の比べでも同じ（同じ元のファイルに、同じ場所になる TSV が 2 つ）"; kind = "samekey" }
        @{ label = "TSV を読めない（ほかが共有なしで開いている。C# が例外）"; kind = "lock" }
    ) {
        param ($kind)
        $dir = Join-Path $TestDrive "fallback-$kind"
        newBookTsv $dir "A.xlsx" "S" "a`r`n"
        $maxBytes = ${contentIndexFileMaxBytes}
        $lockRel = ""
        $mark = [string]${contentIndexMark}
        $oldBook = { param ($name) convertToContentIndexText @(@{ Name = $name; Places = @(@{ Place = "S"; Text = "前`n" }) }) }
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
            "largeascii" {
                # TSV は約 490 バイト（上限 1024 の半分以下）だが、UTF-16 のまとまりは上限を超える
                newBookTsv $dir "大.xlsx" "S" (("a" * 480) + "`r`n")
                ${contentIndexSearchMaxBytes} = 1024
                [System.IO.FileInfo]::new("$dir\大.xlsx\S.tsv").Length | Should -BeLessOrEqual 512
            }
            "number" { newBookTsv $dir "B.docx" "ページ99999999999" "桁あふれ`r`n" }
            "duplicate" {
                writeContentIndexFile "$dir\content_index.xlsx.001.tsv" (& $oldBook "B.xlsx")
                writeContentIndexFile "$dir\content_index.xlsx.0001.tsv" (& $oldBook "C.xlsx")
            }
            "broken" { writeContentIndexFile "$dir\content_index.xlsx.001.tsv" "$mark 版=${contentIndexVersion}`n$mark ファイル名=古い.xlsx" }
            "maxnumber" {
                writeContentIndexFile "$dir\content_index.xlsx.2147483647.tsv" (& $oldBook "B.xlsx")
                $maxBytes = 16
            }
            "samekey" {
                # 製品の名前（toIndexFileName）の TSV と、場所の名前をそのまま書いた TSV は、どちらも場所「ページ001」に戻り、鍵が同じになる
                newBookTsv $dir "B.docx" "ページ001" "製品の名前`r`n"
                [System.IO.File]::WriteAllText("$dir\B.docx\ページ001.tsv", "そのままの名前`r`n", ${utf8Bom})
                [System.IO.File]::Exists("$dir\B.docx\$(toIndexFileName "ページ001")") | Should -Be $true
                (toIndexFileName "ページ001") | Should -Not -Be "ページ001.tsv"
            }
            "lock" { $lockRel = "\A.xlsx\S.tsv" }
        }
        $both = invokeBothWays $dir @() $maxBytes $lockRel
        $both.Built | Should -Be $false
        assertSame $both
        if (!$both.PowerShellError) {
            $both.Native.Native | Should -Be "fallback"
            $both.Native.NativeReason | Should -Not -BeNullOrEmpty
        }
        if ($kind -eq "samekey") {
            $both.Native.NativeReason | Should -Match "並びが決まらない"
        }
    }

    It "publishIndexFolders は、高速化モジュールを使わずにまとめたフォルダの理由をログに 1 行（色なし）出し、同じフォルダ・理由は 1 回の作成で 1 行だけ" {
        Mock writeIndexerLog {}
        $root = Join-Path $TestDrive "publish-log"
        $index = "$root\index"
        $put = {
            # A は組み立てる。B は TSV が検索の上限の半分を超える（塊に分けるかもしれない）ので PowerShell の道でやり直す
            newBookTsv "$index\A" "A.xlsx" "S" "a`r`n"
            newBookTsv "$index\B" "大.xlsx" "S" (("う" * 300) + "`r`n" + ("え" * 300) + "`r`n")
            $pending = New-Object 'System.Collections.Generic.Dictionary[string,object]'
            $pending["$index\A"] = @()
            $pending["$index\B"] = @()
            return $pending
        }
        # 上限は、この It の中だけで小さくする（呼んだ関数は、この値を見る）
        ${contentIndexSearchMaxBytes} = 1024
        resetContentIndexFallbackLog
        $result = publishIndexFolders (& $put) $index
        $result.Count | Should -Be 2
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It -ParameterFilter { $text -like "*高速化モジュールを使わずにまとめました（B）: *" -and !$color -and $text -notmatch 'C#|PowerShell' }
        # 同じ作成の中で、もう一度まとめても出さない。作成の始めに空にすると、また出す
        [void](publishIndexFolders (& $put) $index)
        Should -Invoke writeIndexerLog -Times 1 -Exactly -Scope It
        resetContentIndexFallbackLog
        [void](publishIndexFolders (& $put) $index)
        Should -Invoke writeIndexerLog -Times 2 -Exactly -Scope It
    }

    It "地域の設定が <culture> でも同じ（並べ方・大文字と小文字）" -TestCases @(
        @{ culture = "en-US" }
        @{ culture = "tr-TR" }
        @{ culture = "de-DE" }
        @{ culture = "sv-SE" }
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

    It "メモリで渡した本文も、C# の道と PowerShell の道で同じで、置き場の TSV で渡したときと同じ（<case>）" -TestCases @(
        @{ case = "作りたて" }
        @{ case = "前の本文インデックスとまぜる" }
        @{ case = "名前がハイフンだけ違う" }
    ) {
        param ($case)
        $dir = Join-Path $TestDrive ("memory-" + [guid]::NewGuid().ToString("N"))
        $remove = @()
        $maxBytes = ${contentIndexFileMaxBytes}
        switch ($case) {
            "作りたて" { newMixedFolder $dir }
            "前の本文インデックスとまぜる" {
                foreach ($i in 1..6) { newBookTsv $dir ("資料{0}.xlsx" -f $i) "S" (("行 $i " + ("あ" * 600)) + "`r`n単価 $i`r`n") }
                [void](convertFolderToContentIndex $dir $dir @() $true 2048)
                newBookTsv $dir "資料1.xlsx" "S" "更新した単価`r`n"
                newBookTsv $dir "資料7.xlsx" "S" "足した`r`n"
                $remove = @("資料3.xlsx")
                $maxBytes = 2048
            }
            "名前がハイフンだけ違う" {
                newBookTsv $dir "a-b.xlsx" "A" "一`r`n"
                newBookTsv $dir "a-b.xlsx" "B" "二`r`n"
                newBookTsv $dir "ab.xlsx" "A" "三`r`n"
                newBookTsv $dir "ab.xlsx" "C" "四`r`n"
            }
        }
        $ways = invokeMemoryWays $dir $remove $maxBytes
        $ways.Disk.Built | Should -Be $true
        $ways.MemoryBuilt | Should -Be $true
        assertMemorySame $ways
        $ways.Memory.Native.Native | Should -Be "built"
    }

    It "メモリで渡した本文が検索の上限に近いときも、C# は組み立てずに PowerShell の道でやり直し、結果は置き場の TSV のときと同じ" {
        $dir = Join-Path $TestDrive "memory-large"
        newBookTsv $dir "A.xlsx" "S" "a`r`n"
        newBookTsv $dir "大.xlsx" "S" (("う" * 300) + "`r`n" + ("え" * 300) + "`r`n")
        # 上限は、この It の中だけで小さくする（呼んだ関数は、この値を見る）
        ${contentIndexSearchMaxBytes} = 1024
        $ways = invokeMemoryWays $dir
        $ways.Disk.Built | Should -Be $false
        $ways.MemoryBuilt | Should -Be $false
        assertMemorySame $ways
        $ways.Memory.Native.NativeReason | Should -Be $ways.Disk.Native.NativeReason
    }

    It "同じ名前の前の回の残りのフォルダ（大文字と小文字だけ違う）は読まずに消し、メモリの本文を入れる。場所の無いメモリの本文は、残りのフォルダを消すだけ" {
        $dir = Join-Path $TestDrive "memory-stale"
        # 前の本文インデックスに 空.xlsx がある。前の回の残りのフォルダは a.XLSX（メモリの A.xlsx と大文字と小文字だけ違う）と 空.xlsx
        newBookTsv $dir "空.xlsx" "S" "前の空`r`n"
        [void](convertFolderToContentIndex $dir $dir @() $true)
        newBookTsv $dir "a.XLSX" "古い" "古い a`r`n"
        newBookTsv $dir "空.xlsx" "S" "古い空`r`n"
        newBookTsv $dir "B.docx" "ページ001" "b`r`n"
        $memory = @(
            @{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "新しい a`r`n" }) }
            @{ Name = "空.xlsx"; Places = @() }
        )
        $a = "$dir-cs"
        $b = "$dir-ps"
        copyFolder $dir $a
        copyFolder $dir $b
        $native = convertFolderToContentIndex $a $a @() $true ${contentIndexFileMaxBytes} $memory
        setNativeCoreEnabled $false
        try {
            $ps = convertFolderToContentIndex $b $b @() $true ${contentIndexFileMaxBytes} $memory
        } finally {
            setNativeCoreEnabled $true
        }
        $both = @{ Native = $native; PowerShell = $ps; NativeError = ""; PowerShellError = ""; NativeFiles = (readFolderBytes $a); PowerShellFiles = (readFolderBytes $b) }
        assertSame $both
        $native.Native | Should -Be "built"
        # 残りのフォルダは消え、TSV は B.docx も含めて残らない。前の本文インデックスの 空.xlsx はそのまま
        @($both.NativeFiles.Keys | Where-Object { $_ -notlike "\content_index.*" }).Count | Should -Be 0
        $text = $native.Texts -join ""
        $text | Should -Match "新しい a"
        $text | Should -Match "前の空"
        $text | Should -Not -Match "古い"
        $native.Books | Should -Be 3
    }

    It "同じ名前（大文字と小文字だけ違う）の元のファイルの本文をメモリで 2 つ渡すと、C# は組み立てず、どちらの道も同じ例外にする" {
        $dir = Join-Path $TestDrive "memory-duplicate"
        newBookTsv $dir "B.xlsx" "S" "b`r`n"
        $memory = @(
            @{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "一`r`n" }) }
            @{ Name = "a.XLSX"; Places = @(@{ Place = "T"; Text = "二`r`n" }) }
        )
        $built = buildNativeContentIndex (getNativeCore) (newContentIndexRequestFields $dir $dir @() ${contentIndexFileMaxBytes} $memory)
        $built.Done | Should -Be $false
        $built.Reason | Should -Match "同じ名前"
        $errors = foreach ($enabled in $true, $false) {
            setNativeCoreEnabled $enabled
            try {
                try { [void](convertFolderToContentIndex $dir $dir @() $true ${contentIndexFileMaxBytes} $memory); "" } catch { $_.Exception.Message }
            } finally {
                setNativeCoreEnabled $true
            }
        }
        $errors[0] | Should -Match "同じ名前の元のファイルの本文がメモリで 2 つ"
        $errors[1] | Should -BeExactly $errors[0]
        # 何も書かず、置き場の TSV も残る
        [System.IO.File]::Exists("$dir\B.xlsx\$(toIndexFileName "S")") | Should -Be $true
        @([System.IO.Directory]::GetFiles($dir, "content_index.*")).Count | Should -Be 0
    }

    It "メモリで渡す本文の頼みの形が崩れている（<case>）ときは、C# は落ちずに組み立てない" -TestCases @(
        @{ case = "場所の並びが短い"; field = "MemoryPlaces"; value = @() }
        @{ case = "中身の並びが長い"; field = "MemoryTexts"; value = @("a", "b") }
        @{ case = "元のファイルの番号が範囲の外"; field = "MemoryPlaceBooks"; value = [int[]]@(1) }
        @{ case = "元のファイルの番号が負"; field = "MemoryPlaceBooks"; value = [int[]]@(-1) }
        @{ case = "元のファイル名が空"; field = "MemoryBookNames"; value = @("") }
    ) {
        param ($case, $field, $value)
        $dir = Join-Path $TestDrive ("memory-bad-" + [guid]::NewGuid().ToString("N"))
        newBookTsv $dir "B.xlsx" "S" "b`r`n"
        $fields = newContentIndexRequestFields $dir $dir @() ${contentIndexFileMaxBytes} @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "a`r`n" }) })
        $fields[$field] = $value
        $built = buildNativeContentIndex (getNativeCore) $fields
        $built.Done | Should -Be $false
        $built.Reason | Should -Not -Match "例外"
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
            $built.Done | Should -Be $true -Because "手順 $step"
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
