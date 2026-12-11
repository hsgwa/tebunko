# 照合が候補の行だけを本文インデックスの途中から読む道（scripts\native\MatchRange.cs。gram 索引の記録の表・場所の表を使う）のテスト
# （docs/design/search/speed.md「候補の行だけを読む」・docs/design/index-data/gram-index.md「記録の表（REC2）」「場所の表（PLA2）」）。
#   ・候補の行だけを読んだ結果（C# の部品）と、同じファイルの全部を照合した結果（PowerShell の道）が、ヒットの 8 項目の値と並び・総数・打ち切り・
#     飛ばしたファイルまで同じ（場所の境目・分けた塊の開始行・場所の除外・セル番地の行・最後の行に改行が無い・サロゲートペア・長い段落・上限で打ち切る語）
#   ・読めないとき（読む間に置き換わった・点が行の頭を指さない・BOM が無い・版が読めない・表が壊れている）は、全体を読んで照合する（結果は同じ）
#   ・途中から読んだ中身は、読んだ内容の使い回しに入れない
# C# の部品を読み込めた run（scripts\native\ に DLL を置いた run。CI の「DLL あり」）だけ流す。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:toText([string]$text) {
        return $text.Replace("{RS}", [string][char]0x1E).Replace("{LF}", "`n").Replace("{TAB}", "`t")
    }

    function script:writeRawIndexFile {
        # 文字列を、UTF-16LE の単位のまま（不正なサロゲートも置き換えずに）書く。bom が偽なら BOM を付けない。tail は最後に足すバイト
        param ([string]$path, [string]$text, [bool]$bom = $true, [byte[]]$tail = @())
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        $bytes = New-Object System.Collections.Generic.List[byte]
        if ($bom) { $bytes.Add(0xFF); $bytes.Add(0xFE) }
        foreach ($c in $text.ToCharArray()) { $bytes.AddRange([System.BitConverter]::GetBytes([uint16]$c)) }
        $bytes.AddRange($tail)
        [System.IO.File]::WriteAllBytes($path, $bytes.ToArray())
    }

    function script:putIndexText {
        # 本文インデックスのファイルを、フォルダを作ってから書く
        param ([string]$path, [string]$text)
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        writeContentIndexFile $path $text
    }

    function script:newRangeIndex {
        # 場所の端を集めたインデックス「営業」を作り、gram 索引を作る。@{ Index; Gram } を返す
        param ([string]$base)
        $index = "$base\index"
        $root = "$index\営業"
        # 1 つの場所に 64 行を超える行（点が場所の中にある）・点と点の間で変わる場所・開始行・図形（セル番地の行）・コメント・開いてよくない名前・
        # 「=」の無いメタ情報の行の無い本文・最後に改行が無い
        $body = (@(1..150 | ForEach-Object { if ($_ % 7 -eq 0) { "見積 行$_ 確定" } elseif ($_ % 11 -eq 0) { "abc ABC 行$_" } else { "行$_ 関係ない" } }) -join "{LF}")
        $short = (@(1..9 | ForEach-Object { "短い$_ 見積" }) -join "{LF}")
        writeRawIndexFile "$root\a\content_index.xlsx.001.tsv" (toText (
                "{RS} 版=2{LF}{RS} ファイル名=見積.xlsx{LF}{RS} 種類=Excel{LF}{RS} シート=S1{LF}{RS} 対象=本文{LF}$body{LF}" +
                "{RS} シート=S2{LF}{RS} 対象=本文{LF}$short{LF}" +
                "{RS} シート=S3{LF}{RS} 開始行=5{LF}{RS} 対象=本文{LF}$short{LF}" +
                "{RS} シート=S1{LF}{RS} 対象=図形{LF}A1{TAB}見積{LF}見積{TAB}x{LF}B2{TAB}見積 確定{LF}" +
                "{RS} シート=S1{LF}{RS} 対象=コメント{LF}C3{TAB}見積 コメント{LF}" +
                "{RS} ファイル名=x.hta{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}見積 開いてはいけない{LF}" +
                "{RS} ファイル名=表.xlsx{LF}{RS} シート=T{LF}{RS} 対象=本文{LF}$body{LF}見積 最後の行"))
        # テキストの長い段落（読む入れ物より長い行）・サロゲートペア・不正なサロゲート（点より前にも）・奇数の長さ（最後の半端なバイト）
        $surrogate = [char]::ConvertFromUtf32(0x20BB7)
        $long = ("あ" * 12000) + "見積 長い段落の中ほど" + ("い" * 12000)
        $lone = [string][char]0xD800
        $lines = @(1..80 | ForEach-Object { if ($_ -eq 3) { "壊れ$lone 文字 見積" } elseif ($_ % 9 -eq 0) { "$surrogate$surrogate 見積 $_" } else { "テキスト行$_" } })
        writeRawIndexFile "$root\b\content_index.txt.001.tsv" (toText (
                "{RS} 版=2{LF}{RS} ファイル名=メモ.txt{LF}{RS} 種類=テキスト{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}" + ($lines -join "{LF}") + "{LF}$long{LF}見積 末尾{LF}")) $true @(0x41)
        # 分けた塊（版 3。2 つ目からの塊に開始行がある）
        $splitBook = @{ Name = "ログ.csv"; Places = @(@{ Place = "本文"; Text = ((@(1..200 | ForEach-Object { "行$_ の見積 " + ("う" * 10) })) -join "`n") + "`n" }) }
        $chunks = splitContentIndexBookBlock $splitBook 4000 2000
        for ($i = 0; $i -lt $chunks.Count; $i++) {
            putIndexText "$root\c\$(getContentIndexFileName 'csv' ($i + 1))" (convertToContentIndexText @(@{ Name = "ログ.csv"; Block = $chunks[$i] }) ${contentIndexSplitVersion})
        }
        # 読めない版・版の行が無い（どちらも全部を照合する道が飛ばす）
        putIndexText "$root\d\content_index.xlsx.001.tsv" (toText "{RS} 版=999{LF}{RS} ファイル名=古い.xlsx{LF}{RS} シート=S{LF}{RS} 対象=本文{LF}$body{LF}")
        putIndexText "$root\e\content_index.xlsx.001.tsv" (toText "{RS} ファイル名=版なし.xlsx{LF}{RS} シート=S{LF}{RS} 対象=本文{LF}$body{LF}")
        # 表なしにする文書（版の行が 2 つ・場所の中に頭が RS の行・BOM が無い）
        putIndexText "$root\f\content_index.xlsx.001.tsv" (toText "{RS} 版=2{LF}{RS} ファイル名=版2つ.xlsx{LF}{RS} シート=S{LF}{RS} 対象=本文{LF}$body{LF}{RS} 版=2{LF}")
        putIndexText "$root\g\content_index.xlsx.001.tsv" (toText "{RS} 版=2{LF}{RS} ファイル名=印の行.xlsx{LF}{RS} シート=S{LF}{RS} 対象=本文{LF}$body{LF}{RS}見積 確定 印の行{LF}見積 印の後")
        writeRawIndexFile "$root\h\content_index.xlsx.001.tsv" (toText "{RS} 版=2{LF}{RS} ファイル名=BOMなし.xlsx{LF}{RS} シート=S{LF}{RS} 対象=本文{LF}$body{LF}") $false
        # 場所の中身の途中に、場所を開かないメタ情報の行（場所の中身の頭がその後ろにずれる）・正規表現の時間切れを起こす行
        putIndexText "$root\i\content_index.xlsx.001.tsv" (toText (
                "{RS} 版=2{LF}{RS} ファイル名=途中のメタ.xlsx{LF}{RS} シート=M{LF}{RS} 対象=本文{LF}見積 前{LF}{RS} foo=bar{LF}見積 後{LF}" + ("a" * 30) + "!{LF}見積 末行{LF}"))
        [void](updateGramIndexOf $index "$base\gram" "営業")
        return @{ Index = $index; Gram = "$base\gram" }
    }

    function script:formatRangeResult {
        # 結果を比べられる文字列にする（ヒットは 8 項目の名前・値・行番号の型。結果の欄も）
        param ($result)
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("SimpleMatch=$($result.SimpleMatch) Total=$($result.Total) Truncated=$($result.Truncated) HitTotal=$($result.HitTotal) CountTimeout=$($result.CountTimeout) Cancelled=$($result.Cancelled)")
        $lines.Add("Skipped=" + (@($result.Skipped | ForEach-Object { [System.IO.Path]::GetFileName([System.IO.Path]::GetDirectoryName($_)) }) -join ";"))
        foreach ($hit in $result.Hits) {
            $names = @($hit.PSObject.Properties.Name) -join ","
            $lines.Add(("{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}|{8}|{9}" -f $names, $hit.Root, $hit.RelPath, $hit.RelDir, $hit.FileName, $hit.Book, $hit.Location, $hit.LineNumber, $hit.LineNumber.GetType().Name, $hit.Line))
        }
        return $lines -join "`n"
    }

    function script:getRangedFiles {
        # gram 索引で絞った、照合するファイル（行まで引けたものは Range を持つ）
        param ([string]$word, [bool]$simple)
        return getGramContentIndexFiles $word $simple @($script:tree.Index) $script:tree.Index $script:tree.Gram
    }

    function script:removeRanges {
        # 照合するファイルの並びから Range を外した写し（全部を照合する道）
        param ([object[]]$files)
        return , @($files | ForEach-Object { $copy = $_.Clone(); $copy.Remove("Range"); $copy })
    }

    function script:invokeRanged {
        # native が $true なら C# の部品の道（Range を持つファイルは候補の行だけを読む）、$false なら PowerShell の道（全部を照合）で searchContentIndex を呼ぶ
        param ([bool]$native, [hashtable]$arguments)
        setNativeCoreEnabled $native
        try {
            return formatRangeResult (searchContentIndex @arguments)
        } catch {
            return "例外: $($_.Exception.Message)"
        } finally {
            setNativeCoreEnabled $true
        }
    }

    function script:assertSameAsFull {
        # 候補の行だけを読んだ結果が、同じファイルの全部を照合した結果と同じことを確かめ、結果を返す
        param ([hashtable]$arguments, [string]$because)
        $full = $arguments.Clone()
        $full.contentIndexFiles = removeRanges $arguments.contentIndexFiles
        $expected = invokeRanged $false $full
        $actual = invokeRanged $true $arguments
        $actual | Should -Be $expected -Because $because
        return $expected
    }

    function script:writeWindowIndex {
        # テキストの文書 1 つ（本文 text。頭に 5 行のメタ情報の行を付ける）と、語を含まない小さい文書 30 個のインデックスを作り、gram 索引を作る。
        # @{ Index; Gram; Path } を返す（文書が 1 つだけだと、語の 2-gram がどれもよく出る 2-gram になり、行まで引けない）
        param ([string]$base, [string]$text)
        $path = "$base\index\営業\w\content_index.txt.001.tsv"
        writeRawIndexFile $path ((toText "{RS} 版=2{LF}{RS} ファイル名=大きい.txt{LF}{RS} 種類=テキスト{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}") + $text)
        for ($i = 1; $i -le 30; $i++) {
            putIndexText "$base\index\営業\f$i\content_index.txt.001.tsv" (toText "{RS} 版=2{LF}{RS} ファイル名=埋め$i.txt{LF}{RS} 種類=テキスト{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}その他 $i 雑記{LF}")
        }
        [void](updateGramIndexOf "$base\index" "$base\gram" "営業")
        return @{ Index = "$base\index"; Gram = "$base\gram"; Path = $path }
    }

    function script:assertWindowCase {
        # tree の大きい文書が、語で行まで引けて候補の行だけを途中から読めること（全体を読む道に戻っていないこと）と、
        # 結果が全部を照合したものと同じことを確かめ、上限なしの結果を返す
        param ([hashtable]$tree, [string]$word)
        $saved = $script:tree
        $script:tree = $tree
        try {
            $files = getRangedFiles $word $true
            $ranged = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range })
            $ranged.Count | Should -Be 1
            $core = getNativeCore
            $pattern = [regex]::Escape($word)
            $request = newNativeMatchRequest $core ([regex]$pattern) ([regex]"(?m)$pattern") "lines" $null $null $null -1 $null 0 64
            matchNativeContentIndexRange $core $request $ranged[0] $null 0 $false 0 0 | Should -Not -BeNullOrEmpty -Because "途中から読めた（RangeFailed でない）"
            foreach ($limit in 3, 0) {
                $result = assertSameAsFull @{ word = $word; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; limit = $limit; workerCount = 1 } "上限 $limit"
            }
            return $result
        } finally {
            $script:tree = $saved
        }
    }
}

Describe "照合が候補の行だけを本文の途中から読む" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        $script:tree = newRangeIndex "$TestDrive\range"
        $script:rangePool = newContentIndexWorkerPool 3
    }

    AfterAll {
        if ($script:rangePool) { $script:rangePool.Close() }
        setNativeCoreEnabled $true
    }

    It "表を持てる文書だけが Range を持ち、表なしの文書（版の行が 2 つ・場所の中に頭が RS の行・BOM が無い）は持たない" {
        $files = getRangedFiles "見積" $true
        $files | Should -Not -BeNullOrEmpty
        $ranged = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range } | ForEach-Object { ($_.RelPath -split '\\')[1] } | Sort-Object -Unique)
        ($ranged -join ",") | Should -Be "a,b,c,d,e,i"
        $files.Gram.Ranged | Should -Be @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range }).Count
        # 列挙した要素そのもの（All）は書き換えない
        @($files.All | Where-Object { $_.ContainsKey("Range") }).Count | Should -Be 0
        # 途中から読めるのは、読める版の文書だけ（読めない版・版の行が無い文書は、全体を読む道に任せる）
        $core = getNativeCore
        $request = newNativeMatchRequest $core ([regex]"見積") ([regex]"(?m)見積") "lines" $null $null $null -1 $null 0 64
        $read = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range } | Where-Object { $null -ne (matchNativeContentIndexRange $core $request $_ $null 0 $false 0 0) } |
            ForEach-Object { ($_.RelPath -split '\\')[1] } | Sort-Object -Unique)
        ($read -join ",") | Should -Be "a,b,c,i"
    }

    It "「<word>」（文字どおり=<simple>・大小を区別=<case>）: 上限・並列・対象ファイル・図形とコメントの組み合わせで、全部を照合した結果と同じ" -ForEach @(
        foreach ($case in @(
                @("見積", $true, $false), @("見積 行", $true, $false), @("見積 確定", $true, $false), @("^見積", $false, $false), @("見積$", $false, $false),
                @("見積.*確定", $false, $false), @("\A見積", $false, $false), @("[^a]見積", $false, $false), @("見積\s確定", $false, $false),
                @("見積\z", $false, $false), @("abc", $true, $false), @("ABC", $true, $true), @("A1", $true, $false), @("見積 長い段落", $true, $false),
                @("$([char]::ConvertFromUtf32(0x20BB7)) 見積", $true, $false), @("文字 見積", $true, $false), @("見積 末尾", $true, $false), @("無い語", $true, $false))) {
            @{ word = $case[0]; simple = $case[1]; case = $case[2] }
        }
    ) {
        $files = getRangedFiles $word $simple
        if ($word -eq "無い語") {
            # 0 件の語は、候補が無いので照合するファイルも無い
            @($files.ContentIndexFiles).Count | Should -Be 0
            return
        }
        @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range }).Count | Should -BeGreaterThan 0
        foreach ($limit in 0, 1, 3, 1000) {
            foreach ($parallel in $false, $true) {
                $arguments = @{ word = $word; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $simple; limit = $limit; caseSensitive = $case; checkEvery = 1 }
                if ($parallel) { $arguments.pool = $script:rangePool; $arguments.taskBytes = 1 } else { $arguments.workerCount = 1 }
                [void](assertSameAsFull $arguments "上限 $limit・並列 $parallel")
            }
        }
        foreach ($filter in "*.xlsx", "!*.txt") {
            $arguments = @{ word = $word; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $simple; limit = 2; caseSensitive = $case; fileFilter = $filter; workerCount = 1 }
            [void](assertSameAsFull $arguments "対象ファイル $filter")
        }
        foreach ($shapes in @(@($false, $true), @($true, $false))) {
            $arguments = @{ word = $word; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $simple; caseSensitive = $case
                includeShapes = $shapes[0]; includeComments = $shapes[1]; workerCount = 1 }
            [void](assertSameAsFull $arguments "図形 $($shapes[0])・コメント $($shapes[1])")
        }
    }

    It "全部のファイルを照合した結果とも、当たりが同じ（読めない版の文書は飛ばす）" {
        $files = getRangedFiles "見積" $true
        $all = (getContentIndexFiles @($script:tree.Index)).ContentIndexFiles
        $ranged = invokeRanged $true @{ word = "見積"; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; workerCount = 1 }
        $full = invokeRanged $false @{ word = "見積"; contentIndexFiles = $all; simpleMatch = $true; workerCount = 1 }
        $ranged | Should -Be $full
        $full | Should -Match "Skipped=d;e"
        $full | Should -Match "\|S3\|5\|Int32\|短い1 見積"
        $full | Should -Match "(?m)\|見積 最後の行$"
    }

    It "候補に無い行は読まない（候補の記録から当たる行を外すと、その行は当たらない）" {
        $files = getRangedFiles "見積 末尾" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\b\*" })[0]
        $target.Range.Records.Length | Should -BeGreaterThan 0
        (formatRangeResult (searchContentIndex "見積 末尾" @($target) $true -workerCount 1)) | Should -Match "見積 末尾"
        $target.Range.Records = [int[]]@()
        (formatRangeResult (searchContentIndex "見積 末尾" @($target) $true -workerCount 1)) | Should -Not -Match "見積 末尾"
    }

    It "読む間に置き換わった（更新日時か大きさが索引と違う）ファイルは、全体を読んで照合する" {
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\a\*" })[0]
        $path = $target.Path
        $saved = [System.IO.File]::ReadAllBytes($path)
        $time = [System.IO.File]::GetLastWriteTimeUtc($path)
        try {
            # 前に場所を足す（候補の記録の番号がずれる）
            $old = [System.Text.Encoding]::Unicode.GetString($saved, 2, $saved.Length - 2)
            writeContentIndexFile $path ((toText "{RS} 版=2{LF}{RS} ファイル名=差し替え.xlsx{LF}{RS} シート=Z{LF}{RS} 対象=本文{LF}見積 差し替え{LF}") + $old.Substring($old.IndexOf("`n") + 1))
            $result = assertSameAsFull @{ word = "見積"; contentIndexFiles = @($target); simpleMatch = $true; workerCount = 1 } "置き換わった"
            $result | Should -Match "見積 差し替え"
        } finally {
            [System.IO.File]::WriteAllBytes($path, $saved)
            [System.IO.File]::SetLastWriteTimeUtc($path, $time)
        }
    }

    It "途中から読めないとき（<name>）は、全体を読んで照合する" -ForEach @(
        @{ name = "点が行の頭を指さない"; change = { param ($range) $range.Points[1] = $range.Points[1] + 1 } }
        @{ name = "候補の記録がファイルの行より後ろ"; change = { param ($range) $range.Records = [int[]]@(100000) } }
        @{ name = "点が足りない"; change = { param ($range) $range.Points = [int[]]@(0) } }
    ) {
        $core = getNativeCore
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\a\*" })[0]
        $target.Range.Points.Length | Should -BeGreaterThan 1
        $request = newNativeMatchRequest $core ([regex]"見積") ([regex]"(?m)見積") "lines" $null $null $null -1 $null 0 64
        matchNativeContentIndexRange $core $request $target $null 0 $false 0 0 | Should -Not -BeNullOrEmpty
        & $change $target.Range
        matchNativeContentIndexRange $core $request $target $null 0 $false 0 0 | Should -BeNullOrEmpty
        $result = assertSameAsFull @{ word = "見積"; contentIndexFiles = @($target); simpleMatch = $true; workerCount = 1 } $name
        $result | Should -Match "見積 行7 確定"
    }

    It "全体が読んだ内容の使い回しにあるファイルは、使い回しで照合し、途中から読んだ中身は使い回しに入れない" {
        $files = getRangedFiles "見積" $true
        $plain = invokeRanged $false @{ word = "見積"; contentIndexFiles = (removeRanges $files.ContentIndexFiles); simpleMatch = $true; workerCount = 1 }
        $cache = newTsvTextCache
        invokeRanged $true @{ word = "見積"; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; workerCount = 1; cache = $cache } | Should -Be $plain
        foreach ($file in @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range })) {
            $cache.Texts.ContainsKey($file.Path) | Should -Be $false
        }
        # 全体を読んで使い回しに入れた後は、使い回しを使う（結果は同じ）
        [void](invokeRanged $true @{ word = "見積"; contentIndexFiles = (removeRanges $files.ContentIndexFiles); simpleMatch = $true; workerCount = 1; cache = $cache })
        $cache.Texts.ContainsKey(@($files.ContentIndexFiles | Where-Object { $null -ne $_.Range })[0].Path) | Should -Be $true
        invokeRanged $true @{ word = "見積"; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; workerCount = 1; cache = $cache } | Should -Be $plain
    }

    It "中止（<when>）は、全部を照合する道と同じ所で止まる" -ForEach @(
        @{ when = "始めから"; after = 0 }
        @{ when = "作業を 2 つ受け取った後"; after = 2 }
    ) {
        $files = getRangedFiles "見積" $true
        $results = foreach ($native in $false, $true) {
            setNativeCoreEnabled $native
            try {
                $stop = [hashtable]::Synchronized(@{ Stop = ($after -eq 0) })
                $script:received = 0
                $list = if ($native) { $files.ContentIndexFiles } else { removeRanges $files.ContentIndexFiles }
                $result = searchContentIndex "見積" $list $true -pool $script:rangePool -taskBytes 1 -stopSignal $stop -onProgress {
                    param ($done, $total, $newHits)
                    $script:received++
                    if ($script:received -ge $after) { $stop.Stop = $true }
                }
                formatRangeResult $result
            } finally {
                setNativeCoreEnabled $true
            }
        }
        $results[1] | Should -Be $results[0]
        $results[0] | Should -Match "Cancelled=True"
    }

    It "記録の表が壊れた区画は、文書を頭から全部読む（記録の一覧で絞るのはそのまま。結果は同じ）" {
        $copy = "$TestDrive\range_broken"
        [void](New-Item -ItemType Directory $copy)
        Copy-Item -Recurse $script:tree.Gram "$copy\gram"
        $dir = "$copy\gram\営業"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            $position = $segment.Header.Parts[${gramPartRecordTable}].Offset
        } finally {
            closeGramSegments @($segment)
        }
        # 点の間隔を 0 にする（決まりに合わない）
        $stream = [System.IO.File]::Open("$dir\$($toc.Segments[0].Name)", [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
        try { [void]$stream.Seek($position, [System.IO.SeekOrigin]::Begin); $stream.Write([byte[]]@(0, 0, 0, 0), 0, 4) } finally { $stream.Dispose() }
        $cache = newGramSegmentCache
        $files = getGramContentIndexFiles "見積 末尾" $true @($script:tree.Index) $script:tree.Index "$copy\gram" -segmentCache $cache
        $files | Should -Not -BeNullOrEmpty
        $files.Gram.Records | Should -Not -BeNullOrEmpty
        @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range }).Count | Should -Be 0
        $item = @(getGramSegmentCacheItems $cache)[0]
        $item.Segment.TablesUnreadable | Should -Be $true
        # 覚えた区画は、次の検索で表を渡さない
        $again = getGramContentIndexFiles "見積 末尾" $true @($script:tree.Index) $script:tree.Index "$copy\gram" -segmentCache $cache
        @($again.ContentIndexFiles | Where-Object { $null -ne $_.Range }).Count | Should -Be 0
        [void](assertSameAsFull @{ word = "見積 末尾"; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; workerCount = 1 } "表が壊れた")
    }

    It "場所の中身の途中にある、場所を開かないメタ情報の行の前は場所の外（全体の照合と同じ）" {
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\i\*" })[0]
        $target | Should -Not -BeNullOrEmpty
        $result = assertSameAsFull @{ word = "見積"; contentIndexFiles = @($target); simpleMatch = $true; workerCount = 1 } "途中のメタ"
        $result | Should -Match "\|M\|1\|Int32\|見積 後"
        $result | Should -Match "\|M\|3\|Int32\|見積 末行"
        $result | Should -Not -Match "見積 前"
    }

    It "照合のときに頭の BOM が UTF-16LE でなければ、全体を読む道に任せる（大きさと更新日時は索引と同じ）" {
        $core = getNativeCore
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\a\*" })[0]
        $copy = "$TestDrive\bom_copy.tsv"
        $bytes = [System.IO.File]::ReadAllBytes($target.Path)
        $request = newNativeMatchRequest $core ([regex]"見積") ([regex]"(?m)見積") "lines" $null $null $null -1 $null 0 64
        foreach ($case in @(@{ Head = [byte[]](0xFF, 0xFE); Read = $true }, @{ Head = [byte[]](0xFE, 0xFF); Read = $false })) {
            $bytes[0] = $case.Head[0]; $bytes[1] = $case.Head[1]
            [System.IO.File]::WriteAllBytes($copy, $bytes)
            $item = $target.Clone()
            $item.Path = $copy
            $item.Ticks = [System.IO.File]::GetLastWriteTimeUtc($copy).Ticks
            $found = matchNativeContentIndexRange $core $request $item $null 0 $false 0 0
            ($null -ne $found) | Should -Be $case.Read
        }
    }

    It "読んだ後に更新日時が索引と違えば（大きさは同じ）、全体を読む道に任せる" {
        $core = getNativeCore
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\a\*" })[0]
        $request = newNativeMatchRequest $core ([regex]"見積") ([regex]"(?m)見積") "lines" $null $null $null -1 $null 0 64
        matchNativeContentIndexRange $core $request $target $null 0 $false 0 0 | Should -Not -BeNullOrEmpty
        $stale = $target.Clone()
        $stale.Ticks = $target.Ticks + 1
        matchNativeContentIndexRange $core $request $stale $null 0 $false 0 0 | Should -BeNullOrEmpty
    }

    It "候補の行の照合が時間切れになったら、それまでの行を付けて時間切れを返す" {
        $core = getNativeCore
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range -and $_.RelPath -like "*\i\*" })[0]
        $range = $target.Range
        # 場所の中身の全部の行を候補にする（時間切れを起こす a…! の行を含める）
        $target.Range.Records = [int[]]@($range.PlaceStarts[0]..($range.PlaceEnds[0] - 1))
        $options = [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
        $timeout = [timespan]::FromMilliseconds(1)
        $regex = [regex]::new('見積|(a+)+$', $options, $timeout)
        $text = [regex]::new('見積|(a+)+$', $options -bor [System.Text.RegularExpressions.RegexOptions]::Multiline, $timeout)
        $request = newNativeMatchRequest $core $regex $text "scan" $null $null $null -1 $null 0 64
        $found = matchNativeContentIndexRange $core $request $target $null 0 $false 0 0
        $found | Should -Not -BeNullOrEmpty
        $found.TimedOut | Should -Be $true
        @($found.Hits | ForEach-Object { $_.Line }) -join "," | Should -Be "見積 後"
    }

    It "前の名前の表（RECT・PLAC）を持つ区画は、表を読まずに文書を頭から全部読む（記録の一覧で絞るのはそのまま。結果は同じ）" {
        $copy = "$TestDrive\range_old_tables"
        [void](New-Item -ItemType Directory $copy)
        Copy-Item -Recurse $script:tree.Gram "$copy\gram"
        $dir = "$copy\gram\営業"
        $toc = readGramToc $dir
        $path = "$dir\$($toc.Segments[0].Name)"
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $headerBytes = [System.BitConverter]::ToInt32($bytes, 8)
        $ascii = [System.Text.Encoding]::ASCII
        foreach ($rename in @(@("REC2", "RECT"), @("PLA2", "PLAC"))) {
            $at = $ascii.GetString($bytes, 0, $headerBytes).IndexOf($rename[0])
            $at | Should -BeGreaterThan 0
            [System.Array]::Copy($ascii.GetBytes($rename[1]), 0, $bytes, $at, 4)
        }
        [System.IO.File]::WriteAllBytes($path, $bytes)
        $files = getGramContentIndexFiles "見積 末尾" $true @($script:tree.Index) $script:tree.Index "$copy\gram"
        $files | Should -Not -BeNullOrEmpty
        $files.Gram.Records | Should -Not -BeNullOrEmpty
        $files.Gram.Ranged | Should -Be 0
        [void](assertSameAsFull @{ word = "見積 末尾"; contentIndexFiles = $files.ContentIndexFiles; simpleMatch = $true; workerCount = 1 } "前の名前の表")
    }

    It "ファイルから 1 回に読む上限（64 KB）より大きい文書でも、窓の中・窓の外・窓の境目をまたぐ候補の行で、全部を照合した結果と同じ（「<word>」）" -ForEach @(
        @{ word = "見積" }, @{ word = "目印" }, @{ word = "長い見積" }, @{ word = "無い語" }
    ) {
        # 行の長さを変えて窓の境目が行の色々な所に来るようにする。隣り合う行・同じ点の範囲の行・遠く離れた行・窓より長い行（頭と終わりに語）に当たりを置く。
        # 「目印」は 13 行ごと（窓の中で続けて読む・窓をまたいで読み進める）
        $hitLines = @(2, 3, 4, 300, 310, 2000, 2001, 4500, 6999)
        $lines = @(1..7000 | ForEach-Object {
                $text = "行$_ " + ("か" * (($_ * 37) % 180))
                if ($hitLines -contains $_) { $text += " 見積$_" }
                if ($_ % 13 -eq 0) { $text += " 目印$_" }
                $text
            })
        $lines[999] = "長い見積 頭 " + ("き" * 40000)
        $lines[3999] = ("く" * 40000) + " 長い見積 終わり"
        if ($null -eq $script:windowTree) {
            $script:windowTree = writeWindowIndex "$TestDrive\window" ((toText ($lines -join "{LF}")) + "`n")
        }
        (Get-Item -LiteralPath $script:windowTree.Path).Length | Should -BeGreaterThan (4 * 65536)
        if ($word -eq "無い語") {
            $saved = $script:tree
            $script:tree = $script:windowTree
            try { @((getRangedFiles $word $true).ContentIndexFiles).Count | Should -Be 0 } finally { $script:tree = $saved }
            return
        }
        $result = assertWindowCase $script:windowTree $word
        if ($word -eq "見積") { $result | Should -Match "見積6999" }
        if ($word -eq "長い見積") { $result | Should -Match "長い見積 終わり" }
    }

    It "窓の境目（<name>）でも、候補の行だけを途中から読み、全部を照合した結果と同じ" -ForEach @(
        @{ name = "サロゲートペアが境目をまたぐ"; kind = "pair" }
        @{ name = "CRLF の CR と LF が境目をまたぐ"; kind = "crlf" }
        @{ name = "LF が境目の直前で、次の行が境目から始まる"; kind = "lf" }
        @{ name = "8〜64 KB 離れた候補と、点をいくつも飛ばす候補"; kind = "gap" }
        @{ name = "最後の窓がファイルの終わりで短い（最後の行に改行が無い）"; kind = "eof" }
    ) {
        # 候補の行（「目印」を含む行）を、記録の番号が 64 の倍数 − 1 の行にも置くと、点へ Seek せずに頭から続けて読む（ReadRecord は次の候補が
        # 先の点の範囲にあるときだけ Seek する）。そのとき窓は 0・8 KB・24 KB・56 KB・120 KB・184 KB のバイトの位置で切れる
        # （最初は 8 KB、続けて読むたびに倍で 64 KB まで）。文字の位置 c はバイトの位置 2 ＋ 2c なので、境目は文字の位置 (バイト − 2) ÷ 2
        $emoji = [char]::ConvertFromUtf32(0x1F600)
        $boundaries = @(8192, 24576, 57344, 122880, 188416, 253952) | ForEach-Object { ($_ - 2) / 2 }
        $header = (toText "{RS} 版=2{LF}{RS} ファイル名=大きい.txt{LF}{RS} 種類=テキスト{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}").Length
        $sb = New-Object System.Text.StringBuilder
        $record = 5
        $expected = 0
        $b = 0
        $count = if ($kind -eq "gap") { 2400 } else { 3000 }
        # gap: 1 行 200 バイト（LF を含めて 100 文字）で、候補の記録の間を 8〜64 KB（40〜320 行）と 64 KB より遠く（点をいくつも飛ばす）にする
        $gapRecords = @(10, 50, 51, 120, 260, 420, 600, 1500, 1563, 1564, 2399)
        while ($record -lt $count + 5) {
            $pos = $header + $sb.Length
            $prefix = "目印$record "
            if ($kind -eq "gap") {
                $line = "行$record " + ("さ" * (99 - "行$record ".Length))
                if ($gapRecords -contains ($record - 5)) { $line = $prefix + ("さ" * (99 - $prefix.Length)); $expected++ }
            } elseif ($b -lt $boundaries.Count -and $kind -ne "eof" -and ($boundaries[$b] - 1 - $pos - $prefix.Length) -le 100) {
                # 境目の手前の文字（文字の位置 = 境目 − 1）に、ペアの上位・CR・LF が来る行
                $n = $boundaries[$b] - 1 - $pos - $prefix.Length
                $n | Should -BeGreaterOrEqual 0
                switch ($kind) {
                    "pair" { $line = $prefix + ("け" * $n) + $emoji + " 後" }
                    "crlf" { $line = $prefix + ("け" * $n) + "`r" }
                    "lf" { $line = $prefix + ("け" * ($n - 1)) + "x" }
                }
                $b++
                $expected++
            } else {
                $line = "行$record " + ("か" * (20 + ($record * 7) % 60))
                if ($kind -eq "crlf") { $line += "`r" }
                if ($record % 64 -eq 63) { $line = $prefix + $line; $expected++ }
            }
            [void]$sb.Append($line)
            $record++
            if ($kind -eq "eof" -and $record -eq $count + 5) {
                [void]$sb.Append("`n目印 最後")
                $expected++
            } else {
                [void]$sb.Append("`n")
            }
        }
        if ($kind -in "pair", "crlf", "lf") {
            $b | Should -Be $boundaries.Count -Because "どの境目にも行を置いた"
            if ($kind -eq "lf") { $sb.ToString()[$boundaries[0] - 1 - $header] | Should -Be "`n" }
            if ($kind -eq "pair") { [char]::IsHighSurrogate($sb.ToString()[$boundaries[0] - 1 - $header]) | Should -Be $true }
        }
        $tree = writeWindowIndex "$TestDrive\edge-$kind" $sb.ToString()
        $result = assertWindowCase $tree "目印"
        $result | Should -Match "HitTotal=$expected "
        if ($kind -eq "pair") { $result | Should -Match ([regex]::Escape("$emoji 後")) }
        if ($kind -eq "eof") { $result | Should -Match "(?m)\|目印 最後$" }
    }

    It "道しるべは、開いた区画の入れ物に次の検索まで残さない" {
        $cache = newGramSegmentCache
        $files = getGramContentIndexFiles "見積" $true @($script:tree.Index) $script:tree.Index $script:tree.Gram -segmentCache $cache
        @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range }).Count | Should -BeGreaterThan 0
        foreach ($item in @(getGramSegmentCacheItems $cache)) { $item.Segment.Ranges | Should -BeNullOrEmpty }
    }

    It "C# の部品の誤り（形の崩れでない例外）は、ファイルを飛ばして隠さず、検索の失敗にする" {
        $core = getNativeCore
        $files = getRangedFiles "見積" $true
        $target = @($files.ContentIndexFiles | Where-Object { $null -ne $_.Range })[0]
        $request = newNativeMatchRequest $core ([regex]"見積") ([regex]"(?m)見積") "lines" $null $null $null -1 $null 0 64
        $request.Spec.Method = "unknown"
        $threw = $false
        try { [void](matchNativeContentIndexRange $core $request $target $null 0 $false 0 0) } catch { $threw = $true; testNativeMatchFailure $_.Exception | Should -Be $true }
        $threw | Should -Be $true
        # 頼みの Range と Path は、次のファイルのために外してある
        $request.Range | Should -BeNullOrEmpty
        $request.Path | Should -BeNullOrEmpty
    }
}
