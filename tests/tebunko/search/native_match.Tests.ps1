# 照合の 2 つの道（C# の部品と PowerShell）が同じ結果を返すことの表のテスト（tebunko\search\content_index_search.ps1 の searchContentIndex）。
# 同じ本文インデックスと同じ条件で、PowerShell の道に倒したとき（setNativeCoreEnabled $false）と C# の部品の道とで、
# ヒットの並び（8 項目の値と並び）・総数・打ち切り・時間切れ・飛ばしたファイルが同じかを比べる。
# 場所の名前の読み（readContentIndexPlaces の写し）・開いてよい名前・セル番地の行・テキストの長い行の切り方・件数の上限と数えるだけの照合も、この比べで守る。
# C# の部品を読み込めた run（scripts\native\ に DLL を置いた run。CI の「DLL あり」）だけ流す。DLL が無い run では、ほかのテストが PowerShell の道を確かめる。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:formatRouteResult {
        # 結果を比べられる文字列にする（ヒットは 8 項目の名前・値・行番号の型。結果の欄も）
        param ($result)
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("SimpleMatch=$($result.SimpleMatch) Total=$($result.Total) Truncated=$($result.Truncated) HitTotal=$($result.HitTotal) CountTimeout=$($result.CountTimeout) Cancelled=$($result.Cancelled)")
        $lines.Add("Skipped=" + (@($result.Skipped) -join ";"))
        foreach ($hit in $result.Hits) {
            $names = @($hit.PSObject.Properties.Name) -join ","
            $lines.Add(("{0}|{1}|{2}|{3}|{4}|{5}|{6}|{7}|{8}|{9}" -f $names, $hit.Root, $hit.RelPath, $hit.RelDir, $hit.FileName, $hit.Book, $hit.Location, $hit.LineNumber, $hit.LineNumber.GetType().Name, $hit.Line))
        }
        return $lines -join "`n"
    }

    function script:invokeRoute {
        # native が $true なら C# の部品の道、$false なら PowerShell の道で searchContentIndex を呼び、結果（例外ならそのメッセージ）を文字列で返す
        param ([bool]$native, [hashtable]$arguments)
        setNativeCoreEnabled $native
        try {
            $route = getNativeCore
            if ($native) { $route | Should -Not -BeNullOrEmpty } else { $route | Should -BeNullOrEmpty }
            return formatRouteResult (searchContentIndex @arguments)
        } catch {
            return "例外: $($_.Exception.Message)"
        } finally {
            setNativeCoreEnabled $true
        }
    }

    function script:assertSameRoutes {
        # 2 つの道の結果が同じことを確かめ、結果（PowerShell の道）を返す
        param ([hashtable]$arguments, [string]$because)
        $expected = invokeRoute $false $arguments
        $actual = invokeRoute $true $arguments
        $actual | Should -Be $expected -Because $because
        return $expected
    }

    function script:toText([string]$text) {
        return $text.Replace("{RS}", [string][char]0x1E).Replace("{LF}", "`n").Replace("{TAB}", "`t")
    }
}

Describe "照合の 2 つの道（C# の部品・PowerShell）が同じ結果を返す" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        # TSV から作る本文インデックス（Excel の本文・図形・コメント・ヘッダー・フッター、Word のページ・図形・埋め込み、PowerPoint のスライド・非表示・ノート、テキストの長い行、PDF）
        $tsvRoot = Join-Path $TestDrive "route_tsv"
        $longLine = ("あ" * 1500) + "見積 長い行の中ほど " + ("い" * 1500)
        newTsv "$tsvRoot\営業\見積.xlsx\Sheet1.tsv" @("見積`t単価`t105", "", "確定", "見積 確定 見積", "見積.xlsx 見積", "Abc`tabc")
        newTsv "$tsvRoot\営業\見積.xlsx\$(toIndexFileName "Sheet1[図形]")" @("A1`t見積", "A1`t確定", "見積`t見積", "B2`t")
        newTsv "$tsvRoot\営業\見積.xlsx\$(toIndexFileName "Sheet1[コメント]")" @("B2`t見積 見積", "C3`tabc")
        newTsv "$tsvRoot\営業\見積.xlsx\$(toIndexFileName "Sheet1[ヘッダー・フッター]")" @("見積 ヘッダー")
        newTsv "$tsvRoot\総務\報告.docx\ページ001.tsv" @("見積", "見積見積見積", "", "x")
        newTsv "$tsvRoot\総務\報告.docx\$(toIndexFileName "ページ002[図形]")" @("図形の見積")
        newTsv "$tsvRoot\総務\報告.docx\$(toIndexFileName "ページ003[埋め込み2]")" @("埋め込みの見積", "確定")
        newTsv "$tsvRoot\総務\資料.pptx\スライド001.tsv" @("見積 1 枚目")
        newTsv "$tsvRoot\総務\資料.pptx\$(toIndexFileName "スライド002（非表示）")" @("見積 非表示")
        newTsv "$tsvRoot\総務\資料.pptx\$(toIndexFileName "スライド001_ノート")" @("ノートの見積")
        newTsv "$tsvRoot\総務\メモ.txt\本文.tsv" @("見積 末尾", $longLine, ("う" * 1200), "abc ABC")
        newTsv "$tsvRoot\総務\仕様.pdf\ページ001.tsv" @("PDF の見積", "確定")
        [void](newContentIndexFiles $tsvRoot (Join-Path $TestDrive "route_index\tsv"))

        # 手で書く本文インデックス（場所の名前の読み方の端・開いてよくない名前・符号化した名前・開始行・メタ情報の行の一致・末尾に改行が無い・版 3・壊れたファイル）
        $rawRoot = Join-Path $TestDrive "route_index\raw"
        [void][System.IO.Directory]::CreateDirectory($rawRoot)
        writeContentIndexFile "$rawRoot\content_index.xlsx.001.tsv" (toText (
                "{RS} 版=2{LF}{RS} ファイル名=a%25b見積.xlsx{LF}{RS} 種類=Excel{LF}{RS} シート=S%09x{LF}{RS} 対象=図形{LF}A1{TAB}見積{LF}A2{TAB}abc{LF}" +
                "{RS} シート=T{LF}{RS} 対象=本文{LF}見積 T{LF}{LF}見積 T3{LF}" +
                "{RS} ファイル名=x.hta{LF}{RS} 部分=本文{LF}{RS} 対象=本文{LF}見積 開いてはいけない{LF}" +
                "{RS} ファイル名=名前に:がある.xlsx{LF}{RS} シート=S{LF}見積{LF}" +
                "{RS} ファイル名=r.docx{LF}{RS} 種類=Word{LF}{RS} ページ=abc{LF}{RS} 対象=コメント{LF}見積 abc ページ{LF}" +
                "{RS} ページ=7{LF}{RS} 開始行=5{LF}{RS} 対象=本文{LF}見積 五{LF}見積 六{LF}" +
                "{RS} ページ=8{LF}{RS} 開始行=-3{LF}{RS} 対象=埋め込み{LF}{RS} 埋め込み=4{LF}見積 八{LF}" +
                "{RS} ページ=9{LF}{RS} 開始行=x{LF}{RS} 対象=ヘッダー・フッター{LF}見積 九{LF}" +
                "{RS} ファイル名=p.pptx{LF}{RS} スライド=3{LF}{RS} 非表示=はい{LF}{RS} 対象=本文{LF}見積 三{LF}" +
                "{RS} スライド=3{LF}{RS} 対象=ノート{LF}見積 ノート{LF}" +
                "{RS} スライド=x{LF}{RS} 対象=図形{LF}見積 x{LF}" +
                "{RS} 部分=見積の部分{LF}{RS} 不明=見積{LF}見積 最後"))
        $splitBook = @{ Name = "ログ.csv"; Places = @(@{ Place = "本文"; Text = ((@(1..60 | ForEach-Object { "行$_ の見積 " + ("あ" * 10) })) -join "`r`n") + "`r`n" }) }
        $chunks = splitContentIndexBookBlock $splitBook 2000 1000
        for ($i = 0; $i -lt $chunks.Count; $i++) {
            writeContentIndexFile "$rawRoot\$(getContentIndexFileName 'csv' ($i + 1))" (convertToContentIndexText @(@{ Name = "ログ.csv"; Block = $chunks[$i] }) ${contentIndexSplitVersion})
        }
        [void][System.IO.Directory]::CreateDirectory("$rawRoot\壊れ")
        writeContentIndexFile "$rawRoot\壊れ\content_index.xlsx.001.tsv" (toText "{RS} 版=999{LF}{RS} ファイル名=a.xlsx{LF}{RS} シート=S{LF}見積{LF}")
        writeContentIndexFile "$rawRoot\壊れ\content_index.docx.001.tsv" (toText "{RS} ファイル名=見積.docx{LF}{RS} 部分=本文{LF}見積{LF}")

        $script:routeFiles = (getContentIndexFiles @((Join-Path $TestDrive "route_index"))).ContentIndexFiles
        $script:routePool = newContentIndexWorkerPool 3
    }

    AfterAll {
        if ($script:routePool) { $script:routePool.Close() }
        setNativeCoreEnabled $true
    }

    It "本文インデックスの並びがそろっている（比べの前提）" {
        $script:routeFiles.Count | Should -BeGreaterThan 6
        $result = assertSameRoutes @{ word = "見積"; contentIndexFiles = $script:routeFiles; simpleMatch = $true; workerCount = 1 } "前提"
        $result | Should -Match "Skipped=.*壊れ"
        $result | Should -Match "Root,RelPath,RelDir,FileName,Book,Location,LineNumber,Line\|"
    }

    It "「<word>」（文字どおり=<simple>・大小を区別=<case>）: 上限・並列・対象ファイル・図形とコメントの組み合わせで同じ" -ForEach @(
        foreach ($case in @(
                @("見積", $true, $false), @("見積 見積", $true, $false), @("^見積", $false, $false), @("見積$", $false, $false), @("^$", $false, $false),
                @('$', $false, $false), @("x*", $false, $false), @('\b', $false, $false), @(".", $false, $false), @("確定|見積", $false, $false),
                @("(?<=\t)見積", $false, $false), @("(?!見積)確定", $false, $false), @("見積.*見積", $false, $false), @("[^a]見積", $false, $false),
                @("abc", $true, $false), @("abc", $true, $true), @("(?i)ABC", $false, $true), @("A1", $true, $false), @("種類", $true, $false),
                @("ファイル名", $true, $false), @("見積.xlsx", $true, $false), @("(", $false, $false), @("い{3}見積", $false, $false), @("行5", $true, $false),
                @("無い語", $true, $false))) {
            @{ word = $case[0]; simple = $case[1]; case = $case[2] }
        }
    ) {
        foreach ($limit in 0, 1, 3, 1000) {
            foreach ($parallel in $false, $true) {
                $arguments = @{ word = $word; contentIndexFiles = $script:routeFiles; simpleMatch = $simple; limit = $limit; caseSensitive = $case; checkEvery = 1 }
                if ($parallel) { $arguments.pool = $script:routePool; $arguments.taskBytes = 1 } else { $arguments.workerCount = 1 }
                [void](assertSameRoutes $arguments "上限 $limit・並列 $parallel")
            }
        }
        foreach ($filter in "*.xlsx", "!*.docx;!*.txt") {
            foreach ($limit in 0, 2) {
                $arguments = @{ word = $word; contentIndexFiles = $script:routeFiles; simpleMatch = $simple; limit = $limit; caseSensitive = $case; fileFilter = $filter; workerCount = 1 }
                [void](assertSameRoutes $arguments "対象ファイル $filter・上限 $limit")
            }
        }
        foreach ($shapes in @(@($false, $true), @($true, $false), @($false, $false))) {
            foreach ($limit in 0, 2) {
                $arguments = @{ word = $word; contentIndexFiles = $script:routeFiles; simpleMatch = $simple; limit = $limit; caseSensitive = $case
                    includeShapes = $shapes[0]; includeComments = $shapes[1]; pool = $script:routePool; taskBytes = 1; checkEvery = 1 }
                [void](assertSameRoutes $arguments "図形 $($shapes[0])・コメント $($shapes[1])・上限 $limit")
            }
        }
    }

    It "読んだ内容の使い回し（キャッシュ）を 2 つの道でまたいでも、同じ結果（<first> の道が先に読む）" -ForEach @(
        @{ first = "PowerShell"; firstNative = $false }
        @{ first = "C# の部品"; firstNative = $true }
    ) {
        $plain = invokeRoute $false @{ word = "見積"; contentIndexFiles = $script:routeFiles; simpleMatch = $true; workerCount = 1 }
        $cache = newTsvTextCache
        foreach ($native in $firstNative, (!$firstNative), $firstNative) {
            invokeRoute $native @{ word = "見積"; contentIndexFiles = $script:routeFiles; simpleMatch = $true; workerCount = 1; cache = $cache } | Should -Be $plain
        }
        $cache.Texts.Count | Should -BeGreaterThan 0
        # C# の部品の道が入れた内容でも、前後の行を読める（場所の一覧は読むときに作る）
        $hit = (searchContentIndex "見積 T3" $script:routeFiles $true -workerCount 1).Hits[0]
        $hit.LineNumber | Should -Be 3
        $file = @($script:routeFiles | Where-Object { $_.RelPath -eq $hit.RelPath })[0]
        $lines = readContentIndexLines $file.Path $hit.Book $hit.Location 2 2 $cache
        (@($lines.Rows | ForEach-Object { "$($_.LineNumber):$($_.Line)" }) -join ",") | Should -Be "2:,3:見積 T3"
    }

    It "中止（<when>）は、2 つの道で同じ所で止まる" -ForEach @(
        @{ when = "始めから"; after = 0 }
        @{ when = "作業を 2 つ受け取った後"; after = 2 }
    ) {
        $results = foreach ($native in $false, $true) {
            setNativeCoreEnabled $native
            try {
                $stop = [hashtable]::Synchronized(@{ Stop = ($after -eq 0) })
                $script:received = 0
                $result = searchContentIndex "見積" $script:routeFiles $true -pool $script:routePool -taskBytes 1 -stopSignal $stop -onProgress {
                    param ($done, $total, $newHits)
                    $script:received++
                    if ($script:received -ge $after) { $stop.Stop = $true }
                }
                formatRouteResult $result
            } finally {
                setNativeCoreEnabled $true
            }
        }
        $results[1] | Should -Be $results[0]
        $results[0] | Should -Match "Cancelled=True"
    }

    It "照合の時間切れ（<name>）は、2 つの道で同じに扱う" -ForEach @(
        @{ name = "上限なし。検索を中止する"; limit = 0 }
        @{ name = "上限の手前。検索を中止する"; limit = 1000 }
    ) {
        $regexTimeout = [timespan]::FromMilliseconds(1)
        $tsv = Join-Path $TestDrive "timeout_$limit"
        for ($i = 0; $i -lt 3; $i++) { newTsv "$tsv\s$i\book$i.xlsx\S.tsv" @(("a" * 40) + "!") }
        $files = newContentIndexFiles $tsv (Join-Path $TestDrive "timeout_index_$limit")
        foreach ($parallel in $false, $true) {
            $arguments = @{ word = "(a+)+$"; contentIndexFiles = $files; simpleMatch = $false; limit = $limit }
            if ($parallel) { $arguments.pool = $script:routePool; $arguments.taskBytes = 1 } else { $arguments.workerCount = 1 }
            $result = assertSameRoutes $arguments "並列 $parallel"
            $result | Should -BeLike "例外: *正規表現の照合に時間がかかりすぎる*"
        }
    }

    It "C# の部品のヒットは C# のクラスで、PowerShell の道と同じ項目・同じ順を持ち、pscustomobject として扱える" {
        $hits = (searchContentIndex "見積" $script:routeFiles $true -workerCount 1).Hits
        ($hits -is [System.Collections.Generic.List[psobject]]) | Should -Be $true
        $hits[0].GetType().FullName | Should -Be "Tebunko.Native.Hit"
        $hits[0] | Should -BeOfType [pscustomobject]
        (@($hits[0].PSObject.Properties.Name) -join ",") | Should -Be "Root,RelPath,RelDir,FileName,Book,Location,LineNumber,Line"
        @($hits).Count | Should -Be $hits.Count
    }
}

# DLL を使うかは司令（searchContentIndex）が getNativeCore で 1 回決め、照合のプールには結果を引数で渡す（作業のスレッドは決め直さない。
# docs/design/structure/native.md「読み込みと経路の切り替え」）。DLL の有無に関係なく流す
Describe "照合のプールは、C# の部品を使うかを自分で決めない" -Tag Meta {
    It "照合のプールに読み込む関数に、getNativeCore・resolveNativeCore が無い" {
        $definition = (Get-Command newContentIndexWorkerPool).Definition
        $definition | Should -Match "searchContentIndexFiles"
        $definition | Should -Not -Match "getNativeCore|resolveNativeCore"
    }

    It "照合のスクリプトは、司令が決めた結果（native）を引数で受け取り、searchContentIndexFiles へ渡す" {
        $names = @(${contentIndexWorkerScript}.Ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath })
        $names[-1] | Should -Be "native"
        ${contentIndexWorkerScript}.ToString() | Should -Match 'searchContentIndexFiles .*\$native\b'
    }

    It "searchContentIndex は getNativeCore で決め、プールの作業と 1 スレッドの照合の両方に渡す" {
        $definition = (Get-Command searchContentIndex).Definition
        $definition | Should -Match '\$native = getNativeCore'
        $definition | Should -Match '\$checkEvery, \$native\)\)'
        $definition | Should -Match 'searchContentIndexFiles .*\$checkEvery \$native'
    }
}
