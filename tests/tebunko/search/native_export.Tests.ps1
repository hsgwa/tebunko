# 出力の 2 つの道（C# の部品と PowerShell）が同じファイルを書くことの表のテスト（tebunko\search\search_export.ps1 の invokeSearchExport）。
# 同じ本文インデックス・同じ表の分で、PowerShell の道に倒したとき（setNativeCoreEnabled $false）と C# の部品の道とで、
# 書いたファイル（CSV・TSV はバイト列、.xlsx は ZIP の部品ごとのバイト列）と、要求に返す値（Outcome・Written・Scope・TruncatedCells・DroppedRows）が同じかを比べる。
# 場所の表記（describePlace の写し）・セルの分け方（splitTsvCells の写し）・CSV の囲み・.xlsx のセルの直しと切り詰めも、この比べで守る。
# C# の部品を読み込めた run（scripts\native\ に DLL を置いた run。CI の「DLL あり」）だけ流す。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newExportWorkspace {
        param ([string]$name)
        $work = Join-Path $TestDrive $name
        [void][System.IO.Directory]::CreateDirectory($work)
        return [Workspace]::new($work)
    }

    function script:newSource {
        # 検索の要求の代わり（invokeSearchExport が読む欄だけ）
        param ($own, $files, [string]$word, [int]$limit, [bool]$truncated)
        return @{
            WorkDir = $own.Dir; Word = $word; SimpleMatch = $true; CaseSensitive = $false; FileFilter = ""; IncludeShapes = $true; IncludeComments = $true
            Limit = $limit; ContentIndexFiles = $files; Truncated = $truncated; CountTimeout = $false; Cancelled = $false
        }
    }

    function script:readExportFile {
        # 書いたファイルを比べられる文字列にする（.xlsx は ZIP の部品の名前とバイト列。ZIP の時刻は書くたびに違うので比べない）
        param ([string]$path, [string]$format)
        if (![System.IO.File]::Exists($path)) {
            return "(ファイルなし)"
        }
        if ($format -ne "xlsx") {
            return [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($path))
        }
        $zip = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            $parts = foreach ($entry in $zip.Entries) {
                $stream = $entry.Open()
                $memory = New-Object System.IO.MemoryStream
                try { $stream.CopyTo($memory) } finally { $stream.Dispose() }
                "$($entry.FullName)=$([Convert]::ToBase64String($memory.ToArray()))"
            }
            return $parts -join "`n"
        } finally {
            $zip.Dispose()
        }
    }

    function script:invokeExportRoute {
        # native が $true なら C# の部品の道、$false なら PowerShell の道で、makeRequest（{ param ($own, $out) 要求を返す }）が作った要求を出力し、
        # 要求に返った値と書いたファイルを文字列で返す。表の分のヒットも、その道で作る（makeRequest の中で検索する）
        param ([bool]$native, [string]$name, [string]$format, [scriptblock]$makeRequest)
        setNativeCoreEnabled $native
        try {
            $route = getNativeCore
            if ($native) { $route | Should -Not -BeNullOrEmpty } else { $route | Should -BeNullOrEmpty }
            $own = newExportWorkspace "$name-$native"
            $out = Join-Path $own.Dir "out.$format"
            $request = & $makeRequest $own $out
            invokeSearchExport $request
            return "Outcome=$($request.Outcome) Written=$($request.Written) Scope=$($request.Scope) Reason=$($request.HeadOnlyReason) " +
                "Truncated=$($request.TruncatedCells) Dropped=$($request.DroppedRows) Error=$($request.Error)`n" + (readExportFile $out $format)
        } finally {
            setNativeCoreEnabled $true
        }
    }

    function script:assertSameExport {
        # 2 つの道の出力が同じことを確かめ、結果（PowerShell の道）を返す
        param ([string]$name, [string]$format, [scriptblock]$makeRequest)
        $expected = invokeExportRoute $false $name $format $makeRequest
        $actual = invokeExportRoute $true $name $format $makeRequest
        $actual | Should -Be $expected
        return $expected
    }

    function script:newHitValue {
        # 表の分の 1 件ずつのヒット。form が hit なら今の道のヒット（C# の部品の道では Hit、PowerShell の道では PSCustomObject）、
        # hashtable なら hashtable、pscustomobject ならどちらの道でも PSCustomObject（C# の部品の道では、-as で Hit に変えて書く）
        param ([string]$form, [object[]]$values)
        $fields = [ordered]@{ Root = "R"; RelPath = "p.tsv"; RelDir = $values[0]; FileName = "p.tsv"; Book = $values[1]; Location = $values[2]; LineNumber = $values[3]; Line = $values[4] }
        if ($form -eq "hashtable") { return [hashtable]$fields }
        $core = getNativeCore
        if ($form -eq "hit" -and $null -ne $core) {
            $hit = $core.Hit::new()
            foreach ($key in $fields.Keys) { $hit.$key = $fields[$key] }
            return $hit
        }
        return [pscustomobject]$fields
    }

    # いろいろな値の表の分（相対フォルダ・元のファイル名・場所・行番号・行）。場所の表記・セルの分け方・CSV の囲み・.xlsx のセルの直しの端を集める
    $surrogate = [char]::ConvertFromUtf32(0x20BB7)
    $longCell = ("あ" * 32765) + $surrogate + "い"
    # 写し場所（1,024 文字）を超える、行の一部のセル・" を含むセル・& と < を含む文字列
    $longPart = ("長い" * 700) + "`t" + ("セル" * 700) + "`t短い"
    $longQuote = ("あ" * 1500) + "`"" + ("い" * 1500) + "`"`"" + ("う" * 1500) + "`tz"
    $longEscape = ("あ" * 1500) + "&" + ("い" * 1500) + "<" + ("う" * 1500) + ">"
    $script:shownValues = @(
        , @("営業", "見積.xlsx", "Sheet1", 3, "見積`t単価`t105")
        # 相対フォルダだけが前の行と違う（元のファイル名・場所は同じ）
        , @("経理", "見積.xlsx", "Sheet1", 3, "見積`t単価`t105")
        , @("", "見積.xlsx", "Sheet1", 3, "見積`t単価`t105")
        , @("営業", "見積.xlsx", "Sheet1", 4, "`"見積,カンマ`"`t`"引用`"`"中`"`"`"`tx")
        , @("営業", "見積.xlsx", "Sheet1", 5, "`"囲み`"後ろ`t`"閉じない")
        , @("営業", "見積.xlsx", "Sheet1", 6, "セル内$([char]0x2028)改行`tCR`rと`r`nCRLF")
        , @("営業", "見積.xlsx", "Sheet1", 7, "`"LF`"`n`t`"途中`"x`ny`tz")
        , @("営業", "見積.xlsx", "Sheet1", 8, "& < > `" ' =SUM(A1)`t007")
        , @("営業", "見積.xlsx", "Sheet1", 9, "制御$([char]1)文字`t$([char]0xD800)孤立`t$([char]0xFFFE)")
        , @("営業", "見積.xlsx", "Sheet1", 10, $longCell)
        , @("営業", "見積.xlsx", "Sheet1[図形]", 2, "A1`t見積")
        , @("営業", "見積.xlsx", "Sheet1[コメント]", 1, "B2`t見積")
        , @("営業", "見積.xlsx", "Sheet1[ヘッダー・フッター]", 1, "見積 ヘッダー")
        , @("", "Book.XLSM", "シート$([char]9)名", 1, "大文字の拡張子")
        , @("総務$([char]9)課", "報告$([char]10).docx", "ページ003", 1, "Word`tタブ,カンマ")
        , @("総務", "報告.docx", "ページ003[埋め込み2]", 2, "埋め込み")
        , @("総務", "報告.docx", "ページ002[図形]", 1, "図形の`r`n行")
        , @("総務", "報告.docx", "脚注", 1, "脚注")
        , @("総務", "報告.docx", "", 1, "場所なし")
        , @("総務", "資料.pptx", "スライド002（非表示）", 1, "非表示")
        , @("総務", "資料.pptx", "スライド010_ノート", 1, "ノート")
        , @("総務", "資料.pptx", "ノートマスター", 1, "ノートマスター")
        , @("総務", "資料.pptx", "スライドマスター", 1, "マスター")
        , @("総務", "仕様.pdf", "ページ012", 1, "PDF")
        , @("総務", "メモ.txt", "本文", 12, "テキスト`t`"引用`"")
        , @("総務", "メモ.TXT", "本文", 0, "")
        , @("総務", "メモ.txt", "本文", 13, $longPart)
        , @("総務", "メモ.txt", "本文", 14, $longQuote)
        , @("総務", "メモ.txt", "本文", 15, $longEscape)
        , @("営業", "見積.xlsx", "Sheet1", 11, $longPart)
        , @("営業", "見積.xlsx", "Sheet1", 12, $longEscape)
        , @("総務", "不明.bin", "どこか", -1, "種類の分からないファイル")
        # ファイル名検索のヒット（場所が空・行番号が 0）。場所と行番号は空、種別は「ファイル名」。同じファイルの本文のヒットとは場所の表記を分ける
        , @("営業\2024", "見積一覧.xlsx", "", 0, "2024\見積一覧.xlsx")
        , @("営業\2024", "見積一覧.xlsx", "", 1, "場所なしの本文")
        , @("総務", "報告.docx", "", 0, "報告.docx")
        , @("総務", "メモ,カンマ.txt", "", 0, "メモ,カンマ.txt")
    )
}

Describe "出力の 2 つの道（C# の部品・PowerShell）が同じファイルを書く" -Tag Io -Skip:(!$dllPlaced) {
    BeforeAll {
        # 溢れ（上限を超えて照合し直す分）を作る本文インデックス（Excel の囲み・セル内改行・図形・コメント、Word・PowerPoint・PDF・テキスト）
        $tsvRoot = Join-Path $TestDrive "nx_tsv"
        for ($i = 0; $i -lt 4; $i++) {
            newTsv "$tsvRoot\d$i\見積$i.xlsx\Sheet1.tsv" @("見積 $i`t単価`t105", "x", "`"見積,`"`"囲み`"`"`"`tb", "見積$([char]0x2028)改行`tc", "見積 & <b>")
            newTsv "$tsvRoot\d$i\見積$i.xlsx\$(toIndexFileName "Sheet1[図形]")" @("A1`t見積 図形")
        }
        # 相対フォルダだけが違う、同じ名前のブックの同じシート（続いて照合される）
        newTsv "$tsvRoot\e1\見積.xlsx\Sheet1.tsv" @("見積 e1`t単価")
        newTsv "$tsvRoot\e2\見積.xlsx\Sheet1.tsv" @("見積 e2`t単価")
        newTsv "$tsvRoot\w\報告.docx\ページ001.tsv" @("見積", "見積,カンマ")
        newTsv "$tsvRoot\w\報告.docx\$(toIndexFileName "ページ003[埋め込み2]")" @("埋め込みの見積")
        newTsv "$tsvRoot\w\資料.pptx\$(toIndexFileName "スライド002（非表示）")" @("見積 非表示")
        newTsv "$tsvRoot\w\資料.pptx\$(toIndexFileName "スライド001_ノート")" @("ノートの見積")
        newTsv "$tsvRoot\w\仕様.pdf\ページ001.tsv" @("PDF の見積")
        newTsv "$tsvRoot\w\メモ.txt\本文.tsv" @("見積`tタブ", "`"見積`"")
        $script:nxFiles = newContentIndexFiles $tsvRoot (Join-Path $TestDrive "nx_index")
    }

    It "溢れを含む全件: <Format>・上限 <Limit>・<Shown>・絞り込み「<Filter>」" -ForEach @(
        @{ Format = "csv"; Limit = 3; Shown = "hits"; Filter = "" }
        @{ Format = "tsv"; Limit = 5; Shown = "runs"; Filter = "" }
        @{ Format = "xlsx"; Limit = 4; Shown = "hits"; Filter = "" }
        @{ Format = "xlsx"; Limit = 6; Shown = "runs-reverse"; Filter = "" }
        @{ Format = "csv"; Limit = 2; Shown = "runs"; Filter = "見積2" }
        @{ Format = "tsv"; Limit = 2; Shown = "hits"; Filter = "存在しない" }
        @{ Format = "csv"; Limit = 100; Shown = "hits"; Filter = "" }
    ) {
        $files = $script:nxFiles
        $limit = $Limit; $shownForm = $Shown; $filter = $Filter; $format = $Format
        $result = assertSameExport "full-$Format-$Limit-$Shown-$Filter" $Format {
            param ($own, $out)
            $found = searchContentIndex "見積" $files $true $limit -workerCount 2 -taskBytes 1
            $hits = @($found.Hits | Where-Object { testHitFilter $_.Book $filter })
            $shownHits = $hits
            if ($shownForm -ne "hits") {
                # 画面の getExportHits と同じ、ファイルごとの @{ Runs; Order }（並べ替えは、ファイルの中を逆の順に書く番号）
                $shownHits = foreach ($group in @($hits | Group-Object { "$($_.RelDir)\$($_.Book)" })) {
                    $runs = New-Object System.Collections.Generic.List[object]
                    foreach ($hit in $group.Group) {
                        if ($runs.Count -eq 0 -or $runs[$runs.Count - 1].Location -cne $hit.Location) {
                            $runs.Add(@{ Root = $hit.Root; RelPath = $hit.RelPath; RelDir = $hit.RelDir; FileName = $hit.FileName; Book = $hit.Book; Location = $hit.Location
                                LineNumbers = New-Object System.Collections.Generic.List[int]; Lines = New-Object System.Collections.Generic.List[string] })
                        }
                        $runs[$runs.Count - 1].LineNumbers.Add([int]$hit.LineNumber)
                        $runs[$runs.Count - 1].Lines.Add($hit.Line)
                    }
                    $order = $null
                    if ($shownForm -eq "runs-reverse") { $order = [int[]]@(($group.Count - 1)..0) }
                    @{ Runs = $runs.ToArray(); Order = $order }
                }
            }
            return newExportRequest (newSource $own $files "見積" $limit ([bool]$found.Truncated)) $out @($shownHits) $filter "見積" $format
        }
        $result | Should -Match "^Outcome=Done "
        if ($Limit -lt 100) { $result | Should -Match " Scope=Overflow " }
    }

    It "溢れの照合し直しがプール（作業 2 つ以上）を通る: <Format>・<Route>" -ForEach @(
        @{ Format = "csv"; Route = "NativeHits" }
        @{ Format = "xlsx"; Route = "NativeHits" }
        @{ Format = "tsv"; Route = "as" }
        @{ Format = "xlsx"; Route = "as" }
    ) {
        # 出力の中の照合し直しは既定の作業の大きさ（1 作業）で動くので、作業を 1 バイトごとに分け、スレッドを 2 つにして、プールの道を通す。
        # Route が as のときは、照合が渡す包まない一覧を捨てて、書く側の -as の道を通す
        $files = $script:nxFiles
        $format = $Format; $route = $Route
        $script:nxRoute = $route
        $script:nxPoolCalls = 0
        $script:nxProgressCalls = 0
        $script:nxProgressTyped = 0
        $script:nxOriginalPool = Get-Command newContentIndexWorkerPool -CommandType Function
        $script:nxOriginalProgress = Get-Command getNativeProgressHits -CommandType Function
        Mock getWorkerCount { 2 }
        Mock newContentIndexWorkerPool { $script:nxPoolCalls++; & $script:nxOriginalPool @PesterBoundParameters }
        Mock getNativeProgressHits {
            $script:nxProgressCalls++
            $typed = & $script:nxOriginalProgress @PesterBoundParameters
            if ($script:nxRoute -eq "as") { return $null }
            if ($null -ne $typed) { $script:nxProgressTyped++ }
            return , $typed
        }
        $savedTaskBytes = ${contentIndexTaskBytes}
        ${contentIndexTaskBytes} = 1
        try {
            $result = assertSameExport "pool-$format-$route" $format {
                param ($own, $out)
                $found = searchContentIndex "見積" $files $true 3 -workerCount 1
                return newExportRequest (newSource $own $files "見積" 3 ([bool]$found.Truncated)) $out @($found.Hits) "" "見積" $format
            }
        } finally {
            ${contentIndexTaskBytes} = $savedTaskBytes
        }
        $result | Should -Match "^Outcome=Done "
        $result | Should -Match " Scope=Overflow "
        # 2 つの道のそれぞれでプールを作り、照合の進み具合を受け取った（PowerShell の道は包まない一覧が無いので、C# の部品の道の分だけ数える）
        Should -Invoke newContentIndexWorkerPool -Times 2 -Exactly
        $script:nxProgressCalls | Should -BeGreaterThan 1
        if ($route -eq "NativeHits") { $script:nxProgressTyped | Should -BeGreaterThan 0 } else { $script:nxProgressTyped | Should -Be 0 }
    }

    It "出力のための照合し直し（keepHits が偽）では、C# の部品の道のヒットを PSObject に包まない" {
        # 包むか（画面の検索）と包まないか（出力）で、同じヒットが同じ順に来る。包まないときは newHits が nativeHits と同じ C# の型の一覧
        $files = $script:nxFiles
        $listType = [System.Collections.Generic.List`1].MakeGenericType((getNativeCore).Hit)
        $collect = {
            param ([bool]$keep)
            $script:nxGot = New-Object System.Collections.Generic.List[object]
            $script:nxTypes = New-Object System.Collections.Generic.List[string]
            [void](searchContentIndex "見積" $files $true 0 -workerCount 2 -taskBytes 1 -keepHits $keep -onProgress {
                    param ($done, $total, $newHits, $hitTotal, $nativeHits)
                    $script:nxTypes.Add("$($newHits -is [System.Collections.Generic.List[psobject]]) $($newHits.GetType() -eq $listType) $([object]::ReferenceEquals($newHits, $nativeHits))")
                    foreach ($hit in $newHits) { $script:nxGot.Add("$($hit.RelDir)|$($hit.Book)|$($hit.Location)|$($hit.LineNumber)|$($hit.Line)") }
                })
            return @{ Got = $script:nxGot.ToArray(); Types = @($script:nxTypes | Select-Object -Unique) }
        }
        $wrapped = & $collect $true
        $bare = & $collect $false
        $bare.Got.Count | Should -BeGreaterThan 0
        $bare.Got | Should -Be $wrapped.Got
        $wrapped.Types | Should -Be @("True False False")
        $bare.Types | Should -Be @("False True True")
        # 作業のスレッドの道（プール）でも包まない（searchContentIndexFiles の wrapHits）
        $direct = searchContentIndexFiles $files 0 $files.Count ([regex]"見積") -1 $null "scan" $null $null $null $null $null $null 0 64 (getNativeCore) $false
        $direct.Hits.GetType() | Should -Be $listType
        [object]::ReferenceEquals($direct.Hits, $direct.NativeHits) | Should -BeTrue
        # PowerShell の道では wrapHits を見ない（今までどおり List[psobject]）
        (searchContentIndexFiles $files 0 $files.Count ([regex]"見積") -1 $null "scan" $null $null $null $null $null $null 0 64 $null $false).Hits.GetType() |
            Should -Be ([System.Collections.Generic.List[psobject]])
    }

    It "表の分のいろいろな値: <Format>・<Form>" -ForEach @(
        @{ Format = "csv"; Form = "hit" }
        @{ Format = "tsv"; Form = "hit" }
        @{ Format = "xlsx"; Form = "hit" }
        @{ Format = "csv"; Form = "hashtable" }
        @{ Format = "xlsx"; Form = "hashtable" }
        @{ Format = "csv"; Form = "pscustomobject" }
        @{ Format = "xlsx"; Form = "pscustomobject" }
        @{ Format = "tsv"; Form = "runs" }
        @{ Format = "xlsx"; Form = "mixed" }
    ) {
        $values = $script:shownValues
        $form = $Form; $format = $Format
        $result = assertSameExport "shown-$Format-$Form" $Format {
            param ($own, $out)
            if ($form -eq "runs") {
                # 1 件ずつのまとまり（場所ごと）。1 つのファイルに、並べ替えた順の番号を付ける
                $shown = foreach ($value in $values) {
                    $run = @{ Root = "R"; RelPath = "p.tsv"; RelDir = $value[0]; FileName = "p.tsv"; Book = $value[1]; Location = $value[2]
                        LineNumbers = New-Object System.Collections.Generic.List[int]; Lines = New-Object System.Collections.Generic.List[string] }
                    $run.LineNumbers.Add($value[3]); $run.Lines.Add($value[4])
                    $run.LineNumbers.Add($value[3] + 1); $run.Lines.Add("2 行目 " + $value[4])
                    @{ Runs = @($run); Order = [int[]]@(1, 0) }
                }
            } elseif ($form -eq "mixed") {
                # C# の部品のヒット・hashtable・PSCustomObject・空の要素・まとまりが混ざる
                $forms = @("hit", "hashtable", "pscustomobject")
                $shown = New-Object System.Collections.Generic.List[object]
                for ($i = 0; $i -lt $values.Count; $i++) { $shown.Add((newHitValue $forms[$i % 3] $values[$i])) }
                $shown.Add($null)
                $shown.Add(@{ Runs = @(@{ RelDir = "x"; Book = "a.docx"; Location = "ページ001"; LineNumbers = [int[]]@(1); Lines = [string[]]@("まとまり") }); Order = $null })
                $shown = $shown.ToArray()
            } else {
                $shown = @(foreach ($value in $values) { newHitValue $form $value })
            }
            return newExportRequest (newSource $own @() "見積" 0 $false) $out $shown "" "見積" $format
        }
        $result | Should -Match "^Outcome=Done "
        if ($Format -eq "xlsx") { $result | Should -Match " Truncated=[1-9]" }
    }

    It ".xlsx の行の上限を超えた分は、どちらの道も書かずに数える" {
        $values = $script:shownValues
        $route = {
            param ([bool]$native)
            setNativeCoreEnabled $native
            try {
                $path = Join-Path $TestDrive "limit-$native.xlsx"
                $state = @{ Format = "xlsx"; Count = 0; Columns = 0; Seen = 0; Delimiter = ""; Body = $null; TimedOut = $false
                    Xlsx = newXlsxWriter $path ${searchExportXlsxHeaders} 4 }
                $state.Native = newSearchExportNative $state
                ($null -ne $state.Native) | Should -Be $native
                $request = @{ Stop = $false; Written = 0; ShownHits = @(foreach ($value in $values) { newHitValue "hit" $value }) }
                writeSearchExportShown $request $state | Should -BeTrue
                $closed = closeXlsxWriter $state.Xlsx
                return "Count=$($state.Count) Seen=$($state.Seen) Rows=$($closed.Count) Dropped=$($closed.DroppedRows) Truncated=$($closed.TruncatedCells)`n" + (readExportFile $path "xlsx")
            } finally {
                setNativeCoreEnabled $true
            }
        }
        $expected = & $route $false
        & $route $true | Should -Be $expected
        $expected | Should -Match "^Count=3 Seen=$($values.Count) Rows=3 Dropped=$($values.Count - 3) "
    }

    It "書いた件数（Written）を出す所と中止が同じに働く（<Format>）" -ForEach @(@{ Format = "csv" }, @{ Format = "xlsx" }) {
        $format = $Format
        $route = {
            param ([bool]$native, [bool]$stopAt)
            setNativeCoreEnabled $native
            try {
                $own = newExportWorkspace "written-$format-$native-$stopAt"
                $out = Join-Path $own.Dir "out.$format"
                $shown = @(for ($i = 0; $i -lt 2500; $i++) { newHitValue "hit" @("d", "b$($i % 7).docx", "ページ001", $i, "行 $i") })
                $request = newExportRequest (newSource $own @() "行" 0 $false) $out $shown "" "行" $format
                $state = newSearchExportSink $format (Join-Path $own.Dir "body.tmp") "$out.new"
                try {
                    if ($stopAt) { $request.Stop = $true }
                    $done = writeSearchExportShown $request $state
                    # C# の部品の道では、C# の書き手が数えている（PowerShell の道に落ちていない）
                    if ($native -and !$stopAt) { $state.Native.Sink.Seen | Should -Be 2500 }
                    return "Done=$done Written=$($request.Written) Count=$($state.Count) Seen=$($state.Seen)"
                } finally {
                    abortSearchExportSink $state
                }
            } finally {
                setNativeCoreEnabled $true
            }
        }
        $expected = & $route $false $false
        $expected | Should -Be "Done=True Written=1999 Count=2500 Seen=2500"
        & $route $true $false | Should -Be $expected
        & $route $true $true | Should -Be (& $route $false $true)
        & $route $true $true | Should -Be "Done=False Written=0 Count=0 Seen=0"
    }
}
