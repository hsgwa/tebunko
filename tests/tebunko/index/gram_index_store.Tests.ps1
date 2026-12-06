# gram 索引の読み書き（tebunko\index\gram_index_store.ps1）と、検索への組み込み（tebunko\search\gram_search.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:putContentIndex {
        # インデックス index の中に、本文インデックスのファイルを 1 つ置く（folder はインデックス内のフォルダ）
        param ([string]$root, [string]$index, [string]$folder, [string]$bookName, [string]$text)
        $path = "$root\$index\$folder\content_index.xlsx.001.tsv"
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $bookName; Places = @(@{ Place = "S"; Text = $text }) }))
        return $path
    }

    function script:newGramTree {
        # 3 つのファイルを持つインデックス「営業」を作る。{ Index; Gram } を返す
        param ([string]$base)
        $index = "$base\index"
        putContentIndex $index "営業" "a" "A.xlsx" "モニター 27インチ 保守サービス" | Out-Null
        putContentIndex $index "営業" "b" "B.xlsx" "千代田区 見積書" | Out-Null
        putContentIndex $index "営業" "c" "C.xlsx" "Hello World" | Out-Null
        return @{ Index = $index; Gram = "$base\gram" }
    }

    function script:candidateRels {
        # gram 索引で絞った結果の、本文インデックスのファイルの相対パス（; 区切り）。$null は絞れなかった
        param ([string]$word, $tree, [bool]$simple = $true)
        $got = getGramContentIndexFiles $word $simple @($tree.Index) $tree.Index $tree.Gram
        if ($null -eq $got) { return $null }
        return (@($got.ContentIndexFiles | ForEach-Object { $_.RelPath }) -join ";")
    }
}

Describe "gram 索引を作って絞る" -Tag Io {
    It "作ったあと、検索語のすべての 2-gram を含むファイルだけに絞る" {
        $tree = newGramTree "$TestDrive\s1"
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Files | Should -Be 3
        $result.Added | Should -Be 1
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
        candidateRels "千代田区" $tree | Should -Be "営業\b\content_index.xlsx.001.tsv"
        candidateRels "hello" $tree | Should -Be "営業\c\content_index.xlsx.001.tsv"
        candidateRels "存在しない語" $tree | Should -Be ""
    }

    It "検索語を含むファイルは必ず残る（全部照合した結果に漏れが無い）" -TestCases @(
        @{ word = "27インチ" }
        @{ word = "WORLD" }
        @{ word = "hello world" }
        @{ word = "見積" }
        @{ word = "サー" }
    ) {
        $tree = newGramTree "$TestDrive\eq$([guid]::NewGuid().ToString('N'))"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $kept = (candidateRels $word $tree) -split ";"
        foreach ($item in (findContentIndexFiles $tree.Index "営業" $true)) {
            $body = (getContentIndexBodyText (readContentIndexText $item.Path)).ToLowerInvariant()
            if ($body.Contains($word.ToLowerInvariant())) {
                $kept | Should -Contain $item.RelPath
            }
        }
    }

    It "正規表現でも、必ず含まれる文字で絞る。取り出せない式・2-gram を作れない語・置き場が無いときは絞らない（\$null）" {
        $tree = newGramTree "$TestDrive\s2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        candidateRels "モニ.ー" $tree $false | Should -Be "営業\a\content_index.xlsx.001.tsv"
        candidateRels '^\d{5}\t' $tree $false | Should -BeNullOrEmpty
        candidateRels "モニ|見積" $tree $false | Should -BeNullOrEmpty
        candidateRels "a" $tree | Should -BeNullOrEmpty
        $none = getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index "$TestDrive\s2\nothing"
        $none | Should -BeNullOrEmpty
    }

    It "Stop が立っていれば絞り込みを続けず、絞れた結果を返さない（\$null。呼び出し側が Stop を見て終える）" {
        $tree = newGramTree "$TestDrive\s2stop"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        (getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram -stopSignal @{ Stop = $false }) | Should -Not -BeNullOrEmpty
        (getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram -stopSignal @{ Stop = $true }) | Should -BeNullOrEmpty
        # 絞り込みの途中（インデックス名ごと）で立っても止まる。Stop は列挙・インデックス名ごと・最後の 3 か所で見る
        $signal = [pscustomobject]@{ Reads = 0 }
        $signal | Add-Member -MemberType ScriptProperty -Name Stop -Value { $this.Reads++; $this.Reads -ge 2 }
        (getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram -stopSignal $signal) | Should -BeNullOrEmpty
        $signal.Reads | Should -BeGreaterOrEqual 2
    }

    It "インデックス名ごとの切れ目でも止まり、そのあとの名前の区画を読まない" {
        $tree = newGramTree "$TestDrive\s2stopname"
        putContentIndex $tree.Index "総務" "a" "A.xlsx" "モニター 総務の備品" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        [void](updateGramIndexOf $tree.Index $tree.Gram "総務")
        $script:realToc = ${function:readGramToc}
        $script:tocCalls = 0
        Mock readGramToc { $script:tocCalls++; & $script:realToc $dir }
        # 読み込みの 1 回目は列挙（フォルダ 1 つ）、2 回目は 1 つ目の名前、3 回目は 2 つ目の名前。3 回目から立つ
        $signal = [pscustomobject]@{ Reads = 0 }
        $signal | Add-Member -MemberType ScriptProperty -Name Stop -Value { $this.Reads++; $this.Reads -ge 3 }
        (getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram -stopSignal $signal) | Should -BeNullOrEmpty
        $script:tocCalls | Should -Be 1
    }

    It "列挙の段にも同じ stopSignal を渡す" {
        $tree = newGramTree "$TestDrive\s2stopenum"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $script:stopRequest = @{ Stop = $false }
        $script:seenStop = $null
        Mock getContentIndexFiles { $script:seenStop = $stopSignal; @{ ContentIndexFiles = @() } }
        getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram -stopSignal $script:stopRequest | Out-Null
        [object]::ReferenceEquals($script:seenStop, $script:stopRequest) | Should -BeTrue
    }

    It "変わっていなければ 2 回目は何も足さない" {
        $tree = newGramTree "$TestDrive\s3"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $again = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $again.Added | Should -Be 0
        $again.Files | Should -Be 0
    }

    It "新しいファイルは区画として足し、更新されたファイルは新しい区画の内容を使う" {
        # 古い区画をまとめ直さない（新しい区画の内容が古い区画の内容に勝つことを確かめる）
        ${gramMergeRatio} = 0
        ${gramMergeFloorBytes} = 0
        $tree = newGramTree "$TestDrive\s4"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        putContentIndex $tree.Index "営業" "d" "D.xlsx" "追加した新しい帳票" | Out-Null
        $path = putContentIndex $tree.Index "営業" "b" "B.xlsx" "全く違う本文になった"
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Added | Should -Be 1
        $result.Files | Should -Be 2
        candidateRels "新しい帳票" $tree | Should -Be "営業\d\content_index.xlsx.001.tsv"
        candidateRels "千代田区" $tree | Should -Be ""
        candidateRels "違う本文" $tree | Should -Be "営業\b\content_index.xlsx.001.tsv"
    }

    It "索引に載っていないファイル・更新日時か大きさが索引と違うファイルは、必ず照合する" {
        $tree = newGramTree "$TestDrive\s5"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        putContentIndex $tree.Index "営業" "e" "E.xlsx" "索引にまだ無い" | Out-Null
        (candidateRels "モニター" $tree) -split ";" | Should -Contain "営業\e\content_index.xlsx.001.tsv"
        # 索引を作ったあとで書き換えた（モニターという語が入った）
        putContentIndex $tree.Index "営業" "b" "B.xlsx" "書き換えた後にモニターが入った" | Out-Null
        (candidateRels "モニター" $tree) -split ";" | Should -Contain "営業\b\content_index.xlsx.001.tsv"
    }

    It "小さい区画は足すたびにまとめ直し、外した区画は 1 世代だけ残し、その次に消す" {
        $tree = newGramTree "$TestDrive\s6"
        $dir = "$($tree.Gram)\営業"
        for ($i = 0; $i -lt 3; $i++) {
            putContentIndex $tree.Index "営業" "n$i" "N$i.xlsx" "追加の本文 $i" | Out-Null
            $r = updateGramIndexOf $tree.Index $tree.Gram "営業"
        }
        $r.Merged | Should -BeTrue
        $r.Rebuilt | Should -BeFalse
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $toc.Old.Count | Should -BeGreaterThan 0
        foreach ($old in $toc.Old) { [System.IO.File]::Exists("$dir\$old") | Should -BeTrue }
        putContentIndex $tree.Index "営業" "z" "Z.xlsx" "さらに追加" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        foreach ($old in $toc.Old) { [System.IO.File]::Exists("$dir\$old") | Should -BeTrue }
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        foreach ($old in $toc.Old) { [System.IO.File]::Exists("$dir\$old") | Should -BeFalse }
        candidateRels "追加の本文" $tree | Should -Not -BeNullOrEmpty
    }

    It "<name>ときは絞らず、次の回に作り直す" -TestCases @(
        @{ name = "区画を壊した"; action = { param($dir) [System.IO.File]::WriteAllBytes((Get-ChildItem $dir -Filter "c*.seg" | Select-Object -First 1).FullName, [byte[]](1, 2, 3)) } }
        @{ name = "区画を消した"; action = { param($dir) Remove-Item (Get-ChildItem $dir -Filter "c*.seg" | Select-Object -First 1).FullName } }
        @{ name = "目録を壊した"; action = { param($dir) [System.IO.File]::WriteAllText("$dir\toc.tsv", "壊れた") } }
        @{ name = "目録を消した"; action = { param($dir) Remove-Item "$dir\toc.tsv" } }
    ) {
        $tree = newGramTree "$TestDrive\d$([guid]::NewGuid().ToString('N'))"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $dir = "$($tree.Gram)\営業"
        & $action $dir
        # 絞らない = 1 つも外せないので $null（呼び出し側はすべてを照合する）
        ($null -eq (candidateRels "モニター" $tree)) | Should -BeTrue
        $again = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $again.Files | Should -Be 3
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
    }

    It "目録に載っていない区画と書きかけの一時ファイルは、次の回の始めに消す" {
        $tree = newGramTree "$TestDrive\s7"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $dir = "$($tree.Gram)\営業"
        [System.IO.File]::WriteAllText("$dir\c0000000099.seg", "x")
        [System.IO.File]::WriteAllText("$dir\c0000000098.seg.tmp", "x")
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        [System.IO.File]::Exists("$dir\c0000000099.seg") | Should -BeFalse
        [System.IO.File]::Exists("$dir\c0000000098.seg.tmp") | Should -BeFalse
        [System.IO.File]::Exists("$dir\toc.tsv") | Should -BeTrue
    }

    It "止めるよう言われたら目録を書かずに止める" {
        $tree = newGramTree "$TestDrive\s8"
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業" { $true }
        $result.Stopped | Should -BeTrue
        readGramToc "$($tree.Gram)\営業" | Should -BeNullOrEmpty
        ($null -eq (candidateRels "モニター" $tree)) | Should -BeTrue
    }
}

Describe "開いた区画の入れ物（newGramSegmentCache・openCachedGramSegment）" -Tag Io {
    BeforeAll {
        function script:cachedRels {
            # 入れ物を渡して絞った結果の相対パス（; 区切り）。$null は絞れなかった
            param ([string]$word, $tree, $cache)
            $got = getGramContentIndexFiles $word $true @($tree.Index) $tree.Index $tree.Gram -segmentCache $cache
            if ($null -eq $got) { return $null }
            return (@($got.ContentIndexFiles | ForEach-Object { $_.RelPath }) -join ";")
        }
    }

    It "入れ物を渡しても渡さないときと同じに絞り、次の検索では読んだ中身を使い回し、検索の後はファイルを開いたままにしない" {
        $tree = newGramTree "$TestDrive\c1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $cache = newGramSegmentCache
        foreach ($word in @("モニター", "千代田区", "hello", "存在しない語")) {
            cachedRels $word $tree $cache | Should -Be (candidateRels $word $tree)
        }
        @(getGramSegmentCacheItems $cache).Count | Should -Be 1
        $segment = @(getGramSegmentCacheItems $cache)[0].Segment
        cachedRels "見積" $tree $cache | Should -Be "営業\b\content_index.xlsx.001.tsv"
        [object]::ReferenceEquals($segment, @(getGramSegmentCacheItems $cache)[0].Segment) | Should -BeTrue
        # 区画のファイルを掴んだままにしない（掴んでいるとフォルダを移せず、ワークスペースの移動を妨げる）
        { [System.IO.Directory]::Move($tree.Gram, "$($tree.Gram)_moved") } | Should -Not -Throw
        [System.IO.Directory]::Move("$($tree.Gram)_moved", $tree.Gram)
    }

    It "区画が増えた・まとめ直したときは、目録に無い区画を入れ物から外し、新しい区画で絞る" {
        $tree = newGramTree "$TestDrive\c2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $cache = newGramSegmentCache
        [void](cachedRels "モニター" $tree $cache)
        for ($i = 0; $i -lt 9; $i++) {
            putContentIndex $tree.Index "営業" "n$i" "N$i.xlsx" "追加の本文 $i" | Out-Null
            [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
            cachedRels "追加の本文 $i" $tree $cache | Should -Be (candidateRels "追加の本文 $i" $tree)
            $dir = "$($tree.Gram)\営業"
            $names = @((readGramToc $dir).Segments | ForEach-Object { "$dir\$($_.Name)" })
            @(getGramSegmentCacheItems $cache | ForEach-Object { $_.Path } | Where-Object { $names -notcontains $_ }) | Should -Be @()
        }
    }

    It "<name>ときは、入れ物の中身を使わず、絞らない" -TestCases @(
        @{ name = "区画を壊した"; action = { param($path) [System.IO.File]::WriteAllBytes($path, [byte[]](1, 2, 3)) } }
        @{ name = "区画を消した"; action = { param($path) [System.IO.File]::Delete($path) } }
    ) {
        $tree = newGramTree "$TestDrive\c$([guid]::NewGuid().ToString('N'))"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $cache = newGramSegmentCache
        cachedRels "モニター" $tree $cache | Should -Be "営業\a\content_index.xlsx.001.tsv"
        & $action @(getGramSegmentCacheItems $cache)[0].Path
        ($null -eq (cachedRels "モニター" $tree $cache)) | Should -BeTrue
        @(getGramSegmentCacheItems $cache).Count | Should -Be 0
    }

    It "gram 索引の置き場が変わると（ワークスペースの切り替え）、入れ物の中身を捨てる" {
        $first = newGramTree "$TestDrive\c3a"
        $second = newGramTree "$TestDrive\c3b"
        [void](updateGramIndexOf $first.Index $first.Gram "営業")
        [void](updateGramIndexOf $second.Index $second.Gram "営業")
        $cache = newGramSegmentCache
        [void](cachedRels "モニター" $first $cache)
        cachedRels "モニター" $second $cache | Should -Be "営業\a\content_index.xlsx.001.tsv"
        @(getGramSegmentCacheItems $cache).Count | Should -Be 1
        @(getGramSegmentCacheItems $cache)[0].Path | Should -BeLike "$($second.Gram)\*"
    }

    It "インデックスを消して作り直すと、入れ物の古い中身を使わず、新しい区画で絞る" {
        $tree = newGramTree "$TestDrive\c4"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $cache = newGramSegmentCache
        cachedRels "モニター" $tree $cache | Should -Be "営業\a\content_index.xlsx.001.tsv"
        $old = @(getGramSegmentCacheItems $cache)[0].Segment
        # インデックスを消して（gram 索引も消える）、同じ名前で別の中身のインデックスを作り直す
        [void](removeGramIndexOf "営業" $tree.Gram)
        Remove-Item -LiteralPath "$($tree.Index)\営業" -Recurse -Force
        putContentIndex $tree.Index "営業" "x" "X.xlsx" "モニター 新しい本文" | Out-Null
        putContentIndex $tree.Index "営業" "y" "Y.xlsx" "別の本文" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        cachedRels "モニター" $tree $cache | Should -Be (candidateRels "モニター" $tree)
        cachedRels "モニター" $tree $cache | Should -Be "営業\x\content_index.xlsx.001.tsv"
        [object]::ReferenceEquals($old, @(getGramSegmentCacheItems $cache)[0].Segment) | Should -BeFalse
    }
}

Describe "updateGramIndexes と removeGramIndexOf" -Tag Io {
    It "インデックスごとに作り、無くなったインデックスの索引を消す" {
        $tree = newGramTree "$TestDrive\u1"
        putContentIndex $tree.Index "人事" "a" "H.xlsx" "給与明細" | Out-Null
        $summary = updateGramIndexes $tree.Index $tree.Gram
        $summary.Failed.Count | Should -Be 0
        $summary.Files | Should -Be 4
        [System.IO.Directory]::Exists("$($tree.Gram)\人事") | Should -BeTrue
        Remove-Item "$($tree.Index)\人事" -Recurse
        [void](updateGramIndexes $tree.Index $tree.Gram)
        [System.IO.Directory]::Exists("$($tree.Gram)\人事") | Should -BeFalse
        [System.IO.Directory]::Exists("$($tree.Gram)\営業") | Should -BeTrue
    }

    It "removeGramIndexOf は索引のフォルダを消す" {
        $tree = newGramTree "$TestDrive\u2"
        [void](updateGramIndexes $tree.Index $tree.Gram)
        [void](removeGramIndexOf "営業" $tree.Gram)
        [System.IO.Directory]::Exists("$($tree.Gram)\営業") | Should -BeFalse
    }
}

Describe "getFileGramValues" -Tag Io {
    It "読む間に変わりうる・大きすぎる・読めないファイルは \$null" {
        $tree = newGramTree "$TestDrive\f1"
        $item = (findContentIndexFiles $tree.Index "営業" $true)[0]
        (getFileGramValues $item.Path $item.Ticks $item.Size).Count | Should -BeGreaterThan 0
        getFileGramValues $item.Path ($item.Ticks + 1) $item.Size | Should -BeNullOrEmpty
        getFileGramValues $item.Path $item.Ticks ($item.Size + 1) | Should -BeNullOrEmpty
        getFileGramValues "$TestDrive\f1\none.tsv" 1 1 | Should -BeNullOrEmpty
    }

    It "検索語の 2-gram は、その語を含む本文の 2-gram に必ず入る（addTextGrams と同じ値）" {
        $tree = newGramTree "$TestDrive\f2"
        $item = (findContentIndexFiles $tree.Index "営業" $true) | Where-Object { $_.RelPath -like "*\c\*" }
        $values = getFileGramValues $item.Path $item.Ticks $item.Size
        foreach ($gram in (getSearchGramValues "hello world")) {
            $values | Should -Contain $gram
        }
    }
}

Describe "特殊な文字でも、全部を照合した結果が絞り込みで漏れない" -Tag Io {
    It "<word>（大文字小文字の区別: <case>。expectNull は 2-gram を作れない語）" -TestCases @(
        @{ word = "kb"; case = $false }
        @{ word = "KB"; case = $false }
        @{ word = "k"; case = $false; expectNull = $true }
        @{ word = "kel"; case = $false }
        @{ word = "istanbul"; case = $false }
        @{ word = "ISTANBUL"; case = $false }
        @{ word = "i̇stanbul"; case = $false }
        @{ word = "straße"; case = $false }
        @{ word = "STRASSE"; case = $false }
        @{ word = "strasse"; case = $false }
        @{ word = "ßa"; case = $false }
        @{ word = "ＡＢ"; case = $false }
        @{ word = "ab"; case = $false }
        @{ word = "Kelvin"; case = $true }
        @{ word = "İstanbul"; case = $true }
    ) {
        $base = "$TestDrive\sp$([guid]::NewGuid().ToString('N'))"
        $index = "$base\index"
        $texts = @{
            k = "Kelvin $([char]0x212A)B 測定"
            i = "$([char]0x0130)stanbul i$([char]0x0307)stanbul Istanbul"
            s = "Straße STRASSE strasse"
            f = "ＡＢ ab AB"
        }
        foreach ($key in $texts.Keys) {
            putContentIndex $index "営業" $key "$key.xlsx" $texts[$key] | Out-Null
        }
        [void](updateGramIndexOf $index "$base\gram" "営業")
        $files = getContentIndexFiles @($index)
        $full = searchContentIndex $word $files.ContentIndexFiles $true 0 $null $case
        $gram = getGramContentIndexFiles $word $true @($index) $index "$base\gram"
        if ($expectNull) {
            # 検索語から 2-gram を作れない（1 文字）ときは絞らない
            $gram | Should -BeNullOrEmpty
            return
        }
        # 絞れる語は、必ず絞り込みの結果を求めて全件の照合と比べる（黙って終えない）
        $gram | Should -Not -BeNullOrEmpty
        $kept = @($gram.ContentIndexFiles | ForEach-Object { $_.RelPath })
        foreach ($rel in @($full.Hits | ForEach-Object { $_.RelPath } | Select-Object -Unique)) {
            $kept | Should -Contain $rel
        }
        $narrow = searchContentIndex $word $gram.ContentIndexFiles $true 0 $null $case
        (@($narrow.Hits | ForEach-Object { "$($_.RelPath):$($_.LineNumber)" }) -join "|") | Should -Be (@($full.Hits | ForEach-Object { "$($_.RelPath):$($_.LineNumber)" }) -join "|")
    }
}

Describe "絞り込みと全件の照合で、件数の上限・場所・種類の結果が同じ" -Tag Io {
    BeforeAll {
        function script:putPlaces {
            param ([string]$root, [string]$index, [string]$folder, [string]$bookName, [object[]]$places)
            $path = "$root\$index\$folder\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $bookName; Places = $places }))
        }
        function script:hitKeys {
            param ($result)
            return (@($result.Hits | ForEach-Object { "$($_.RelPath):$($_.Book):$($_.Location):$($_.LineNumber)" }) -join "|")
        }
        $script:scopeBase = "$TestDrive\scope"
        $script:scopeIndex = "$script:scopeBase\index"
        putPlaces $script:scopeIndex "営業" "a" "A.xlsx" @(@{ Place = "S"; Text = "共通語 いち" })
        putPlaces $script:scopeIndex "営業" "b" "B.xlsx" @(@{ Place = "S"; Text = "共通語 に" })
        putPlaces $script:scopeIndex "営業" "c" "C.docx" @(@{ Place = "S"; Text = "共通語 さん" })
        putPlaces $script:scopeIndex "営業" "d" "D.xlsx" @(@{ Place = "S[図形]"; Text = "共通語 図形だけ" })
        putPlaces $script:scopeIndex "営業" "e" "E.xlsx" @(@{ Place = "S[コメント]"; Text = "共通語 コメントだけ" })
        putPlaces $script:scopeIndex "営業" "f" "F.xlsx" @(@{ Place = "S"; Text = "別の本文" })
        putPlaces $script:scopeIndex "営業" "g" "G.xlsx" @(@{ Place = "S"; Text = "さらに別" })
        [void](updateGramIndexOf $script:scopeIndex "$script:scopeBase\gram" "営業")
    }

    It "<name>" -TestCases @(
        @{ name = "上限なし"; limit = 0; filter = ""; shapes = $true; comments = $true }
        @{ name = "上限で切れる（Truncated）"; limit = 2; filter = ""; shapes = $true; comments = $true }
        @{ name = "上限がちょうどヒット数（切れない）"; limit = 5; filter = ""; shapes = $true; comments = $true }
        @{ name = "上限がヒット数より 1 つ少ない（切れる）"; limit = 4; filter = ""; shapes = $true; comments = $true }
        @{ name = "図形を除く"; limit = 0; filter = ""; shapes = $false; comments = $true }
        @{ name = "コメントを除く"; limit = 0; filter = ""; shapes = $true; comments = $false }
        @{ name = "図形もコメントも除く"; limit = 0; filter = ""; shapes = $false; comments = $false }
        @{ name = "ファイルの種類（.docx だけ）"; limit = 0; filter = "*.docx"; shapes = $true; comments = $true }
        @{ name = "ファイルの種類（.xlsx で A を除く）"; limit = 0; filter = "*.xlsx;!A*"; shapes = $true; comments = $true }
    ) {
        $files = getContentIndexFiles @($script:scopeIndex)
        $full = searchContentIndex "共通語" $files.ContentIndexFiles $true $limit -fileFilter $filter -includeShapes $shapes -includeComments $comments
        $gram = getGramContentIndexFiles "共通語" $true @($script:scopeIndex) $script:scopeIndex "$script:scopeBase\gram"
        $gram | Should -Not -BeNullOrEmpty
        @($gram.ContentIndexFiles).Count | Should -BeLessThan @($files.ContentIndexFiles).Count
        $narrow = searchContentIndex "共通語" $gram.ContentIndexFiles $true $limit -fileFilter $filter -includeShapes $shapes -includeComments $comments
        hitKeys $narrow | Should -Be (hitKeys $full)
        $narrow.Truncated | Should -Be $full.Truncated
        $narrow.Cancelled | Should -Be $full.Cancelled
    }
}

Describe "getFilesGramValues（スレッドに分けて数える）" -Tag Io {
    BeforeAll {
        function script:newManyItems {
            param ([string]$base)
            $index = "$base\index"
            for ($i = 0; $i -lt 6; $i++) {
                putContentIndex $index "営業" "n$i" "N$i.xlsx" "本文 $i 番目の帳票 モニター$i" | Out-Null
            }
            return @(findContentIndexFiles $index "営業" $true)
        }
    }

    It "スレッドの数を 2 にして作業を分けても、1 つずつ数えたときと同じ値になる" {
        $items = newManyItems "$TestDrive\w1"
        ${gramTaskFiles} = 2
        $real = ${function:newWorkerState}
        Mock newWorkerState { & $real @args }
        $single = getFilesGramValues $items 1
        Should -Invoke newWorkerState -Times 0 -Exactly
        $pooled = getFilesGramValues $items 2
        Should -Invoke newWorkerState -Times 1 -Exactly
        $pooled.Count | Should -Be $items.Count
        for ($i = 0; $i -lt $items.Count; $i++) {
            $pooled[$i] | Should -Not -BeNullOrEmpty
            ($pooled[$i] -join ",") | Should -Be ($single[$i] -join ",")
        }
    }

    It "スレッドに分けた数え方も、止めるよう言われたら数えずに `$null を返す" {
        $items = newManyItems "$TestDrive\w2"
        ${gramTaskFiles} = 2
        $real = ${function:newWorkerState}
        Mock newWorkerState { & $real @args }
        $stopped = getFilesGramValues $items 2 { $true }
        Should -Invoke newWorkerState -Times 1 -Exactly
        @($stopped | Where-Object { $null -ne $_ }).Count | Should -Be 0
    }

    It "更新日時が違うファイルは、スレッドに分けても `$null になる" {
        $items = newManyItems "$TestDrive\w3"
        ${gramTaskFiles} = 2
        $items[3] = @{ Path = $items[3].Path; Ticks = $items[3].Ticks + 1; Size = $items[3].Size }
        $real = ${function:newWorkerState}
        Mock newWorkerState { & $real @args }
        $pooled = getFilesGramValues $items 2
        Should -Invoke newWorkerState -Times 1 -Exactly
        $pooled[3] | Should -BeNullOrEmpty
        $pooled[2] | Should -Not -BeNullOrEmpty
    }
}
Describe "段階的なまとめ直し" -Tag Io {
    BeforeAll {
        function script:segmentCount {
            param ($tree)
            return (readGramToc "$($tree.Gram)\営業").Segments.Count
        }

        function script:newBaseTree {
            # base 個のファイルを持つインデックス「営業」を作り、gram 索引を作る
            param ([string]$base, [int]$count)
            $index = "$base\index"
            for ($i = 0; $i -lt $count; $i++) {
                putContentIndex $index "営業" ("b{0:D2}" -f $i) "B$i.xlsx" "帳票 $i の本文 見積書 第 $i 版 部署$($i % 5)" | Out-Null
            }
            $tree = @{ Index = $index; Gram = "$base\gram" }
            [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
            return $tree
        }

        # 何回もインデックス作成を重ねてまとめ直した索引と、同じファイルから 1 回で作った索引（どのテストも読むだけ）
        ${gramMergeFloorBytes} = 0
        $script:grown = newBaseTree "$TestDrive\grow" 30
        $script:growLog = New-Object System.Collections.Generic.List[hashtable]
        for ($run = 1; $run -le 12; $run++) {
            putContentIndex $script:grown.Index "営業" ("n{0:D2}" -f $run) "N$run.xlsx" "追加の帳票 $run 見積書 第 $run 版" | Out-Null
            if ($run % 4 -eq 0) {
                putContentIndex $script:grown.Index "営業" ("n{0:D2}" -f ($run - 1)) "N$run.xlsx" "書き換えた帳票 $run 請求書" | Out-Null
            }
            $script:growLog.Add((updateGramIndexOf $script:grown.Index $script:grown.Gram "営業"))
        }
        ${gramMergeFloorBytes} = 4MB
        $script:whole = @{ Index = $script:grown.Index; Gram = "$TestDrive\grow\whole" }
        [void](updateGramIndexOf $script:whole.Index $script:whole.Gram "営業")
    }

    It "インデックス作成を重ねても、まとめ直すのは後ろの区画の文書だけで、全部を数え直さない" {
        $script:growLog.Count | Should -Be 12
        @($script:growLog | Where-Object { $_.Rebuilt }).Count | Should -Be 0
        @($script:growLog | Where-Object { $_.Merged }).Count | Should -BeGreaterThan 0
        for ($run = 1; $run -le 12; $run++) {
            # 数え直すのは、始めに作った 30 ファイルの区画の後に足したファイルだけ
            $script:growLog[$run - 1].Recounted | Should -BeLessOrEqual ($run - 1)
        }
    }

    It "区画の数と大きさが上限の中に収まる" {
        (segmentCount $script:grown) | Should -BeLessOrEqual 4
        $dir = "$($script:grown.Gram)\営業"
        $toc = readGramToc $dir
        $listed = 0
        foreach ($entry in $toc.Segments) {
            $segment = openGramSegment "$dir\$($entry.Name)" $entry.Length
            try { $listed += $segment.Header.FileCount } finally { closeGramSegments @($segment) }
        }
        # 書き換えたファイルの古い記録が残っても、載っている記録はファイルの数の 2 倍を超えない
        $listed | Should -BeLessOrEqual (2 * (findContentIndexFiles $script:grown.Index "営業" $true).Count)
    }

    It "まとめ直しの後の候補と当たりは、1 回で作った索引・全部を照合したときと同じ: <word>" -TestCases @(
        @{ word = "見積書" }
        @{ word = "帳票 7" }
        @{ word = "追加の帳票" }
        @{ word = "請求書" }
        @{ word = "部署3" }
        @{ word = "存在しない語" }
    ) {
        $kept = candidateRels $word $script:grown
        $kept | Should -Be (candidateRels $word $script:whole)
        $items = findContentIndexFiles $script:grown.Index "営業" $true
        # 1 つも外せなかった（$null）ときは、全部を照合する
        if ($null -eq $kept) { $kept = (@($items | ForEach-Object { $_.RelPath }) -join ";") }
        $hits = New-Object System.Collections.Generic.List[string]
        $all = New-Object System.Collections.Generic.List[string]
        foreach ($item in $items) {
            $body = (getContentIndexBodyText (readContentIndexText $item.Path)).ToLowerInvariant()
            if ($body.Contains($word.ToLowerInvariant())) {
                $all.Add($item.RelPath)
                if (@($kept -split ";") -contains $item.RelPath) { $hits.Add($item.RelPath) }
            }
        }
        ($hits -join ";") | Should -Be ($all -join ";")
    }

    It "同じファイルを何度も変えて足し続けても、ほかのファイルは数え直さず、区画の数も増えない" {
        ${gramMergeFloorBytes} = 0
        $tree = newBaseTree "$TestDrive\mg2" 10
        $max = 0
        for ($i = 0; $i -lt 20; $i++) {
            putContentIndex $tree.Index "営業" "b" "B.xlsx" "千代田区の見積書 第 $i 版の内容" | Out-Null
            $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
            $result.Files | Should -Be 1
            $result.Recounted | Should -Be 0
            $max = [Math]::Max($max, (segmentCount $tree))
        }
        $max | Should -BeLessOrEqual 2
        candidateRels "千代田区" $tree | Should -Be "営業\b\content_index.xlsx.001.tsv"
    }

    It "ファイルを消して区画の半分より多くが生きていなくなったら、足すものが無くても生きているファイルだけでまとめ直す" {
        ${gramMergeFloorBytes} = 0
        $tree = newGramTree "$TestDrive\mg3"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        [System.IO.Directory]::Delete("$($tree.Index)\営業\a", $true)
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Merged | Should -BeFalse
        [System.IO.Directory]::Delete("$($tree.Index)\営業\b", $true)
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Merged | Should -BeTrue
        $result.Recounted | Should -Be 1
        $toc = readGramToc "$($tree.Gram)\営業"
        $toc.Segments.Count | Should -Be 1
        $toc.Old.Count | Should -Be 1
        # まとめ直した区画で、残ったファイルを外せる（消したファイルは列挙に出ない）
        candidateRels "モニター" $tree | Should -Be ""
    }

    It "後ろの区画をまとめ直すときに数えられなかったファイルは、前の区画の古い記録が見えるようになっても必ず照合する" {
        # 前の区画は段の決まりではまとめない（ratio 0）。古い区画 S0 に F の版 A、後ろの区画 S1 に F の版 B を載せる
        ${gramMergeRatio} = 0
        ${gramMergeFloorBytes} = 0
        $tree = newGramTree "$TestDrive\mg4"
        $dir = "$($tree.Gram)\営業"
        $rel = "営業\f\content_index.xlsx.001.tsv"
        putContentIndex $tree.Index "営業" "f" "F.xlsx" "旧い語句" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        putContentIndex $tree.Index "営業" "f" "F.xlsx" "二番目の版の本文" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        (readGramToc $dir).Segments.Count | Should -Be 2
        # F を版 C にして、読めないまま（ほかから開いたまま）後ろの区画 S1 をまとめ直す
        $path = putContentIndex $tree.Index "営業" "f" "F.xlsx" "三番目の版で書き足した照合語を含む本文"
        $lock = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
        try {
            $result = updateGramIndexOf $tree.Index $tree.Gram "営業" $null 1
        } finally {
            $lock.Dispose()
        }
        $result.Merged | Should -BeTrue
        $result.Files | Should -Be 0
        $result.Recounted | Should -Be 0
        # S1 は外れ、残った S0 に F の古い記録（版 A）が見えている
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $toc.Old.Count | Should -Be 1
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            $position = [Array]::BinarySearch($segment.Names, $rel, [System.StringComparer]::OrdinalIgnoreCase)
            $position | Should -BeGreaterOrEqual 0
            $segment.Sizes[$position] | Should -Not -Be ([System.IO.FileInfo]::new($path)).Length
        } finally {
            closeGramSegments @($segment)
        }
        # 版 C にだけある語でも、版 A にだけある語でも、F は候補から落ちない。ほかのファイルは S0 の記録で外れる
        candidateRels "照合語" $tree | Should -Be $rel
        candidateRels "旧い語句" $tree | Should -Be $rel
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv;$rel"
    }

    It "まとめ直しの途中で止めても、前の目録と区画のままで、検索の候補は止める前と同じ" {
        # 区画を 2 つ作る（ratio 0 で、足すたびに区画が増える）
        ${gramMergeRatio} = 0
        ${gramMergeFloorBytes} = 0
        $tree = newGramTree "$TestDrive\mg5"
        $dir = "$($tree.Gram)\営業"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        putContentIndex $tree.Index "営業" "d" "D.xlsx" "追加した帳票" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        # 次は区画を全部まとめ直す（小さい区画は毎回まとまる）
        ${gramMergeRatio} = 2
        ${gramMergeFloorBytes} = 4MB
        putContentIndex $tree.Index "営業" "e" "E.xlsx" "新しく足した見積" | Out-Null
        $words = @("モニター", "千代田区", "追加した帳票", "新しく足した見積", "存在しない語")
        $tocBefore = (convertToGramToc (readGramToc $dir)) -join "`n"
        (readGramToc $dir).Segments.Count | Should -Be 2
        $filesBefore = @(Get-ChildItem $dir -Filter "c*.seg" | ForEach-Object { $_.Name }) -join ";"
        $candidatesBefore = @($words | ForEach-Object { candidateRels $_ $tree })
        # 数え始めた後（2 回目に見たとき）に止める
        $script:stopCalls = 0
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業" { $script:stopCalls++; $script:stopCalls -ge 2 } 1
        $result.Stopped | Should -BeTrue
        $script:stopCalls | Should -BeGreaterOrEqual 2
        ((convertToGramToc (readGramToc $dir)) -join "`n") | Should -Be $tocBefore
        (@(Get-ChildItem $dir -Filter "c*.seg" | ForEach-Object { $_.Name }) -join ";") | Should -Be $filesBefore
        @(Get-ChildItem $dir -Filter "*.tmp").Count | Should -Be 0
        for ($i = 0; $i -lt $words.Count; $i++) {
            candidateRels $words[$i] $tree | Should -Be $candidatesBefore[$i]
        }
        # 止めなければ、同じ回は前の区画をまとめ直す（止めた回がまとめ直しだったこと）
        $again = updateGramIndexOf $tree.Index $tree.Gram "営業" $null 1
        $again.Merged | Should -BeTrue
        $again.Recounted | Should -Be 4
        (readGramToc $dir).Segments.Count | Should -Be 1
    }
}
Describe "検索のあいだに索引が書き換わっても、結果は漏れない（正しい絞り込みか、絞らない）" -Tag Io {
    BeforeAll {
        function script:grow {
            # 区画を足し続け、まとめ直しと外した区画の削除まで進める
            param ($tree)
            for ($i = 0; $i -lt 12; $i++) {
                putContentIndex $tree.Index "営業" "g$i" "G$i.xlsx" "追加の本文 $i" | Out-Null
                [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
            }
        }

        function script:assertNoMiss {
            # 絞らない（$null）か、モニターを含むファイルがすべて残っている
            param ($tree)
            $kept = candidateRels "モニター" $tree
            if ($null -ne $kept) {
                ($kept -split ";") | Should -Contain "営業\a\content_index.xlsx.001.tsv"
            }
        }
    }

    It "検索が区画を開いたまま、足す・まとめ直す・外した区画を消すが進んでも、開いた区画から同じ候補を読める" {
        $tree = newGramTree "$TestDrive\cc1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $dir = "$($tree.Gram)\営業"
        $toc = readGramToc $dir
        $held = New-Object System.Collections.Generic.List[object]
        foreach ($entry in $toc.Segments) {
            $held.Add((openGramSegment "$dir\$($entry.Name)" $entry.Length))
        }
        $grams = getSearchGramValues "モニター"
        $before = @($held | ForEach-Object { (@(getGramCandidates $_ $grams | Sort-Object) -join ",") })
        ($before -join "|") | Should -Not -Be ""
        try {
            { grow $tree } | Should -Not -Throw
            $after = @($held | ForEach-Object { (@(getGramCandidates $_ $grams | Sort-Object) -join ",") })
            ($after -join "|") | Should -Be ($before -join "|")
            foreach ($segment in $held) {
                $segment | Should -Not -BeNullOrEmpty
                $segment.Stream.CanRead | Should -BeTrue
                $segment.Names.Count | Should -BeGreaterThan 0
            }
            assertNoMiss $tree
        } finally {
            closeGramSegments $held.ToArray()
        }
    }

    It "目録を読んだあとで区画が消えても（古い目録のまま）、例外にならず、絞らないか漏れない" {
        $tree = newGramTree "$TestDrive\cc2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $stale = readGramToc "$($tree.Gram)\営業"
        grow $tree
        # 読んだ時点の目録が、そのあと消えた区画を指す
        Mock readGramToc { $stale }
        { candidateRels "モニター" $tree } | Should -Not -Throw
        $kept = candidateRels "モニター" $tree
        if ($null -ne $kept) {
            ($kept -split ";") | Should -Contain "営業\a\content_index.xlsx.001.tsv"
        }
    }

    It "検索の途中で目録が入れ替わっても（区画を開いたあと）、例外にならず、漏れない" {
        $tree = newGramTree "$TestDrive\cc3"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $script:swapTree = $tree
        # 区画を開いたあとに、索引の書き換え（足す・まとめ直す）が入る
        $real = ${function:openGramSegment}
        Mock openGramSegment {
            $segment = & $real @PSBoundParameters
            if (!$script:swapped) {
                $script:swapped = $true
                grow $script:swapTree
            }
            return $segment
        }
        $script:swapped = $false
        { candidateRels "モニター" $tree } | Should -Not -Throw
        $script:swapped | Should -BeTrue
        assertNoMiss $tree
    }
}
Describe "今の版の gram 索引（tests\testdata\compat\gram\v2）が今のコードで読める" -Tag Io {
    It "目録と区画を読み、検索語の候補を求められる（この見本は変えない・消さない。形を変えるなら新しい見本を足す）" -TestCases @(
        @{ word = "モニター"; expected = "営業\a\content_index.xlsx.001.tsv" }
        @{ word = "千代田区"; expected = "営業\b\content_index.xlsx.001.tsv" }
        @{ word = "world"; expected = "営業\c\content_index.xlsx.001.tsv" }
        @{ word = "存在しない"; expected = "" }
    ) {
        $dir = "${testDataDir}\compat\gram\v2"
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        $segment | Should -Not -BeNullOrEmpty
        try {
            $candidates = getGramCandidates $segment (getSearchGramValues $word)
            (@($candidates | Sort-Object | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be $expected
            $segment.Ticks[0] | Should -Be 638000000000000001
            $segment.Sizes[2] | Should -Be 300
            $segment.Header.Granularity | Should -BeExactly "document"
            $segment.Header.Fold | Should -BeExactly "lower-invariant-v1"
        } finally {
            closeGramSegments @($segment)
        }
    }
}

Describe "前の版の gram 索引（tests\testdata\compat\gram\v1）は読まずに作り直される" -Tag Io {
    BeforeEach {
        # 前の版の見本（この見本は変えない・消さない）を、同じ 3 つのファイルを持つインデックス「営業」の索引の置き場に写す
        $script:oldTree = newGramTree "$TestDrive\old$([guid]::NewGuid().ToString('N'))"
        $script:oldDir = "$($script:oldTree.Gram)\営業"
        [System.IO.Directory]::CreateDirectory($script:oldDir) | Out-Null
        foreach ($file in [System.IO.Directory]::GetFiles("${testDataDir}\compat\gram\v1")) {
            [System.IO.File]::Copy($file, "$($script:oldDir)\$([System.IO.Path]::GetFileName($file))")
        }
    }

    It "目録も区画も読まず、検索は絞らずに全部を照合する（目録はあるので、検索では見つけない）" {
        readGramToc $script:oldDir | Should -BeNullOrEmpty
        $segment = openGramSegment "$($script:oldDir)\g0000000001.seg" 499
        $segment | Should -BeNullOrEmpty
        ($null -eq (candidateRels "モニター" $script:oldTree)) | Should -BeTrue
        $files = (getContentIndexFiles @($script:oldTree.Index)).ContentIndexFiles
        testGramTocMissing $files $script:oldTree.Index $script:oldTree.Gram (New-Object 'System.Collections.Generic.HashSet[string]') | Should -BeFalse
    }

    It "画面を開いたときの裏の仕事（目録が読めないものだけを作る）が作り直し、前の版の区画を消す" {
        $summary = updateGramIndexes $script:oldTree.Index $script:oldTree.Gram $null 1 $true
        $summary.Files | Should -Be 3
        $toc = readGramToc $script:oldDir
        $toc | Should -Not -BeNullOrEmpty
        @($toc.Segments | ForEach-Object { $_.Name }) -join ";" | Should -Be "c0000000001.seg"
        [System.IO.File]::Exists("$($script:oldDir)\g0000000001.seg") | Should -BeFalse
        candidateRels "モニター" $script:oldTree | Should -Be "営業\a\content_index.xlsx.001.tsv"
        candidateRels "world" $script:oldTree | Should -Be "営業\c\content_index.xlsx.001.tsv"
        # 作り直した後は、裏の仕事が開くたびに数え直さない
        (updateGramIndexes $script:oldTree.Index $script:oldTree.Gram $null 1 $true).Files | Should -Be 0
    }
}

Describe "記録まで の区画（文書の一覧の後ろに、PowerShell の知らない部分を持つ）" -Tag Io {
    It "PowerShell は文書までの部分だけを読み、今と同じに絞る。作る側は作り直さない" {
        $tree = newGramTree "$TestDrive\rec1"
        $dir = "$($tree.Gram)\営業"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $items = sortGramItemsByName ([object[]](findContentIndexFiles $tree.Index "営業" $true))
        $values = @($items | ForEach-Object { , (getFileGramValues $_.Path $_.Ticks $_.Size) })
        $extra = @(@{ Tag = "RECL"; Bytes = [byte[]](1, 2, 3, 4, 5) }, @{ Tag = "RECT"; Bytes = [byte[]](9) })
        $name = getGramSegmentName 1
        $written = writeGramSegment "$dir\$name" $items $values $extra ${gramGranularityRecord}
        writeGramToc $dir @{ Segments = @(@{ Name = $name; Length = $written.Length }); Old = @(); Next = 2 }

        $segment = openGramSegment "$dir\$name" $written.Length
        try {
            $segment.Header.Granularity | Should -BeExactly "record"
            $segment.Header.Parts["RECL"].Length | Should -Be 5
        } finally {
            closeGramSegments @($segment)
        }
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
        (updateGramIndexOf $tree.Index $tree.Gram "営業").Files | Should -Be 0
        (readGramToc $dir).Segments[0].Name | Should -Be $name
    }

    It "文字のそろえ方の名前が違う区画は読まず、次の回に作り直す" {
        $tree = newGramTree "$TestDrive\fold1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $dir = "$($tree.Gram)\営業"
        $toc = readGramToc $dir
        $path = "$dir\$($toc.Segments[0].Name)"
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $text = [System.Text.Encoding]::ASCII.GetString($bytes, 0, 200)
        $at = $text.IndexOf("lower-invariant-v1")
        $at | Should -BeGreaterThan 0
        $bytes[$at + "lower-invariant-v".Length] = [byte][char]'9'
        [System.IO.File]::WriteAllBytes($path, $bytes)
        openGramSegment $path $toc.Segments[0].Length | Should -BeNullOrEmpty
        ($null -eq (candidateRels "モニター" $tree)) | Should -BeTrue
        (updateGramIndexOf $tree.Index $tree.Gram "営業").Files | Should -Be 3
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
    }
}

Describe "正規表現で、候補で照合した結果が全部で照合した結果と同じ" -Tag Io {
    It "<word>（<name>）" -TestCases @(
        @{ name = "区別しない"; word = 'モニ.ー'; case = $false; narrow = $true; isNull = $false }
        @{ name = "区別しない"; word = '見積.*書'; case = $false; narrow = $false; isNull = $false }
        @{ name = "区別しない"; word = '千代田区 見積\w'; case = $false; narrow = $false; isNull = $false }
        @{ name = "区別しない"; word = '保守サ+ービス'; case = $false; narrow = $true; isNull = $false }
        @{ name = "区別しない"; word = '27イン?チ'; case = $false; narrow = $false; isNull = $false }
        @{ name = "区別しない"; word = 'HELLO.*'; case = $false; narrow = $true; isNull = $false }
        @{ name = "区別する"; word = 'hello.*'; case = $true; narrow = $true; isNull = $false }
        @{ name = "区別する"; word = 'Hello.*'; case = $true; narrow = $true; isNull = $false }
        @{ name = "不正な式は文字どおり"; word = 'a\.bc**'; case = $false; narrow = $true; isNull = $false }
        @{ name = "不正な式は文字どおり"; word = '見積\.書\1'; case = $false; narrow = $true; isNull = $false }
        @{ name = "リテラルが無い式"; word = '\d{2}.'; case = $false; narrow = $false; isNull = $true }
        @{ name = "外側に | を持つ式"; word = 'モニ.ー|Hello'; case = $false; narrow = $false; isNull = $true }
    ) {
        $base = "$TestDrive\rx$([guid]::NewGuid().ToString('N'))"
        $tree = newGramTree $base
        putContentIndex $tree.Index "営業" "d" "D.xlsx" 'a\.bc** と 見積\.書\1 の文字どおりの行' | Out-Null
        putContentIndex $tree.Index "営業" "e" "E.xlsx" "見積もり書 見積書 hello 請求書" | Out-Null
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $files = getContentIndexFiles @($tree.Index)
        $full = searchContentIndex $word $files.ContentIndexFiles $false 0 $null $case
        $gram = getGramContentIndexFiles $word $false @($tree.Index) $tree.Index $tree.Gram
        if ($isNull) {
            $gram | Should -BeNullOrEmpty
            return
        }
        $gram | Should -Not -BeNullOrEmpty
        if ($narrow) {
            $gram.Gram.Candidates | Should -BeLessThan $gram.Gram.Total
        }
        $narrowed = searchContentIndex $word $gram.ContentIndexFiles $false 0 $null $case
        $full.Hits.Count | Should -BeGreaterThan 0
        (@($narrowed.Hits | ForEach-Object { "$($_.RelPath):$($_.LineNumber):$($_.Book)" }) -join "|") | Should -Be (@($full.Hits | ForEach-Object { "$($_.RelPath):$($_.LineNumber):$($_.Book)" }) -join "|")
    }
}

Describe "名前の並びが「部署1」「部署10」のようなときも、すべてのファイルが区画に載る" -Tag Io {
    BeforeAll {
        function script:newOrderTree {
            param ([string]$base)
            $index = "$base\index"
            foreach ($n in 0, 1, 2, 9, 10, 11) {
                $text = if ($n -eq 10) { "対象の語を含む行" } else { "別の本文 $n" }
                putContentIndex $index "営業" "部署$n\年度0" "B$n.xlsx" $text | Out-Null
            }
            return @{ Index = $index; Gram = "$base\gram" }
        }
    }

    It "語を含まないファイルは、どれも外れる（区画に載らず毎回照合されるファイルが無い）" {
        $tree = newOrderTree "$TestDrive\ord1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        @((candidateRels "対象の語" $tree) -split ";").Count | Should -Be 1
        (candidateRels "対象の語" $tree) | Should -BeLike "*部署10*"
    }

    It "名前が昇順でない区画（前の版が作ったもの）は、次の更新でまとめ直して直す" {
        $tree = newOrderTree "$TestDrive\ord2"
        # 前の版と同じ、並べ替わらない並び（列挙した順）で区画を作る
        $dir = "$($tree.Gram)\営業"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $items = [object[]](findContentIndexFiles $tree.Index "営業" $true)
        $values = @($items | ForEach-Object { , (getFileGramValues $_.Path $_.Ticks $_.Size) })
        $name = getGramSegmentName 1
        $written = writeGramSegment "$dir\$name" $items $values
        writeGramToc $dir @{ Segments = @(@{ Name = $name; Length = $written.Length }); Old = @(); Next = 2 }
        $segment = openGramSegment "$dir\$name" $written.Length
        try { testGramNamesSorted $segment.Names | Should -BeFalse } finally { closeGramSegments @($segment) }
        # 名前が見つからないファイルは外れず、毎回照合される
        @((candidateRels "対象の語" $tree) -split ";").Count | Should -BeGreaterThan 1
        # 何も変わっていなくても、次の更新でまとめ直され、絞り込みが効くようになる
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Merged | Should -BeTrue
        @((candidateRels "対象の語" $tree) -split ";").Count | Should -Be 1
        # 直ったあとは、毎回まとめ直さない
        (updateGramIndexOf $tree.Index $tree.Gram "営業").Merged | Should -BeFalse
    }
}

Describe "絞りの条件（newSearchFilter）で絞った候補" -Tag Io {
    BeforeAll {
        # 速さの計測の語（0 件・まれ・散らばる組・1 文字など）の当たり方が分かれる 4 つのファイルを持つインデックス「営業」を 1 回だけ作る
        # （どのテストも読むだけ）
        $index = "$TestDrive\filter\index"
        putContentIndex $index "営業" "a" "A.xlsx" "見積書 該当" | Out-Null
        putContentIndex $index "営業" "b" "B.xlsx" "契約期間 要約書 注文" | Out-Null
        putContentIndex $index "営業" "c" "C.xlsx" "請求明細 納品 ゑ Hello" | Out-Null
        putContentIndex $index "営業" "d" "D.xlsx" "見積の請求書 12345" | Out-Null
        $script:filterTree = @{ Index = $index; Gram = "$TestDrive\filter\gram" }
        [void](updateGramIndexOf $script:filterTree.Index $script:filterTree.Gram "営業")
    }

    It "<name>「<word>」は今の絞りと同じ候補（<expected>）" -TestCases @(
        @{ name = "0 件"; word = "該当無し"; simple = $true; expected = "" }
        @{ name = "まれ"; word = "見積書"; simple = $true; expected = "a" }
        @{ name = "大量（1 文字）"; word = "の"; simple = $true; expected = $null }
        @{ name = "正規表現（文字なし）"; word = '^\d{5}\t'; simple = $false; expected = $null }
        @{ name = "正規表現（文字あり）"; word = "見積.*書"; simple = $false; expected = "a;d" }
        @{ name = "散らばる組（同じファイルの離れた所に両方の組がある）"; word = "契約書"; simple = $true; expected = "b" }
        @{ name = "散らばる組（4 文字）"; word = "請求明細"; simple = $true; expected = "c" }
        @{ name = "多い"; word = "注文"; simple = $true; expected = "b" }
        @{ name = "上限近くに散らばる"; word = "納品"; simple = $true; expected = "c" }
        @{ name = "1 文字"; word = "ゑ"; simple = $true; expected = $null }
        @{ name = "数字"; word = "2345"; simple = $true; expected = "d" }
        @{ name = "英字の大小"; word = "hELLO"; simple = $true; expected = "c" }
    ) {
        $got = candidateRels $word $script:filterTree $simple
        if ($null -eq $expected) {
            ($null -eq $got) | Should -BeTrue
            (testGramFilterUsable (newSearchFilter $word $simple)) | Should -BeFalse
        } else {
            $want = @($expected -split ";" | Where-Object { $_ } | ForEach-Object { "営業\$_\content_index.xlsx.001.tsv" }) -join ";"
            $got | Should -BeExactly $want
        }
    }

    It "節が 2 つのときは、両方の節を満たすファイルだけ" {
        $tree = $script:filterTree
        $filter = newSearchFilter "見積" $true
        $filter.Clauses = @($filter.Clauses[0], (newSearchFilter "請求" $true).Clauses[0])
        $dir = "$($tree.Gram)\営業"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try {
            (@(getGramFilterCandidates $segment $filter | Sort-Object | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\d\content_index.xlsx.001.tsv"
        } finally {
            closeGramSegments @($segment)
        }
    }
}
Describe "C# の部品で作れなかったとき" -Tag Io {
    It "C# の部品が例外を出したら、PowerShell の道で 文書まで の区画を作り、一時ファイルを残さない" {
        $tree = newGramTree "$TestDrive\nativefail"
        Mock getNativeCore { [pscustomobject]@{ Contract = 0 } }
        Mock scanNativeGramFiles { throw "C# の部品の例外" }
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業" $null 1
        Should -Invoke scanNativeGramFiles -Times 1 -Exactly
        $result.Files | Should -Be 3
        $dir = "$($tree.Gram)\営業"
        $toc = readGramToc $dir
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        try { $segment.Header.Granularity | Should -BeExactly "document" } finally { closeGramSegments @($segment) }
        @([System.IO.Directory]::GetFiles($dir, "*.tmp")).Count | Should -Be 0
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
    }

    It "C# の部品で作るのに失敗したら、理由を返して印を残し、同じ DLL の間は細かさのために作り直さない。DLL の版が変わったら試し直す" {
        $tree = newGramTree "$TestDrive\nativemark"
        $dir = "$($tree.Gram)\営業"
        $script:fakeMark = "mark-1"
        Mock getNativeCore { [pscustomobject]@{ Contract = 0; Mark = $script:fakeMark } }
        Mock scanNativeGramFiles { throw "C# の部品の例外" }
        $summary = updateGramIndexes $tree.Index $tree.Gram $null 1
        $summary.Files | Should -Be 3
        @($summary.NativeFailed).Count | Should -Be 1
        $summary.NativeFailed[0].Name | Should -Be "営業"
        $summary.NativeFailed[0].Reason | Should -Match "C# の部品の例外"
        readGramNativeFailedMark $dir | Should -BeExactly "mark-1"
        # 同じ DLL: 文書まで の区画が残っていても作り直さない（インデックス作成の回・画面を開いたときの裏の仕事）
        (updateGramIndexOf $tree.Index $tree.Gram "営業" $null 1).Files | Should -Be 0
        testGramIndexWanted $dir "record" "mark-1" | Should -BeFalse
        (updateGramIndexes $tree.Index $tree.Gram $null 1 $true).Files | Should -Be 0
        Should -Invoke scanNativeGramFiles -Times 1 -Exactly
        # DLL の版が変わったら、作り直しを試す（また落ちれば、新しい版の印になる）
        testGramIndexWanted $dir "record" "mark-2" | Should -BeTrue
        $script:fakeMark = "mark-2"
        $again = updateGramIndexOf $tree.Index $tree.Gram "営業" $null 1
        $again.Merged | Should -BeTrue
        $again.NativeFailed | Should -Match "C# の部品の例外"
        Should -Invoke scanNativeGramFiles -Times 2 -Exactly
        readGramNativeFailedMark $dir | Should -BeExactly "mark-2"
        # 印は書く・消すができる
        writeGramNativeFailedMark $dir $null
        readGramNativeFailedMark $dir | Should -BeExactly ""
    }

    It "C# の部品が使えないときは、画面を開いたときの裏の仕事は目録のあるインデックスを作り直さない" {
        $tree = newGramTree "$TestDrive\wanted"
        $dir = "$($tree.Gram)\営業"
        testGramIndexWanted $dir "document" | Should -BeTrue
        setNativeCoreEnabled $false
        try { [void](updateGramIndexOf $tree.Index $tree.Gram "営業") } finally { setNativeCoreEnabled $true }
        testGramIndexWanted $dir "document" | Should -BeFalse
        testGramIndexWanted $dir "record" | Should -BeTrue
        # 区画が壊れていれば作る
        $toc = readGramToc $dir
        [System.IO.File]::WriteAllBytes("$dir\$($toc.Segments[0].Name)", [byte[]](1, 2, 3))
        testGramIndexWanted $dir "record" | Should -BeTrue
    }
}
