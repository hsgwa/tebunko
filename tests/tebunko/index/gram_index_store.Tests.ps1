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

    It "区画が上限を超えたら 1 つにまとめ直し、外した区画は 1 世代だけ残し、その次に消す" {
        $tree = newGramTree "$TestDrive\s6"
        $dir = "$($tree.Gram)\営業"
        for ($i = 0; $i -lt 9; $i++) {
            putContentIndex $tree.Index "営業" "n$i" "N$i.xlsx" "追加の本文 $i" | Out-Null
            $r = updateGramIndexOf $tree.Index $tree.Gram "営業"
        }
        $r.Merged | Should -BeTrue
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
        @{ name = "区画を壊した"; action = { param($dir) [System.IO.File]::WriteAllBytes((Get-ChildItem $dir -Filter "g*.seg" | Select-Object -First 1).FullName, [byte[]](1, 2, 3)) } }
        @{ name = "区画を消した"; action = { param($dir) Remove-Item (Get-ChildItem $dir -Filter "g*.seg" | Select-Object -First 1).FullName } }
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
        [System.IO.File]::WriteAllText("$dir\g0000000099.seg", "x")
        [System.IO.File]::WriteAllText("$dir\g0000000098.seg.tmp", "x")
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        [System.IO.File]::Exists("$dir\g0000000099.seg") | Should -BeFalse
        [System.IO.File]::Exists("$dir\g0000000098.seg.tmp") | Should -BeFalse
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

Describe "getFileGramData" -Tag Io {
    It "読む間に変わりうる・大きすぎる・読めないファイルは \$null" {
        $tree = newGramTree "$TestDrive\f1"
        $item = (findContentIndexFiles $tree.Index "営業" $true)[0]
        (getFileGramData $item.Path $item.Ticks $item.Size).Grams.Count | Should -BeGreaterThan 0
        getFileGramData $item.Path ($item.Ticks + 1) $item.Size | Should -BeNullOrEmpty
        getFileGramData $item.Path $item.Ticks ($item.Size + 1) | Should -BeNullOrEmpty
        getFileGramData "$TestDrive\f1\none.tsv" 1 1 | Should -BeNullOrEmpty
    }

    It "検索語の 2-gram は、その語を含む本文の 2-gram に必ず入る（addTextGrams と同じ値）" {
        $tree = newGramTree "$TestDrive\f2"
        $item = (findContentIndexFiles $tree.Index "営業" $true) | Where-Object { $_.RelPath -like "*\c\*" }
        $values = (getFileGramData $item.Path $item.Ticks $item.Size).Grams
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

Describe "getFilesGramData（スレッドに分けて数える）" -Tag Io {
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
        $single = getFilesGramData $items 1
        Should -Invoke newWorkerState -Times 0 -Exactly
        $pooled = getFilesGramData $items 2
        Should -Invoke newWorkerState -Times 1 -Exactly
        $pooled.Count | Should -Be $items.Count
        for ($i = 0; $i -lt $items.Count; $i++) {
            $pooled[$i] | Should -Not -BeNullOrEmpty
            ($pooled[$i].Grams -join ",") | Should -Be ($single[$i].Grams -join ",")
        }
    }

    It "スレッドに分けた数え方も、止めるよう言われたら数えずに `$null を返す" {
        $items = newManyItems "$TestDrive\w2"
        ${gramTaskFiles} = 2
        $real = ${function:newWorkerState}
        Mock newWorkerState { & $real @args }
        $stopped = getFilesGramData $items 2 { $true }
        Should -Invoke newWorkerState -Times 1 -Exactly
        @($stopped | Where-Object { $null -ne $_ }).Count | Should -Be 0
    }

    It "更新日時が違うファイルは、スレッドに分けても `$null になる" {
        $items = newManyItems "$TestDrive\w3"
        ${gramTaskFiles} = 2
        $items[3] = @{ Path = $items[3].Path; Ticks = $items[3].Ticks + 1; Size = $items[3].Size }
        $real = ${function:newWorkerState}
        Mock newWorkerState { & $real @args }
        $pooled = getFilesGramData $items 2
        Should -Invoke newWorkerState -Times 1 -Exactly
        $pooled[3] | Should -BeNullOrEmpty
        $pooled[2] | Should -Not -BeNullOrEmpty
    }
}
Describe "まとめ直しの基準（生きている組の数）" -Tag Io {
    BeforeAll {
        function script:segmentCount {
            param ($tree)
            return (readGramToc "$($tree.Gram)\営業").Segments.Count
        }
    }

    It "まとめて 2 区画以上になったあと、次の 1 回ではまとめない" {
        ${gramBatchPostings} = 30
        $tree = newGramTree "$TestDrive\mg1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $merged = $false
        for ($i = 0; $i -lt 60 -and !$merged; $i++) {
            putContentIndex $tree.Index "営業" "m$i" "M$i.xlsx" "追加の帳票 $i の本文です" | Out-Null
            $merged = (updateGramIndexOf $tree.Index $tree.Gram "営業").Merged
        }
        $merged | Should -BeTrue
        (segmentCount $tree) | Should -BeGreaterOrEqual 2
        putContentIndex $tree.Index "営業" "next" "Next.xlsx" "まとめた直後に足す本文" | Out-Null
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Added | Should -BeGreaterThan 0
        $result.Merged | Should -BeFalse
    }

    It "同じファイルを何度も変えて足し続けても、区画の数がまとめた後の数 + 8 を超えない" {
        ${gramBatchPostings} = 30
        $tree = newGramTree "$TestDrive\mg2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $max = 0
        for ($i = 0; $i -lt 50; $i++) {
            putContentIndex $tree.Index "営業" "b" "B.xlsx" "千代田区の見積書 第 $i 版の内容" | Out-Null
            [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
            $max = [Math]::Max($max, (segmentCount $tree))
        }
        # 今ある 3 ファイルの組は 100 に満たない（まとめた後は 4 区画以下）。重複を数えていると、これを大きく超えて増える
        $max | Should -BeLessOrEqual ([Math]::Ceiling(100 / 30) + 8 + 1)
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
Describe "前の版の gram 索引（tests\testdata\compat\gram\v1）が今のコードで読める" -Tag Io {
    It "目録と区画を読み、検索語の候補を求められる（この見本は変えない・消さない。形を変えるなら新しい見本を足す）" -TestCases @(
        @{ word = "モニター"; expected = "営業\a\content_index.xlsx.001.tsv" }
        @{ word = "千代田区"; expected = "営業\b\content_index.xlsx.001.tsv" }
        @{ word = "world"; expected = "営業\c\content_index.xlsx.001.tsv" }
        @{ word = "存在しない"; expected = "" }
    ) {
        $dir = "${testDataDir}\compat\gram\v1"
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        $segment | Should -Not -BeNullOrEmpty
        try {
            $candidates = getGramCandidates $segment (getSearchGramValues $word)
            (@($candidates | Sort-Object | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be $expected
            $segment.Ticks[0] | Should -Be 638000000000000001
            $segment.Sizes[2] | Should -Be 300
        } finally {
            closeGramSegments @($segment)
        }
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

Describe "区画の場所の一覧とブロック表（版 2）" -Tag Io {
    BeforeAll {
        function script:openOnlySegment {
            param ([string]$dir)
            $toc = readGramToc $dir
            return openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        }

        function script:newShapeTree {
            # 図形・コメント・開始行つきの場所、行の長い場所、複数の元ファイルを持つ本文インデックスを作る
            param ([string]$base)
            $index = "$base\index"
            $path = "$index\営業\a\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            $long = ((1..400 | ForEach-Object { "行 $_ " + ("x" * 90) }) -join "`n")
            writeContentIndexFile $path (convertToContentIndexText @(
                    @{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "本体の行`n二行目" }, @{ Place = "S[図形]"; Text = "A1`t図形の文字" }, @{ Place = "S[コメント]"; Text = "B2`tコメント" }, @{ Place = "長い"; Text = $long }) }
                    @{ Name = "B.xlsx"; Places = @(@{ Place = "T"; Text = "別のファイル" }) }))
            return @{ Index = $index; Gram = "$base\gram"; Path = $path }
        }
    }

    It "場所の一覧の節が readContentIndexPlaces と同じ場所を返す" {
        $tree = newShapeTree "$TestDrive\pl1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $segment = openOnlySegment "$($tree.Gram)\営業"
        try {
            testGramSegmentCurrent $segment.Header | Should -BeTrue
            $table = readGramPlaceTable $segment
            $expected = readContentIndexPlaces (readContentIndexText $tree.Path)
            $got = getGramFilePlaces $table 0
            $got.Count | Should -Be $expected.Count
            for ($i = 0; $i -lt $expected.Count; $i++) {
                foreach ($key in @("Book", "Location", "CellPrefixed", "FirstLine", "Start", "End")) {
                    $got[$i][$key] | Should -Be $expected[$i][$key]
                }
            }
            ($got | Where-Object { $_.CellPrefixed }).Count | Should -Be 2
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "ブロック表から、文字の位置の行番号を出せる（全文を数えた行番号と同じ）" {
        $tree = newShapeTree "$TestDrive\pl2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $segment = openOnlySegment "$($tree.Gram)\営業"
        try {
            $text = readContentIndexText $tree.Path
            $text.Length | Should -BeGreaterThan ${gramBlockChars}
            $placeTable = readGramPlaceTable $segment
            $blockTable = readGramBlockTable $segment
            $blockTable.Lengths[0] | Should -Be $text.Length
            $start = $placeTable.FileStarts[0]
            $count = $placeTable.FileStarts[1] - $start
            $places = @{ Count = $count; Start = $placeTable.Start[$start..($start + $count - 1)]; End = $placeTable.End[$start..($start + $count - 1)]; FirstLine = $placeTable.FirstLine[$start..($start + $count - 1)] }
            $blockStart = $blockTable.FileStarts[0]
            $blockCount = $blockTable.FileStarts[1] - $blockStart
            $blocks = @{ Count = $blockCount; Place = $blockTable.Place[$blockStart..($blockStart + $blockCount - 1)]; Char = $blockTable.Char[$blockStart..($blockStart + $blockCount - 1)]; Line = $blockTable.Line[$blockStart..($blockStart + $blockCount - 1)] }
            $expectedPlaces = readContentIndexPlaces $text
            $block = ${gramBlockChars}
            # ブロックの境目の前後と、場所ごとの先頭付近・末尾の文字
            $positions = @(($block - 1), $block, ($block + 1), (2 * $block - 1), (2 * $block))
            foreach ($place in $expectedPlaces) { $positions += @($place.Start, ($place.End - 1)) }
            foreach ($p in $positions) {
                $owner = @($expectedPlaces | Where-Object { $_.Start -le $p -and $p -lt $_.End })[0]
                if ($null -eq $owner) { continue }
                $anchor = findGramLineAnchor $places $blocks $p
                $lineNumber = $anchor.Line + (countGramLineFeeds $text $anchor.Char $p)
                $expected = $owner.FirstLine + (countGramLineFeeds $text $owner.Start $p)
                $lineNumber | Should -Be $expected
            }
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "区画は節 1 から 6 を持ち、組 → ファイルは前の版と同じ答えを返す" {
        $tree = newGramTree "$TestDrive\pl3"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $segment = openOnlySegment "$($tree.Gram)\営業"
        try {
            @($segment.Header.Sections.Keys | Sort-Object) | Should -Be @(1, 2, 3, 4, 5, 6)
            $segment.Header.Normalization | Should -Be 1
            $segment.Names.Count | Should -Be 3
            (@(getGramCandidates $segment (getSearchGramValues "モニター") | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
        } finally {
            closeGramSegments @($segment)
        }
    }
}

Describe "前の版（版 1）の gram 索引を、本文インデックスから版 2 に作り直す" -Tag Io {
    BeforeAll {
        function script:copyLegacyGram {
            # 前の版の見本（compat\gram\v1）を、インデックス「営業」の gram 索引の置き場に写す
            param ($tree)
            $dir = "$($tree.Gram)\営業"
            [System.IO.Directory]::CreateDirectory($dir) | Out-Null
            Copy-Item "${testDataDir}\compat\gram\v1\*" $dir
            return $dir
        }

        function script:getTreeHashes {
            param ($tree)
            return (@(Get-ChildItem $tree.Index -Recurse -File | Sort-Object FullName | ForEach-Object { "$($_.FullName.Substring($tree.Index.Length)):$((Get-FileHash $_.FullName).Hash)" }) -join "|")
        }
    }

    It "版 1 の区画を読むと作り直しの対象になる（ファイルの絞り込みは今までどおり）" {
        $tree = newGramTree "$TestDrive\mg1"
        $dir = copyLegacyGram $tree
        (readGramToc $dir).Version | Should -Be 1
        (readGramTocVersion $dir) | Should -Be 1
        $segment = openOnlySegment $dir
        try {
            $segment.Header.Version | Should -Be 1
            testGramSegmentCurrent $segment.Header | Should -BeFalse
            (@(getGramCandidates $segment (getSearchGramValues "モニター") | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
        } finally {
            closeGramSegments @($segment)
        }
        @(findLegacyGramIndexNames $tree.Index $tree.Gram) | Should -Be @("営業")
    }

    It "版 1 の索引を、本文インデックスから版 2 に作り直す（本文インデックスは 1 バイトも変えない）" {
        $tree = newGramTree "$TestDrive\mg2"
        $dir = copyLegacyGram $tree
        $before = getTreeHashes $tree
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業"
        $result.Merged | Should -BeTrue
        $result.Files | Should -Be 3
        (readGramToc $dir).Version | Should -Be 2
        $segment = openOnlySegment $dir
        try {
            testGramSegmentCurrent $segment.Header | Should -BeTrue
            $segment.Names.Count | Should -Be 3
        } finally {
            closeGramSegments @($segment)
        }
        getTreeHashes $tree | Should -Be $before
        @(findLegacyGramIndexNames $tree.Index $tree.Gram).Count | Should -Be 0
        candidateRels "モニター" $tree | Should -Be "営業\a\content_index.xlsx.001.tsv"
    }

    It "移行の途中で止めても、前の目録のまま検索できる（結果は全文の経路と同じ）" {
        $tree = newGramTree "$TestDrive\mg3"
        $dir = copyLegacyGram $tree
        $result = updateGramIndexOf $tree.Index $tree.Gram "営業" { $true }
        $result.Stopped | Should -BeTrue
        (readGramTocVersion $dir) | Should -Be 1
        $all = (getContentIndexFiles @($tree.Index)).ContentIndexFiles
        $full = searchContentIndex "モニター" $all $true 0
        $narrow = getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram
        $files = @(if ($null -eq $narrow) { $all } else { $narrow.ContentIndexFiles })
        $part = searchContentIndex "モニター" $files $true 0
        $part.HitTotal | Should -Be $full.HitTotal
        $full.HitTotal | Should -Be 1
    }

    It "進み具合を知らせる" {
        $tree = newGramTree "$TestDrive\mg4"
        $script:progressLog = New-Object System.Collections.Generic.List[string]
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業" -onProgress { param ($name, $done, $total) $script:progressLog.Add("$name $done/$total") })
        $script:progressLog[$script:progressLog.Count - 1] | Should -Be "営業 6/6"
    }
}

Describe "版 2 の gram 索引の見本（tests\testdata\compat\gram\v2）が今のコードで読める" -Tag Io {
    It "目録・区画・場所の一覧・ブロック表を読める（この見本は変えない・消さない。形を変えるなら新しい見本を足す）" {
        $dir = "${testDataDir}\compat\gram\v2"
        $toc = readGramToc $dir
        $toc.Version | Should -Be 2
        $toc.Segments.Count | Should -Be 1
        $segment = openGramSegment "$dir\$($toc.Segments[0].Name)" $toc.Segments[0].Length
        $segment | Should -Not -BeNullOrEmpty
        try {
            testGramSegmentCurrent $segment.Header | Should -BeTrue
            $segment.Header.Normalization | Should -Be 1
            $segment.Ticks[0] | Should -Be 638000000000000001
            $segment.Sizes[2] | Should -Be 300
            (@(getGramCandidates $segment (getSearchGramValues "千代田区") | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\b\content_index.xlsx.001.tsv"
            $table = readGramPlaceTable $segment
            $second = getGramFilePlaces $table 1
            $second.Count | Should -Be 2
            $second[0].Book | Should -Be "B.xlsx"
            $second[1].Location | Should -Be "S[図形]"
            $second[1].CellPrefixed | Should -BeTrue
            $blocks = readGramBlockTable $segment
            $blocks.Lengths.Count | Should -Be 3
            $blocks.Place[$blocks.FileStarts[1]] | Should -Be 0
        } finally {
            closeGramSegments @($segment)
        }
    }
}

Describe "プレビューが、目当ての行のブロックの位置から読む" -Tag Io {
    BeforeAll {
        function script:newPreviewTree {
            param ([string]$base)
            $index = "$base\index"
            $path = "$index\営業\a\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            $body = ((1..3000 | ForEach-Object { "行 $_ " + ("x" * 30) }) -join "`n")
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = "最初の場所" }, @{ Place = "T"; Text = $body }) }, @{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = "別" }) }))
            return @{ Index = $index; Gram = "$base\gram"; Path = $path }
        }

        function script:rowText {
            param ($result)
            return (@($result.Rows | ForEach-Object { "$($_.LineNumber):$($_.Line)" }) -join "|") + "/$($result.End)"
        }
    }

    It "区画が使えるとき、全体を読まず、全体を読んだときと同じ行を返す" -TestCases @(
        @{ first = 1 }
        @{ first = 2 }
        @{ first = 1500 }
        @{ first = 2999 }
        @{ first = 3000 }
    ) {
        $tree = newPreviewTree "$TestDrive\pv$first"
        $workspace = newTestWorkspace @{ IndexDir = $tree.Index; GramDir = $tree.Gram }
        $expected = rowText (readContentIndexLines $tree.Path "A.xlsx" "T" $first 5)
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        Mock readContentIndexPlaces { throw "全体を読まないはず" }
        Mock readContentIndexText { throw "全体を読まないはず" }
        $got = readContentIndexLines $tree.Path "A.xlsx" "T" $first 5
        rowText $got | Should -Be $expected
        Should -Invoke readContentIndexText -Times 0 -Exactly
        $got.Marks | Should -Not -BeNullOrEmpty
        if ($first -gt 1000) {
            # 読み始めの位置（目当ての行より手前の控え）が入っている
            @($got.Marks.Checkpoints["A.xlsx`tT"].Keys | Where-Object { $_ -gt 1 -and $_ -le $first }).Count | Should -BeGreaterThan 0
        }
    }

    It "ファイルが区画より新しいときは、今までどおり全体を読む" {
        $tree = newPreviewTree "$TestDrive\pvnew"
        $workspace = newTestWorkspace @{ IndexDir = $tree.Index; GramDir = $tree.Gram }
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $item = (findContentIndexFiles $tree.Index "営業" $true)[0]
        getGramPreviewMarks $tree.Path $item.Ticks $item.Size "A.xlsx" "T" 100 $tree.Index $tree.Gram | Should -Not -BeNullOrEmpty
        # 区画を作ったあとで更新日時が変わった
        getGramPreviewMarks $tree.Path ($item.Ticks + 1) $item.Size "A.xlsx" "T" 100 $tree.Index $tree.Gram | Should -BeNullOrEmpty
        getGramPreviewMarks $tree.Path ($item.Ticks) ($item.Size + 1) "A.xlsx" "T" 100 $tree.Index $tree.Gram | Should -BeNullOrEmpty
        getGramPreviewMarks $tree.Path $item.Ticks $item.Size "A.xlsx" "なし" 100 $tree.Index $tree.Gram | Should -BeNullOrEmpty
        getGramPreviewMarks "$TestDrive\other\x.tsv" $item.Ticks $item.Size "A.xlsx" "T" 100 $tree.Index $tree.Gram | Should -BeNullOrEmpty
    }
}

Describe "区画の組の表（節 5）と位置の並び（節 6）" -Tag Io {
    BeforeAll {
        function script:newPositionTree {
            param ([string]$base)
            $index = "$base\index"
            $path = "$index\営業\a\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            $body = ((1..400 | ForEach-Object { "行$_ 見積書 $_ 請求書 あいうえお" }) -join "`n")
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "A.xlsx"; Places = @(@{ Place = "S"; Text = $body }, @{ Place = "S[図形]"; Text = "A1`t見積書" }) }, @{ Name = "B.xlsx"; Places = @(@{ Place = "S"; Text = "別 見積書" }) }))
            return @{ Index = $index; Gram = "$base\gram"; Path = $path }
        }

        function script:getBruteForcePositions {
            # 本文の中の、場所の中の偶数位置にある組の位置を、1 文字ずつ見て求める（索引の答え合わせ）
            param ([string]$text, [uint32]$gram, $places)
            $lower = $text.ToLowerInvariant()
            $found = New-Object System.Collections.Generic.List[int]
            for ($p = 0; $p -lt $lower.Length - 1; $p += 2) {
                if ([uint32]([long][int]$lower[$p] + 65536L * [long][int]$lower[$p + 1]) -ne $gram) { continue }
                $inside = $true
                foreach ($place in $places) { if ($p -ge $place.Start -and $p + 1 -lt $place.End) { $inside = $true; break } else { $inside = $false } }
                if ($inside) { $found.Add($p) }
            }
            return , $found.ToArray()
        }
    }

    It "位置の並びは、全文を 1 文字ずつ見て求めた偶数位置と同じ。頻出の組は位置を持たず、組の表に出現数が出る" {
        $tree = newPositionTree "$TestDrive\ps1"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $segment = openOnlySegment "$($tree.Gram)\営業"
        try {
            $text = readContentIndexText $tree.Path
            $places = readContentIndexPlaces $text
            $stream = $segment.Stream
            $dir = readGramPositionDir $stream $segment.Header.Sections[6] $segment.Header.FileCount
            $dir.Length | Should -Be ($segment.Header.FileCount + 1)
            $file = readGramPositionFile $stream $dir[0]
            $file | Should -Not -BeNullOrEmpty
            $checked = 0
            foreach ($word in @("見積", "請求", "あい", "うえ", "行1")) {
                $gram = [uint32]([long][int]$word[0] + 65536L * [long][int]$word[1])
                $entry = findGramTableEntry $stream $segment.Header.Sections[5] $gram
                if ($null -eq $entry) { continue }
                $expected = getBruteForcePositions $text $gram $places
                $entry.Count | Should -Be $expected.Count
                if ($entry.HasPos) {
                    $list = getGramPositionList $stream (readGramPositionFile $stream $dir[0]) $gram
                    ($list -join ",") | Should -Be ($expected -join ",")
                    $checked++
                } else {
                    # 頻出の組は位置を持たない（出現数だけ）
                    $entry.Count | Should -BeGreaterThan 100
                }
            }
            $checked | Should -BeGreaterThan 0
            # メタ情報の行（ファイル名・場所の名前）の中の組は入らない
            $meta = [uint32]([long][int][char]"S" + 65536L * [long][int][char]"[")
            $entryMeta = findGramTableEntry $stream $segment.Header.Sections[5] $meta
            ($null -eq $entryMeta) | Should -BeTrue
        } finally {
            closeGramSegments @($segment)
        }
    }

    It "位置の並びの塊が、ファイルごとに別々に読める（ファイルの数だけ・順番どおり）" {
        $tree = newPositionTree "$TestDrive\ps2"
        [void](updateGramIndexOf $tree.Index $tree.Gram "営業")
        $segment = openOnlySegment "$($tree.Gram)\営業"
        try {
            $dir = readGramPositionDir $segment.Stream $segment.Header.Sections[6] $segment.Header.FileCount
            $dir[0] | Should -BeLessThan $dir[$dir.Length - 1]
            (readGramPositionFile $segment.Stream $dir[0]).Entries | Should -BeGreaterThan 0
        } finally {
            closeGramSegments @($segment)
        }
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
