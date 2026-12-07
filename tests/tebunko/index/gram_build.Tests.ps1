# gram 索引を作る時機と、作る側どうしの排他（tebunko\index\gram_build.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newBuildWorkspace {
        # インデックス「営業」に 3 つの本文インデックスのファイルを置いたワークスペースを作る（gram 索引はまだ無い。取り込んだだけ・前の版の索引を消した後と同じ形）
        param ([string]$name)
        $ws = [Workspace]::new("$TestDrive\$name")
        foreach ($entry in @(@("a", "A.xlsx", "モニター 27インチ 保守サービス"), @("b", "B.xlsx", "千代田区 見積書"), @("c", "C.xlsx", "Hello World"))) {
            $path = "$($ws.IndexDir)\営業\$($entry[0])\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $entry[1]; Places = @(@{ Place = "S"; Text = $entry[2] }) }))
        }
        return $ws
    }

    function script:getHitKeys {
        # 照合した結果（ファイル・行番号・元のファイル名）を 1 つの文字列にする
        param ([string]$word, $files)
        $result = searchContentIndex $word $files $true 0
        return (@($result.Hits | ForEach-Object { "$($_.RelPath):$($_.LineNumber):$($_.Book)" }) -join "|")
    }
}

Describe "gram 索引の鍵（enterGramLock）" -Tag Io {
    It "持っている間は、もう 1 つは取れない。放すと取れ、鍵のファイルは消える" {
        $dir = "$TestDrive\lock1"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $first = enterGramLock $dir
        try {
            $first.Acquired | Should -BeTrue
            [System.IO.File]::Exists("$dir\gram.lock") | Should -BeTrue
            $second = enterGramLock $dir
            $second.Acquired | Should -BeFalse
        } finally {
            closeAppLock $first
        }
        [System.IO.File]::Exists("$dir\gram.lock") | Should -BeFalse
        $again = enterGramLock $dir
        $again.Acquired | Should -BeTrue
        closeAppLock $again
    }

    It "インデックス作成の鍵とは別（インデックス作成の鍵を持っていても取れる。裏の仕事がインデックス作成を断らせない）" {
        $dir = "$TestDrive\lock2"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $indexer = enterIndexerLock $dir
        try {
            $indexer.Acquired | Should -BeTrue
            $gram = enterGramLock $dir
            $gram.Acquired | Should -BeTrue
            closeAppLock $gram
        } finally {
            exitIndexerLock $indexer
        }
    }

    It "closeAppLock は `$null・2 回目でも例外にしない" {
        { closeAppLock $null } | Should -Not -Throw
        $dir = "$TestDrive\lock3"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $lock = enterGramLock $dir
        closeAppLock $lock
        { closeAppLock $lock } | Should -Not -Throw
    }
}

Describe "waitGramLock" -Tag Io {
    It "空いていればすぐ取る。持たれている間は、止める印か時間切れで `$null を返す" {
        $dir = "$TestDrive\wait1"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $held = waitGramLock $dir $null 1000 10
        $held.Acquired | Should -BeTrue
        try {
            $script:polls = 0
            waitGramLock $dir { $script:polls++; $script:polls -ge 3 } 0 10 | Should -BeNullOrEmpty
            $script:polls | Should -Be 3
            waitGramLock $dir $null 50 10 | Should -BeNullOrEmpty
        } finally {
            closeAppLock $held
        }
    }
}

Describe "鍵のファイルを開けないとき・フォルダが無いとき" -Tag Io {
    It "鍵のファイルを開けない（アクセス拒否）ときは、時間切れまで取り直し、最後の理由を投げる。理由は gram 索引の鍵の文面" {
        $dir = "$TestDrive\denied1"
        # 鍵のファイルの名前のフォルダを置くと、開くときにアクセス拒否になる
        [System.IO.Directory]::CreateDirectory("$dir\gram.lock") | Out-Null
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        { waitGramLock $dir $null 300 50 } | Should -Throw "gram 索引の鍵のファイル*"
        $watch.ElapsedMilliseconds | Should -BeGreaterOrEqual 300 -Because "1 回目の拒否で投げずに、時間切れまで取り直す"
    }

    It "waitGramIdle は、<label>でも例外にせず戻り、鍵のファイルも作らない" -TestCases @(
        @{ label = "フォルダが無いとき"; denied = $false }
        @{ label = "鍵のファイルを開けないとき"; denied = $true }
    ) {
        $dir = "$TestDrive\idle$([guid]::NewGuid().ToString('N'))"
        if ($denied) {
            [System.IO.Directory]::CreateDirectory("$dir\gram.lock") | Out-Null
        }
        { waitGramIdle $dir 200 } | Should -Not -Throw
        [System.IO.Directory]::Exists($dir) | Should -Be $denied
    }

    It "回の終わりの段は、待っても鍵を取れなければ、書かずに理由を Failed に入れて戻る" {
        $ws = newBuildWorkspace "round_timeout"
        $held = enterGramLock $ws.Dir
        try {
            $result = updateGramIndexesUnderLock $ws.Dir $null 20 100
        } finally {
            closeAppLock $held
        }
        $result.Stopped | Should -BeFalse
        @($result.Failed).Count | Should -Be 1
        $result.Failed[0].Reason | Should -BeLike "*鍵を取れませんでした*"
        readGramToc "$($ws.GramDir)\営業" | Should -BeNullOrEmpty
    }
}

Describe "updateGramIndexesUnderLock（インデックス作成の回の終わり）" -Tag Io {
    It "裏の仕事が鍵を持っている間は書かず、中止されたら Stopped で戻る。空けば作る" {
        $ws = newBuildWorkspace "round1"
        $held = enterGramLock $ws.Dir
        try {
            $result = updateGramIndexesUnderLock $ws.Dir { $true } 10
            $result.Stopped | Should -BeTrue
            readGramToc "$($ws.GramDir)\営業" | Should -BeNullOrEmpty
        } finally {
            closeAppLock $held
        }
        $result = updateGramIndexesUnderLock $ws.Dir $null 10
        $result.Files | Should -Be 3
        readGramToc "$($ws.GramDir)\営業" | Should -Not -BeNullOrEmpty
        [System.IO.File]::Exists($ws.GramLockFile) | Should -BeFalse
    }
}

Describe "invokeGramBuild（画面の裏の仕事）" -Tag Io {
    It "本文インデックスだけから索引を作る（元のフォルダが無くてよい）。作る前は全部を照合し、作った後は絞る。当たりは同じ" {
        $ws = newBuildWorkspace "build1"
        $all = (getContentIndexFiles @($ws.IndexDir)).ContentIndexFiles
        # 作る前（作っている間と同じ。目録がまだ無い）は絞らない（全部を照合する）
        getGramContentIndexFiles "見積書" $true @($ws.IndexDir) $ws.IndexDir $ws.GramDir | Should -BeNullOrEmpty
        $before = getHitKeys "見積書" $all

        $result = invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false }))
        $result.Built | Should -BeTrue
        $result.Locked | Should -BeFalse
        $result.Files | Should -Be 3
        @($result.Failed).Count | Should -Be 0
        [System.IO.File]::Exists($ws.GramLockFile) | Should -BeFalse

        $narrowed = getGramContentIndexFiles "見積書" $true @($ws.IndexDir) $ws.IndexDir $ws.GramDir
        $narrowed.Gram.Candidates | Should -Be 1
        $before | Should -Not -Be ""
        getHitKeys "見積書" $narrowed.ContentIndexFiles | Should -Be $before
    }

    It "ほかが鍵を持っていれば何も書かずに Locked で戻る" {
        $ws = newBuildWorkspace "build2"
        $held = enterGramLock $ws.Dir
        try {
            $result = invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false }))
        } finally {
            closeAppLock $held
        }
        $result.Locked | Should -BeTrue
        $result.Built | Should -BeFalse
        readGramToc "$($ws.GramDir)\営業" | Should -BeNullOrEmpty
    }

    It "止める印が立っていれば目録を書かずに止まり、次の回に作れる" {
        $ws = newBuildWorkspace "build3"
        $result = invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $true }))
        $result.Stopped | Should -BeTrue
        readGramToc "$($ws.GramDir)\営業" | Should -BeNullOrEmpty
        (invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false }))).Files | Should -Be 3
        readGramToc "$($ws.GramDir)\営業" | Should -Not -BeNullOrEmpty
    }

    It "強制終了で残った書きかけ（一時ファイル・目録に載っていない区画）は消え、区画は壊れない" {
        # 区画をまとめ直さない（足した区画の数と、数えたファイルの数を確かめる）
        ${gramMergeRatio} = 0
        ${gramMergeFloorBytes} = 0
        $ws = newBuildWorkspace "build4"
        [void](invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false })))
        $dir = "$($ws.GramDir)\営業"
        $toc = readGramToc $dir
        # 区画を書き終えて目録を置き換える前・区画を書いている途中に落ちたときに残るもの
        [System.IO.File]::WriteAllBytes("$dir\c0000000099.seg", [byte[]](1, 2, 3))
        [System.IO.File]::WriteAllBytes("$dir\c0000000100.seg.tmp", [byte[]](1, 2, 3))
        [System.IO.File]::WriteAllBytes("$dir\toc.tsv.tmp", [byte[]](1, 2, 3))
        # 中身が変わったファイルを足して、次の裏の仕事で区画を足させる
        $path = "$($ws.IndexDir)\営業\d\content_index.xlsx.001.tsv"
        [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
        writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "D.xlsx"; Places = @(@{ Place = "S"; Text = "見積書の控え" }) }))

        $result = invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false }))
        $result.Added | Should -Be 1
        [System.IO.File]::Exists("$dir\c0000000099.seg") | Should -BeFalse
        [System.IO.File]::Exists("$dir\c0000000100.seg.tmp") | Should -BeFalse
        [System.IO.File]::Exists("$dir\toc.tsv.tmp") | Should -BeFalse
        $after = readGramToc $dir
        $after.Segments.Count | Should -Be ($toc.Segments.Count + 1)
        foreach ($segment in $after.Segments) {
            $opened = openGramSegment "$dir\$($segment.Name)" $segment.Length
            $opened | Should -Not -BeNullOrEmpty
            closeGramSegments @($opened)
        }
        $narrowed = getGramContentIndexFiles "見積書" $true @($ws.IndexDir) $ws.IndexDir $ws.GramDir
        (@($narrowed.ContentIndexFiles | ForEach-Object { $_.RelPath } | Sort-Object) -join ";") | Should -Be "営業\b\content_index.xlsx.001.tsv;営業\d\content_index.xlsx.001.tsv"
    }

    It "missingOnly は、目録が無い・前の版の形で読めないインデックスだけを作り、目録のあるインデックスは数え直さない" {
        # 区画をまとめ直さない（足した区画の数と、数えたファイルの数を確かめる）
        ${gramMergeRatio} = 0
        ${gramMergeFloorBytes} = 0
        $ws = newBuildWorkspace "missing1"
        [void](invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false })))
        # 「経理」は目録が無い（取り込んだだけ）、「総務」は前の版の形の目録。「営業」は目録があるが、ファイルが増えている
        foreach ($name in @("経理", "総務", "営業")) {
            $path = "$($ws.IndexDir)\$name\x\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "X.xlsx"; Places = @(@{ Place = "S"; Text = "見積書の控え" }) }))
        }
        [System.IO.Directory]::CreateDirectory("$($ws.GramDir)\総務") | Out-Null
        [System.IO.File]::WriteAllText("$($ws.GramDir)\総務\toc.tsv", "tebunko-gram`t1`r`nnext`t2`r`nseg`tg0000000001.seg`t499`r`n")
        $before = (readGramToc "$($ws.GramDir)\営業").Segments.Count

        $result = invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false })) $true
        $result.Files | Should -Be 2
        readGramToc "$($ws.GramDir)\経理" | Should -Not -BeNullOrEmpty
        readGramToc "$($ws.GramDir)\総務" | Should -Not -BeNullOrEmpty
        (readGramToc "$($ws.GramDir)\営業").Segments.Count | Should -Be $before
        # 全部を合わせると、目録のあるインデックスの増えたファイルも載る
        (invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false }))).Files | Should -Be 1
    }

    It "インデックスがまだ無いワークスペースでは何もしない（鍵のファイルも作らない）" {
        $dir = "$TestDrive\empty_ws"
        [System.IO.Directory]::CreateDirectory($dir) | Out-Null
        $result = invokeGramBuild $dir ([hashtable]::Synchronized(@{ Stop = $false }))
        $result.Built | Should -BeFalse
        $result.Locked | Should -BeFalse
        [System.IO.File]::Exists("$dir\gram.lock") | Should -BeFalse
    }
}

Describe "testGramTocMissing（検索で、索引が無いと分かる）" -Tag Io {
    It "<label>" -TestCases @(
        @{ label = "目録が無いインデックスがあれば `$true"; toc = $null; outside = $false; expected = $true }
        @{ label = "目録があれば `$false（開かないので、前の版の形でも。前の版の形は画面を開いたときに見つける）"; toc = "tebunko-gram`t1`r`nnext`t2`r`nseg`tg0000000001.seg`t499`r`n"; outside = $false; expected = $false }
        @{ label = "読める目録なら `$false（区画が 0 個でも）"; toc = "tebunko-gram`t2`r`nnext`t1`r`n"; outside = $false; expected = $false }
        @{ label = "ワークスペースの外のインデックスは数えない"; toc = $null; outside = $true; expected = $false }
    ) {
        $ws = newBuildWorkspace "toc$([guid]::NewGuid().ToString('N'))"
        if ($null -ne $toc) {
            [System.IO.Directory]::CreateDirectory("$($ws.GramDir)\営業") | Out-Null
            [System.IO.File]::WriteAllText("$($ws.GramDir)\営業\toc.tsv", $toc)
        }
        $files = (getContentIndexFiles @($ws.IndexDir)).ContentIndexFiles
        $indexRoot = if ($outside) { "$TestDrive\other\store\content" } else { $ws.IndexDir }
        testGramTocMissing $files $indexRoot $ws.GramDir (New-Object 'System.Collections.Generic.HashSet[string]') | Should -Be $expected
    }

    It "同じ名前でもワークスペースの外のファイルが先に来たときは、ワークスペースの中の分を見る" {
        $ws = newBuildWorkspace "toc_order"
        $files = @(@{ Root = "$TestDrive\other\store\content"; RelPath = "営業\a\content_index.xlsx.001.tsv" }) + @((getContentIndexFiles @($ws.IndexDir)).ContentIndexFiles)
        testGramTocMissing $files $ws.IndexDir $ws.GramDir (New-Object 'System.Collections.Generic.HashSet[string]') | Should -BeTrue
    }

    It "検索の要求は、目録の無いインデックスを照合したら GramStale を立てる（画面が裏で作る）。作った後は立てない。当たりは同じ" {
        $ws = newBuildWorkspace "stale_search"
        $first = newSearchRequest "見積書" $true @($ws.IndexDir) 0 @{} $ws.Dir
        invokeSearchRequest $first
        $first.Error | Should -BeNullOrEmpty
        $first.GramStale | Should -BeTrue
        $first.GramUsed | Should -BeFalse
        [void](invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false })))
        $second = newSearchRequest "見積書" $true @($ws.IndexDir) 0 @{} $ws.Dir
        invokeSearchRequest $second
        $second.GramStale | Should -BeFalse
        $second.GramUsed | Should -BeTrue
        $second.HitTotal | Should -Be $first.HitTotal
        $first.HitTotal | Should -BeGreaterThan 0
    }

    It "あった目録は覚え、次からは見ない（覚えた入れ物ごと）" {
        $ws = newBuildWorkspace "toc_known"
        [void](invokeGramBuild $ws.Dir ([hashtable]::Synchronized(@{ Stop = $false })))
        $files = (getContentIndexFiles @($ws.IndexDir)).ContentIndexFiles
        $known = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        testGramTocMissing $files $ws.IndexDir $ws.GramDir $known | Should -BeFalse
        $known.Count | Should -Be 1
        Remove-Item -LiteralPath "$($ws.GramDir)\営業\toc.tsv"
        testGramTocMissing $files $ws.IndexDir $ws.GramDir $known | Should -BeFalse -Because "覚えた目録は見直さない"
        testGramTocMissing $files $ws.IndexDir $ws.GramDir (New-Object 'System.Collections.Generic.HashSet[string]') | Should -BeTrue
    }

    It "照合するファイルが無ければ `$false" {
        testGramTocMissing @() "$TestDrive\none\store\content" "$TestDrive\none\store\gram" | Should -BeFalse
    }
}
