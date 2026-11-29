# gram 索引で絞った、照合する本文インデックスのファイルの集め方（tebunko\search\gram_search.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "getGramContentIndexFiles" -Tag Io {
    It "gram 索引の置き場が無いときは絞らず、null を返す（呼び出し側が全部を集める）" {
        $root = Join-Path $TestDrive "gram_none_idx"
        [void][System.IO.Directory]::CreateDirectory($root)
        getGramContentIndexFiles "見積書" $true @($root) -indexRoot $root -gramRoot (Join-Path $TestDrive "gram_none_gram") | Should -BeNullOrEmpty
    }
}

Describe "区画の場所の一覧を使った照合" -Tag Io {
    BeforeAll {
        function script:putGramBook {
            param ([string]$root, [string]$folder, [string]$bookName, [string]$text)
            $path = "$root\営業\$folder\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $bookName; Places = @(@{ Place = "S"; Text = $text }, @{ Place = "S[図形]"; Text = "A1`t$text 図形" }) }))
        }

        function script:newPlaceTree {
            param ([string]$base)
            putGramBook "$base\index" "a" "A.xlsx" "モニター 27インチ"
            putGramBook "$base\index" "b" "B.xlsx" "千代田区 見積書"
            putGramBook "$base\index" "c" "C.xlsx" "Hello モニター"
            [void](updateGramIndexOf "$base\index" "$base\gram" "営業")
            return @{ Index = "$base\index"; Gram = "$base\gram" }
        }

        function script:hitText {
            param ($result)
            return (@($result.Hits | ForEach-Object { "$($_.RelPath):$($_.Location):$($_.LineNumber)" }) -join "|")
        }
    }

    It "区画に載っているファイルは、場所の一覧を区画から使い、readContentIndexPlaces を呼ばない" {
        $tree = newPlaceTree "$TestDrive\np1"
        $narrow = getGramContentIndexFiles "モニター" $true @($tree.Index) $tree.Index $tree.Gram
        @($narrow.ContentIndexFiles).Count | Should -Be 2
        foreach ($file in $narrow.ContentIndexFiles) { $file.GramPlaces | Should -Not -BeNullOrEmpty }
        $full = searchContentIndex "モニター" (getContentIndexFiles @($tree.Index)).ContentIndexFiles $true 0
        Mock readContentIndexPlaces { throw "区画の場所の一覧を使うはず" }
        $cache = newTsvTextCache
        $got = searchContentIndex "モニター" @($narrow.ContentIndexFiles) $true 0 -cache $cache
        hitText $got | Should -Be (hitText $full)
        $got.HitTotal | Should -Be 4
        Should -Invoke readContentIndexPlaces -Times 0 -Exactly
    }

    It "区画より新しいファイルは、そのファイルだけ全文で照合する（結果は全文と同じ）" {
        $tree = newPlaceTree "$TestDrive\np2"
        # 索引を作ったあとで書き換える（モニターが入る）。更新日時・大きさが変わるので区画の一覧は使わない
        putGramBook $tree.Index "b" "B.xlsx" "書き換えた後に27インチが入った 見積書"
        $narrow = getGramContentIndexFiles "27インチ" $true @($tree.Index) $tree.Index $tree.Gram
        $byFolder = @{}
        foreach ($file in $narrow.ContentIndexFiles) { $byFolder[$file.RelPath] = $file }
        $byFolder["営業\b\content_index.xlsx.001.tsv"] | Should -Not -BeNullOrEmpty
        $byFolder["営業\b\content_index.xlsx.001.tsv"].GramPlaces | Should -BeNullOrEmpty
        $byFolder["営業\a\content_index.xlsx.001.tsv"].GramPlaces | Should -Not -BeNullOrEmpty
        $full = searchContentIndex "27インチ" (getContentIndexFiles @($tree.Index)).ContentIndexFiles $true 0
        hitText (searchContentIndex "27インチ" @($narrow.ContentIndexFiles) $true 0) | Should -Be (hitText $full)
    }

    It "前の版（版 1）の区画のファイルは、場所の一覧を持たず、今までどおり文字列から作る" {
        $tree = newPlaceTree "$TestDrive\np3"
        $dir = "$($tree.Gram)\営業"
        Remove-Item "$dir\*" -Force
        Copy-Item "${testDataDir}\compat\gram\v1\*" $dir
        $narrow = getGramContentIndexFiles "存在しない語" $true @($tree.Index) $tree.Index $tree.Gram
        # 見本の更新日時は本物と合わないので、どのファイルも外せない（絞れない）。絞れたときも場所の一覧は付かない
        if ($null -ne $narrow) { foreach ($file in $narrow.ContentIndexFiles) { $file.GramPlaces | Should -BeNullOrEmpty } }
        $full = searchContentIndex "モニター" (getContentIndexFiles @($tree.Index)).ContentIndexFiles $true 0
        $full.HitTotal | Should -Be 4
    }
}

Describe "名前の並びが「部署1」「部署10」のようなときも、すべてのファイルが区画に載る" -Tag Io {
    It "どのファイルも区画に今の状態で載っていて（場所の一覧を持つ）、語を含まないファイルは外れる" {
        $base = "$TestDrive\order"
        foreach ($n in 0, 1, 2, 9, 10, 11) {
            $path = "$base\index\営業\部署$n\年度0\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            $text = if ($n -eq 10) { "対象の語を含む行" } else { "別の本文 $n" }
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "B$n.xlsx"; Places = @(@{ Place = "S"; Text = $text }) }))
        }
        [void](updateGramIndexOf "$base\index" "$base\gram" "営業")
        $all = getGramContentIndexFiles "別の本文" $true @("$base\index") "$base\index" "$base\gram"
        @($all.ContentIndexFiles).Count | Should -Be 5
        foreach ($file in $all.ContentIndexFiles) { $file.GramPlaces | Should -Not -BeNullOrEmpty }
        $one = getGramContentIndexFiles "対象の語" $true @("$base\index") "$base\index" "$base\gram"
        @($one.ContentIndexFiles).Count | Should -Be 1
    }
}
