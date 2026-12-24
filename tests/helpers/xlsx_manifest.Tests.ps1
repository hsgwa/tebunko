# 試験ブックの期待の表を読む関数（tests\helpers\xlsx_manifest.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\xlsx_manifest.ps1"
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $head = "book`texpect`tflags`tanswers`texcept`tfindmiss`tmaker`tspec`tdims`tnote"

    function writeManifest([string[]]$rows) {
        $dir = Join-Path $TestDrive ("m_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        [void][System.IO.Directory]::CreateDirectory($dir)
        [System.IO.File]::WriteAllText((Join-Path $dir "manifest.tsv"), ((@($head) + $rows) -join "`r`n") + "`r`n", $utf8Bom)
        return $dir
    }
}

Describe "readXlsxManifest" -Tag Unit {
    It "行ごとに、期待・理由・並びの欄を分けて返す（- は空の並び）" {
        $dir = writeManifest @(
            "books/a.xlsx`tread`tforeign,objects`tlocal,display`tS!B1`t-`tlegacy`t-`tnf.x,val.y`t説明",
            "reroute/b.xlsx`treroute: FormatException: *`t-`t-`t-`t*`tlegacy`t-`t-`t-")
        $rows = readXlsxManifest $dir
        $rows.Count | Should -Be 2
        $rows[0].Name | Should -Be "a"
        $rows[0].Expect | Should -Be "read"
        ($rows[0].Flags -join "|") | Should -Be "foreign|objects"
        ($rows[0].Answers -join "|") | Should -Be "local|display"
        ($rows[0].Except -join "|") | Should -Be "S!B1"
        @($rows[0].FindMiss).Count | Should -Be 0
        ($rows[0].Dims -join "|") | Should -Be "nf.x|val.y"
        $rows[1].Expect | Should -Be "reroute"
        $rows[1].Reason | Should -Be "FormatException: *"
        ($rows[1].FindMiss -join "|") | Should -Be "*"
    }

    It "corpus/ の行の置き場は合成の山のフォルダ、ほかの行は manifest のフォルダ（合成の山の既定は getXlsxCorpusDir）" {
        $dir = writeManifest @(
            "books/a.xlsx`tread`t-`tlocal`t-`t-`tlegacy`t-`t-`t-",
            "corpus/c.xlsx`tread`t-`tlocal`t-`t-`tzip`tx`tval.y`t-")
        $corpusDir = Join-Path $TestDrive "perfdata\xlsx_answers"
        $rows = readXlsxManifest $dir $corpusDir
        @($rows | ForEach-Object { "$($_.Name):$($_.Corpus):$($_.Root)" }) | Should -Be @("a:False:$dir", "c:True:$corpusDir")
        (readXlsxManifest $dir)[1].Root | Should -Be (getXlsxCorpusDir)
    }

    It "同じ book の行が 2 つあれば、行の番号を添えて例外にする" {
        $dir = writeManifest @("books/a.xlsx`tread`t-`t-`t-`t-`tlegacy`t-`t-`t-", "books/a.xlsx`tread`t-`t-`t-`t-`tlegacy`t-`t-`t-")
        { readXlsxManifest $dir } | Should -Throw "*3 行目*books/a.xlsx*2 行目*"
    }

    It "expect が <value> なら、行の番号と値を添えて例外にする" -TestCases @(
        @{ value = "Read" }
        @{ value = "reroute" }
        @{ value = "reroute: " }
        @{ value = "skip" }
    ) {
        $dir = writeManifest @("books/a.xlsx`t$value`t-`t-`t-`t-`tlegacy`t-`t-`t-")
        { readXlsxManifest $dir } | Should -Throw "*2 行目*expect「$value」*"
    }
}

Describe "合成の試験ブックの山の行と置き場" -Tag Unit {
    BeforeAll {
        $script:rows = @(
            @{ Book = "books/a.xlsx"; Name = "a"; Corpus = $false; Root = "C:\Users\test\tebunko\xlsx_answers" }
            @{ Book = "corpus/c.xlsx"; Name = "c"; Corpus = $true; Root = "C:\Users\test\perfdata\xlsx_answers" }
            @{ Book = "reroute/b.xlsx"; Name = "b"; Corpus = $false; Root = "C:\Users\test\tebunko\xlsx_answers" }
        )
    }

    It "山が<label>なら、<expected> の行を返す" -TestCases @(
        @{ label = "ある"; present = $true; expected = "a|c|b" }
        @{ label = "無い"; present = $false; expected = "a|b" }
    ) {
        param ($present, $expected)
        (@(selectXlsxRows $rows @{ Present = $present }) | ForEach-Object { $_.Name }) -join "|" | Should -Be $expected
    }

    It "置き場ごとに、行を表の順でまとめる（tebunko と合成の山）" {
        $places = @(getXlsxPlaces $rows)
        @($places | ForEach-Object { "$($_.Place)=$((@($_.Rows | ForEach-Object { $_.Name })) -join ',')" }) | Should -Be @("tebunko=a,b", "合成の山=c")
        $places[1].Dir | Should -Be "C:\Users\test\perfdata\xlsx_answers"
    }

    It "山の状態が <label> なら、テストでの扱いは <action>" -TestCases @(
        @{ label = "ある"; state = @{ Present = $true; Required = $true; Stale = "" }; action = "ok" }
        @{ label = "手元で無い"; state = @{ Present = $false; Required = $false; Stale = "" }; action = "skip" }
        @{ label = "CI で無い"; state = @{ Present = $false; Required = $true; Stale = "" }; action = "fail" }
        @{ label = "取ってきたコミットが pin と違う"; state = @{ Present = $true; Required = $false; Stale = ('d' * 40) }; action = "fail" }
    ) {
        param ($state, $action)
        getXlsxCorpusAction $state | Should -Be $action
    }
}

Describe "合成の試験ブックの山の状態" -Tag Io {
    BeforeAll {
        $script:savedCorpusEnv = $env:TEBUNKO_XLSX_CORPUS
        $script:savedActions = $env:GITHUB_ACTIONS
        $script:pinCommit = 'e' * 40
        $script:pinPath = Join-Path $TestDrive "xlsx_corpus.pin"
        [System.IO.File]::WriteAllText($pinPath, "repository https://example.com/perfdata.git`r`ncommit $pinCommit`r`n")
    }
    AfterAll {
        $env:TEBUNKO_XLSX_CORPUS = $savedCorpusEnv
        $env:GITHUB_ACTIONS = $savedActions
    }

    It "置き場（TEBUNKO_XLSX_CORPUS）に山が<label>なら、Present は <present>・知らせは「<message>」（取ってきたコミットとは比べない）" -TestCases @(
        @{ label = "ある"; make = $true; ci = ""; present = $true; message = "" }
        @{ label = "無い（手元）"; make = $false; ci = ""; present = $false; message = "*corpus/ のブックを飛ばします*fetch_xlsx_corpus.ps1*" }
        @{ label = "無い（CI）"; make = $false; ci = "true"; present = $false; message = "*ありません*CI では*fetch_xlsx_corpus.ps1*" }
    ) {
        param ($make, $ci, $present, $message)
        $root = Join-Path $TestDrive ("perfdata_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        if ($make) { [void][System.IO.Directory]::CreateDirectory((Join-Path $root "xlsx_answers\corpus")) }
        $env:TEBUNKO_XLSX_CORPUS = $root
        $env:GITHUB_ACTIONS = $ci
        $state = getXlsxCorpusState
        $state.Dir | Should -Be (Join-Path $root "xlsx_answers")
        $state.Present | Should -Be $present
        $state.Required | Should -Be ($ci -eq "true")
        $state.Stale | Should -Be ""
        $state.Message | Should -BeLike $(if ($message) { $message } else { "" })
    }

    It "取ってきたフォルダのコミットが<label>なら、<expected>" -TestCases @(
        @{ label = "pin と同じ"; head = ('e' * 40); expected = "空文字" }
        @{ label = "pin と違う"; head = ('f' * 40); expected = "そのコミット" }
        @{ label = "分からない（ブランチ）"; head = "ref: refs/heads/main"; expected = "空文字" }
    ) {
        param ($head, $expected)
        $fetchDir = Join-Path $TestDrive ("fetch_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        [void][System.IO.Directory]::CreateDirectory((Join-Path $fetchDir ".git"))
        [System.IO.File]::WriteAllText((Join-Path $fetchDir ".git\HEAD"), "$head`n")
        getXlsxCorpusStale $fetchDir $pinPath | Should -Be $(if ($expected -eq "そのコミット") { $head } else { "" })
    }
}

Describe "testXlsxReason" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "同じ理由は合う"; actual = "unsupported-format: condat"; expected = "unsupported-format: condat"; result = $true }
        @{ label = "大文字と小文字が違えば合わない"; actual = "unsupported-format: CONDAT"; expected = "unsupported-format: condat"; result = $false }
        @{ label = "末尾の * は前方一致"; actual = "FormatException: 入力文字列の形式が正しくありません。"; expected = "FormatException: *"; result = $true }
        @{ label = "前方が違えば合わない"; actual = "XmlException: x"; expected = "FormatException: *"; result = $false }
    ) {
        testXlsxReason $actual $expected | Should -Be $result
    }
}
