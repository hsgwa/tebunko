# 合成の .xlsx の試験ブックの山を取ってくる道具（tools\fetch_xlsx_corpus.ps1）のテスト。
#   Unit … 山の置き場（環境変数 TEBUNKO_XLSX_CORPUS があればその下）
#   Io   … pin の読み方（形の違う行・無い項目・40 桁でないコミットで止まる）、取り出しているコミットの読み方。
#          $TestDrive に作った元のリポジトリ（tebunko-perfdata の代わり）から取ってくる: xlsx_answers/ だけを改行を変えずに取り出す・
#          同じコミットなら取りに行かない・別のコミットに合わせ直す・変えたファイルがあれば上書きしない・作業ツリーの外・git でないフォルダ・
#          元に無いコミットは止める
BeforeAll {
    . "$PSScriptRoot\..\..\tools\fetch_xlsx_corpus.ps1"
    . "$PSScriptRoot\..\helpers\git_repo.ps1"

    function script:writePin([string[]]$lines) {
        $path = Join-Path $TestDrive ("pin_" + [guid]::NewGuid().ToString("N").Substring(0, 6) + ".pin")
        [System.IO.File]::WriteAllText($path, (($lines -join "`r`n") + "`r`n"), (New-Object System.Text.UTF8Encoding($false)))
        return $path
    }
}

Describe "fetch_xlsx_corpus.ps1 の山の置き場" -Tag Unit {
    BeforeAll {
        $script:savedCorpusEnv = $env:TEBUNKO_XLSX_CORPUS
    }
    AfterAll {
        $env:TEBUNKO_XLSX_CORPUS = $savedCorpusEnv
    }

    It "環境変数 TEBUNKO_XLSX_CORPUS があればその下の xlsx_answers、無ければ取ってきた work\xlsx_corpus の下の xlsx_answers" {
        $env:TEBUNKO_XLSX_CORPUS = "C:\Users\test\tebunko-perfdata"
        getXlsxCorpusDir | Should -Be "C:\Users\test\tebunko-perfdata\xlsx_answers"
        $env:TEBUNKO_XLSX_CORPUS = ""
        getXlsxCorpusDir | Should -Be (Join-Path (getXlsxCorpusFetchDir) "xlsx_answers")
        getXlsxCorpusFetchDir | Should -Be ([System.IO.Path]::GetFullPath("$PSScriptRoot\..\..\work\xlsx_corpus"))
        getXlsxCorpusPinPath | Should -Be ([System.IO.Path]::GetFullPath("$PSScriptRoot\..\testdata\xlsx_corpus.pin"))
    }
}

Describe "fetch_xlsx_corpus.ps1 の pin と、取り出しているコミット" -Tag Io {
    It "pin から repository と commit を読む（# の行と空の行は飛ばす）" {
        $pin = readXlsxCorpusPin (writePin @("# 説明", "", "repository https://example.com/perfdata.git", "commit $('a' * 40)"))
        $pin.Repository | Should -Be "https://example.com/perfdata.git"
        $pin.Commit | Should -Be ('a' * 40)
    }

    It "リポジトリの pin（tests\testdata\xlsx_corpus.pin）は読める形" {
        $pin = readXlsxCorpusPin (getXlsxCorpusPinPath)
        $pin.Repository | Should -Be "https://github.com/hsgwa/tebunko-perfdata.git"
        $pin.Commit | Should -Match '^[0-9a-f]{40}$'
    }

    It "pin が <label> なら止める" -TestCases @(
        @{ label = "「名前 値」の形でない行がある"; lines = @("repository https://example.com/p.git", "commit $('a' * 40) 余り"); message = "*「名前 値」*" }
        @{ label = "repository が無い"; lines = @("commit $('a' * 40)"); message = "*repository*" }
        @{ label = "commit が無い"; lines = @("repository https://example.com/p.git"); message = "*40 桁*" }
        @{ label = "commit が 40 桁でない"; lines = @("repository https://example.com/p.git", "commit abc123"); message = "*40 桁*" }
        @{ label = "commit が大文字"; lines = @("repository https://example.com/p.git", "commit $('A' * 40)"); message = "*40 桁*" }
    ) {
        param ($lines, $message)
        { readXlsxCorpusPin (writePin $lines) } | Should -Throw $message
    }

    It "取り出しているコミットは、.git\HEAD が 40 桁のコミットのときだけ返す（<label>）" -TestCases @(
        @{ label = "コミット"; head = "$('b' * 40)`n"; expected = ('b' * 40) }
        @{ label = "ブランチ"; head = "ref: refs/heads/main`n"; expected = "" }
        @{ label = "無い"; head = $null; expected = "" }
    ) {
        param ($head, $expected)
        $dir = Join-Path $TestDrive ("head_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        [void][System.IO.Directory]::CreateDirectory((Join-Path $dir ".git"))
        if ($null -ne $head) { [System.IO.File]::WriteAllText((Join-Path $dir ".git\HEAD"), $head) }
        getXlsxCorpusHead $dir | Should -Be $expected
    }
}

Describe "fetch_xlsx_corpus.ps1 で山を取ってくる" -Tag Io {
    BeforeAll {
        $script:savedGitEnv = clearGitEnv
        # 元のリポジトリ（tebunko-perfdata の代わり）。xlsx_answers/ のほかに README.md と tools/ を置く。
        # 改行を変えずに記録する（答えは CRLF、LF だけのファイルも置き、取ってくる側が改行を変えないことを確かめる）
        $script:source = Join-Path $TestDrive "source"
        initTestRepo $source $TestDrive
        git -C $source config core.autocrlf false
        function script:commitSource([hashtable]$files, [string[]]$remove = @()) {
            foreach ($name in $files.Keys) {
                $path = Join-Path $source $name
                [void][System.IO.Directory]::CreateDirectory((Split-Path $path -Parent))
                [System.IO.File]::WriteAllBytes($path, [byte[]]$files[$name])
            }
            foreach ($name in $remove) { git -C $source rm -q -- $name | Out-Null }
            git -C $source add -A | Out-Null
            git -C $source -c user.name=test -c user.email=test@example.com commit -q -m "corpus" | Out-Null
            return ((git -C $source rev-parse HEAD) -join "").Trim()
        }
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        $script:crlfBytes = [byte[]](@(0xEF, 0xBB, 0xBF) + $utf8.GetBytes("見出し`t値`r`n1`t2`r`n"))
        $script:lfBytes = [byte[]]$utf8.GetBytes("a`nb`n")
        $script:first = commitSource @{
            "xlsx_answers/corpus/a.xlsx" = [byte[]](80, 75, 5, 6)
            "xlsx_answers/local/b/S.tsv" = $crlfBytes
            "xlsx_answers/local/a/S.tsv" = $lfBytes
            "README.md" = $utf8.GetBytes("readme`n")
            "tools/new_books.ps1" = $utf8.GetBytes("# tool`n")
        }
        $script:second = commitSource @{ "xlsx_answers/corpus/b.xlsx" = [byte[]](80, 75, 5, 6, 1) } @("xlsx_answers/local/a/S.tsv")
        # 作業ツリーの代わり（取ってくる先はこの中だけ）
        $script:root = Join-Path $TestDrive "tool"
        [void][System.IO.Directory]::CreateDirectory($root)
    }
    AfterAll {
        restoreGitEnv $savedGitEnv
    }

    It "pin のコミットの xlsx_answers/ だけを、改行を変えずに取り出す" {
        $dest = Join-Path $root "work\first"
        syncXlsxCorpus $dest $source $first $root 1 | Should -BeTrue
        getXlsxCorpusHead $dest | Should -Be $first
        @(Get-ChildItem -LiteralPath $dest | ForEach-Object { $_.Name }) | Should -Be @("xlsx_answers")
        [Convert]::ToBase64String([System.IO.File]::ReadAllBytes((Join-Path $dest "xlsx_answers\local\b\S.tsv"))) | Should -Be ([Convert]::ToBase64String($crlfBytes))
        [Convert]::ToBase64String([System.IO.File]::ReadAllBytes((Join-Path $dest "xlsx_answers\local\a\S.tsv"))) | Should -Be ([Convert]::ToBase64String($lfBytes))
        ((git -C $dest config --get core.autocrlf) -join "") | Should -Be "false"
    }

    It "同じコミットなら取りに行かず、別のコミットなら合わせ直す（消えたファイルは消え、足したファイルが増える）" {
        $dest = Join-Path $root "work\resync"
        syncXlsxCorpus $dest $source $first $root 1 | Should -BeTrue
        # 元が無くなっても、同じコミットなら取りに行かないので通る
        syncXlsxCorpus $dest (Join-Path $TestDrive "none") $first $root 1 | Should -BeFalse
        syncXlsxCorpus $dest $source $second $root 1 | Should -BeTrue
        getXlsxCorpusHead $dest | Should -Be $second
        Test-Path -LiteralPath (Join-Path $dest "xlsx_answers\corpus\b.xlsx") | Should -BeTrue
        Test-Path -LiteralPath (Join-Path $dest "xlsx_answers\local\a\S.tsv") | Should -BeFalse
    }

    It "取ってきたファイルを変えてあれば、上書きせずに止める" {
        $dest = Join-Path $root "work\changed"
        [void](syncXlsxCorpus $dest $source $first $root 1)
        [System.IO.File]::WriteAllText((Join-Path $dest "xlsx_answers\local\b\S.tsv"), "changed")
        { syncXlsxCorpus $dest $source $second $root 1 } | Should -Throw "*変わっているので、上書きしません*"
        getXlsxCorpusHead $dest | Should -Be $first
    }

    It "取ってくる先が <label> なら、git を動かさずに止める" -TestCases @(
        @{ label = "作業ツリーの外"; name = "outside"; inside = $false; makeDir = $false; message = "*作業ツリーの外*" }
        @{ label = "git の作業ツリーでないフォルダ"; name = "plain"; inside = $true; makeDir = $true; message = "*git の作業ツリーではありません*" }
    ) {
        param ($name, $inside, $makeDir, $message)
        $dest = $(if ($inside) { Join-Path $root "work\$name" } else { Join-Path $TestDrive $name })
        if ($makeDir) { [void][System.IO.Directory]::CreateDirectory($dest) }
        { syncXlsxCorpus $dest $source $first $root 1 } | Should -Throw $message
        Test-Path -LiteralPath (Join-Path $dest ".git") | Should -BeFalse
    }

    It "元に無いコミットなら止める" {
        $dest = Join-Path $root "work\missing"
        { syncXlsxCorpus $dest $source ('c' * 40) $root 1 } | Should -Throw "*取ってこられませんでした*"
    }
}
