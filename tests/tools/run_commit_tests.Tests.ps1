# コミット前に流すテストを選ぶスクリプト（tools\run_commit_tests.ps1）のテスト。
# 対応するテストがあるかは、リポジトリにある本物のファイルで調べる
BeforeAll {
    $select = "$PSScriptRoot\..\..\tools\run_commit_tests.ps1"

    function selectTests([string[]]$files) {
        return @(& $select -List -Files $files)
    }
}

Describe "run_commit_tests.ps1 の選び方" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "scripts の .ps1 は対応するテストと構成のテスト"; files = @("scripts/tebunko/search/search_query.ps1"); expected = @("tests/tebunko/search/search_query.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "インデクサの起動口は indexer フォルダのテスト"; files = @("scripts/tebunko/indexer.ps1"); expected = @("tests/tebunko/indexer/indexer.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "\ 区切りのパスも同じに扱う"; files = @("scripts\shared\core\fs.ps1"); expected = @("tests/shared/core/fs.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "カンマ区切りの 1 つの文字列も分ける（powershell.exe -File の渡し方）"; files = @("tests/shared/core/text.Tests.ps1,README.md"); expected = @("tests/shared/core/text.Tests.ps1", "tests/meta/links.Tests.ps1") }
        @{ name = "XAML は構成・表の外枠・設定ファイルの欄のテスト"; files = @("scripts/tebunko/xaml/search/search.xaml"); expected = @("tests/meta/structure.Tests.ps1", "tests/meta/table_border.Tests.ps1", "tests/meta/settings_file_text.Tests.ps1", "tests/meta/gui_structure.Tests.ps1") }
        @{ name = "画面層の .ps1 は、画面層の作りの決まりの検査も"; files = @("scripts/tebunko/ui/result_list.ps1"); expected = @("tests/tebunko/ui/search/native_result_groups.Tests.ps1", "tests/tebunko/ui/result_list.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1", "tests/meta/gui_structure.Tests.ps1") }
        @{ name = "画面層の作りを数える道具は、道具のテストと決まりの検査"; files = @("tools/gui_structure.ps1"); expected = @("tests/tools/gui_structure.Tests.ps1", "tests/meta/gui_structure.Tests.ps1") }
        @{ name = "C# の部品のソースは、版の印と読み込みのテストと safety"; files = @("scripts/native/Matcher.cs"); expected = @("tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "C# の本文の組み立ては、2 つの道の表も"; files = @("scripts/native/ContentIndexBuilder.cs"); expected = @("tests/tebunko/index/content_index_native.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "PowerShell の本文の組み立ては、対応するテストと 2 つの道の表"; files = @("scripts/tebunko/index/content_index_store.ps1"); expected = @("tests/tebunko/index/content_index_native.Tests.ps1", "tests/tebunko/index/content_index_store.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "C# の Word・PowerPoint の読み手は、2 つの読み手の表も"; files = @("scripts/native/OfficeReader.cs"); expected = @("tests/tebunko/core/native_office.Tests.ps1", "tests/tebunko/core/native_xlsx_objects.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "C# の Excel の図形などの読み手は、2 つの読み手の表も"; files = @("scripts/native/XlsxObjects.cs"); expected = @("tests/tebunko/core/native_xlsx_objects.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "C# の .xlsx の書式の再現は、試験ブックと Excel の答えの表も"; files = @("scripts/native/XlsxFormat.cs"); expected = @("tests/tebunko/core/native_xlsx_format.Tests.ps1", "tests/tebunko/core/native_xlsx.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "C# の .xlsx のブックの読み手は、ブックの読み手の表も"; files = @("scripts/native/XlsxReader.cs"); expected = @("tests/tebunko/core/native_xlsx.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "C# の結果の表の見出し分けは、2 つの道の表も"; files = @("scripts/native/ResultGroups.cs"); expected = @("tests/tebunko/ui/search/native_result_groups.Tests.ps1", "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1") }
        @{ name = "PowerShell の Word・PowerPoint の読み手は、対応するテストと 2 つの読み手の表"; files = @("scripts/shared/office/office_reader.ps1"); expected = @("tests/tebunko/core/native_office.Tests.ps1", "tests/tebunko/core/native_xlsx_objects.Tests.ps1", "tests/shared/office/office_reader.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "DLL のビルドの台本は、読み込みのテスト・safety と構成の検査"; files = @("scripts/native/build.ps1"); expected = @("tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1") }
        @{ name = "テストを変えたらそのテスト"; files = @("tests/shared/core/text.Tests.ps1"); expected = @("tests/shared/core/text.Tests.ps1") }
        @{ name = "Markdown と docs の中は links"; files = @("README.md", "docs/images/none.png"); expected = @("tests/meta/links.Tests.ps1") }
        @{ name = "エラー・警告の文言の一覧（errors*.md・log-warnings*.md・gui の messages*.md）は、文言の検査と links"; files = @("docs/design/indexing/errors-ingest.md", "docs/design/indexing/log-warnings-index.md", "docs/design/gui/messages-index-ops.md"); expected = @("tests/meta/error_messages.Tests.ps1", "tests/meta/links.Tests.ps1") }
        @{ name = "道具はそのテスト。リンクの検査は links も"; files = @("tools/check_signoff.ps1", "tools/check_markdown_links.ps1"); expected = @("tests/tools/check_signoff.Tests.ps1", "tests/tools/check_markdown_links.Tests.ps1", "tests/meta/links.Tests.ps1") }
        @{ name = "CP932 の判定は、それを使う check_commit・encoding・new_single_script のテスト"; files = @("tools/cp932.ps1"); expected = @("tests/tools/check_commit.Tests.ps1", "tests/meta/encoding.Tests.ps1", "tests/tools/new_single_script.Tests.ps1") }
        @{ name = "単一 .ps1 の包みの守り・ライセンスの頭は、そのテストと new_single_script のテスト"; files = @("tools/single_script_guard.ps1", "tools/single_script_license.ps1"); expected = @("tests/tools/single_script_guard.Tests.ps1", "tests/tools/new_single_script.Tests.ps1", "tests/tools/single_script_license.Tests.ps1") }
        @{ name = "既定のワークスペースを守る共通の関数は run_isolated のテスト"; files = @("tools/isolation/isolation_common.ps1"); expected = @("tests/tools/run_isolated.Tests.ps1") }
        @{ name = "個人情報の除去はそのテスト"; files = @("tests/testdata/scrub_personal.ps1"); expected = @("tests/testdata/scrub_personal.Tests.ps1") }
        @{ name = "合成の .xlsx の試験ブックの山のコミットの固定は、山を読むテスト"; files = @("tests/testdata/xlsx_corpus.pin"); expected = @("tests/tebunko/core/native_xlsx.Tests.ps1", "tests/tebunko/indexer/xlsx_answers.Tests.ps1", "tests/tebunko/indexer/extract_office.Tests.ps1", "tests/tools/compare_xlsx_paths.Tests.ps1", "tests/testdata/make_xlsx_corpus.Tests.ps1") }
        @{ name = "山を取ってくる道具はそのテスト"; files = @("tools/fetch_xlsx_corpus.ps1"); expected = @("tests/tools/fetch_xlsx_corpus.Tests.ps1") }
        @{ name = "同じテストは 1 回だけ"; files = @("scripts/shared/core/fs.ps1", "tests/shared/core/fs.Tests.ps1", "scripts/shared/core/text.ps1"); expected = @("tests/shared/core/fs.Tests.ps1", "tests/meta/structure.Tests.ps1", "tests/meta/layers.Tests.ps1", "tests/meta/error_messages.Tests.ps1", "tests/meta/function_size.Tests.ps1", "tests/shared/core/text.Tests.ps1") }
    ) {
        param($name, $files, $expected)
        (selectTests $files) -join "|" | Should -Be ($expected -join "|")
    }

    It "<name>" -TestCases @(
        @{ name = "対応するテストが無い scripts の .ps1 は全部"; files = @("scripts/tebunko/lib.ps1") }
        @{ name = "消した scripts の .ps1 は全部"; files = @("scripts/tebunko/search/none.ps1") }
        @{ name = "テストの実行口は全部"; files = @("tests/run.ps1") }
        @{ name = "テストの共通の準備は全部"; files = @("tests/helpers/load.ps1") }
        @{ name = "ほかの変更があっても全部"; files = @("README.md", "tests/testdata/README.txt") }
    ) {
        param($name, $files)
        (selectTests $files) -join "|" | Should -Be "all"
    }

    It "<name>" -TestCases @(
        @{ name = "CI の設定・画像はテストを流さない"; files = @(".github/workflows/test.yml", "tebunko.bat", "tools/hooks/pre-commit") }
        @{ name = "テストの無い道具は流さない"; files = @("tools/new_icon.ps1") }
        @{ name = "消したテストは流さない"; files = @("tests/shared/core/none.Tests.ps1") }
        @{ name = "変更が無ければ流さない"; files = @() }
        @{ name = "画面のテスト（tests/gui/）は選ばない。CI（gui.yml）と手元の -Tag Gui で流す"; files = @("tests/gui/smoke.Tests.ps1", "tests/gui/gui_helpers.ps1") }
    ) {
        param($name, $files)
        @(selectTests $files).Count | Should -Be 0
    }
}

# CI の PR（-Base）の広い選び方（-Wide で同じに選ぶ）。対応表に無いつながりで、PR が通って nightly で初めて落ちたことを防ぐ
Describe "run_commit_tests.ps1 の CI の PR の広い選び方（-Wide）" -Tag Io {
    BeforeAll {
        function selectWide([string[]]$files, [switch]$native) {
            if ($native) { return @(& $select -List -Wide -Native -Files $files) }
            return @(& $select -List -Wide -Files $files)
        }
    }

    It "<name>" -TestCases @(
        @{ name = "CI の設定は、それを読むテスト（perf.yml の concurrency の組）"; files = @(".github/workflows/perf.yml"); expected = "tests/tools/perf_scattered.Tests.ps1" }
        @{ name = "tools の下のフォルダの道具は、それを呼ぶテスト"; files = @("tools/perf/new_xlsx_big_data.ps1"); expected = "tests/tools/xlsx_perf_data.Tests.ps1" }
        @{ name = "scripts の .ps1 は、リポジトリ全体を調べる決まりの検査（return_comma）も"; files = @("scripts/tebunko/indexer/indexer_run.ps1"); expected = "tests/meta/return_comma.Tests.ps1" }
        @{ name = "対応表で選ぶテストも残す"; files = @("scripts/tebunko/indexer/indexer_run.ps1"); expected = "tests/tebunko/indexer/indexer_run.Tests.ps1" }
        @{ name = "CI の設定を変えても、tests/meta の全部"; files = @(".github/workflows/perf.yml"); expected = "tests/meta/safety.Tests.ps1" }
    ) {
        param($name, $files, $expected)
        selectWide $files | Should -Contain $expected
    }

    It "文書だけの変更では、tests/meta の全部は足さない" {
        $selected = selectWide @("docs/design/testing/ci.md")
        $selected | Should -Contain "tests/meta/links.Tests.ps1"
        $selected | Should -Not -Contain "tests/meta/safety.Tests.ps1"
    }

    It "区切りの無い名前は、ほかの名前の一部には当てない（README.md は tests/testdata/README.md を書いたテストを選ばない）" {
        # links は対応表で選ぶ（.md を変えたとき）ので除く
        $selected = @(selectWide @("README.md") | Where-Object { $_ -ne "tests/meta/links.Tests.ps1" })
        $selected.Count | Should -BeGreaterThan 0
        foreach ($test in $selected) {
            $text = [System.IO.File]::ReadAllText((Join-Path "$PSScriptRoot\..\.." $test))
            $text | Should -Match '(?i)(?<![\w.\\/-])README\.md' -Because $test
        }
    }

    It "全部を流すと決めた変更は、広げても all" {
        selectWide @("tests/run.ps1") | Should -Be "all"
    }

    It "画面のテスト（tests/gui/）は、書いてあっても選ばない" {
        selectWide @("scripts/tebunko/ui/result_list.ps1") | Where-Object { $_ -match '^tests/gui/' } | Should -BeNullOrEmpty
    }
}

Describe "run_commit_tests.ps1 の DLL ありの回の選び方（-Native）" -Tag Io {
    It "いつも流す C# の道具のテストに、選んだテストのうち DLL を置いたときだけ流すものを足す（試験ブックを変えたら compare_xlsx_paths）" {
        $selected = @(& $select -List -Wide -Native -Files "tests/tools/compare_xlsx_paths.Tests.ps1", "tests/shared/core/text.Tests.ps1")
        $selected | Should -Contain "tests/tebunko/core/native.Tests.ps1"
        $selected | Should -Contain "tests/tebunko/search"
        $selected | Should -Contain "tests/tools/compare_xlsx_paths.Tests.ps1"
        $selected | Should -Not -Contain "tests/shared/core/text.Tests.ps1"
    }

    It "全部を流すと決めた変更は、全テストのうち DLL の有無で道が変わるものを選ぶ（all にしない）" {
        $selected = @(& $select -List -Wide -Native -Files "tests/testdata/xlsx_answers/books/builtin_override.xlsx")
        $selected | Should -Not -Contain "all"
        $selected | Should -Contain "tests/tools/compare_xlsx_paths.Tests.ps1"
        $selected | Should -Contain "tests/tebunko/indexer/indexer.Tests.ps1"
        @($selected | Where-Object { $_ -match '^tests/tebunko/search/' }).Count | Should -Be 0 -Because "tests/tebunko/search はフォルダごと流す"
    }

    It "変更が無くても、いつも流す C# の道具のテストは流す" {
        @(& $select -List -Native -Files @()) | Should -Contain "tests/meta/safety.Tests.ps1"
    }
}

# CI の PR（test.yml）は、ステージした変更の代わりに -Base から HEAD までの変更で選ぶ
Describe "run_commit_tests.ps1 -Base" -Tag Io {
    It "HEAD から HEAD までは変更が無いので、テストを選ばない" {
        @(& $select -List -Base HEAD).Count | Should -Be 0
    }

    It "無い参照を渡したら、選ばずに止まる" {
        { & $select -List -Base "refs/heads/no-such-branch-for-test" 2>$null } | Should -Throw
    }
}

Describe "run_commit_tests.ps1 の静的解析の対象" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "scripts・tools・tests の .ps1 だけが対象（/ 区切りにそろえる）"; files = @("tools\check_analyzer.ps1", "tests/tools/check_analyzer.Tests.ps1", "README.md", "tools/hooks/pre-commit"); expected = "tools/check_analyzer.ps1|tests/tools/check_analyzer.Tests.ps1" }
        @{ name = ".md と docs だけなら対象なし"; files = @("README.md", "docs/design/testing/ci.md"); expected = "" }
        @{ name = "消した・名前を変えて元が無い .ps1 は飛ばす"; files = @("tools/none.ps1"); expected = "" }
        @{ name = "変更が無ければ対象なし"; files = @(); expected = "" }
    ) {
        param($name, $files, $expected)
        $out = if ($files.Count -gt 0) { @(& $select -ListAnalyzer -Files $files) } else { @(& $select -ListAnalyzer -Files @()) }
        ($out -join "|") | Should -Be $expected
    }
}

# 静的解析の呼び出し。check_analyzer.ps1 の代わりに、受け取った -Path を出して終了コードを環境変数で返す偽物を使う
Describe "run_commit_tests.ps1 の静的解析の呼び出し" -Tag Io {
    BeforeAll {
        $script:work = Join-Path ([System.IO.Path]::GetTempPath()) ("commit_analyzer_" + [guid]::NewGuid().ToString("N"))
        New-Item -ItemType Directory -Path $script:work | Out-Null
        $script:fake = Join-Path $script:work "fake_analyzer.ps1"
        Set-Content -LiteralPath $script:fake -Value 'param([string[]]$Path)
"CALLED:" + ($Path -join ",") + " V:" + $env:PSSA_VERSION
exit [int]$env:FAKE_ANALYZER_EXIT'
        $script:runner = (Resolve-Path $select).Path

        # PSScriptAnalyzer の入っていない手元でも流せるよう、既定ではどの機械にも入っている Pester を「静的解析のモジュール」にする
        $script:pesterVersion = @(Get-Module -ListAvailable -Name Pester | Select-Object -First 1)[0].Version.ToString()

        function runHook([string[]]$files, [string[]]$extra, [int]$fakeExit = 0, [int]$testExit = 0) {
            $env:FAKE_ANALYZER_EXIT = "$fakeExit"
            $given = @($extra)
            if ($given -notcontains "-AnalyzerModule") { $given += @("-AnalyzerModule", "Pester") }
            if ($given -notcontains "-AnalyzerVersion") { $given += @("-AnalyzerVersion", $script:pesterVersion) }
            try {
                $out = & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $script:runner -TestExit $testExit -Files ($files -join ",") -AnalyzerScript $script:fake @given 2>&1
                return @{ Code = $LASTEXITCODE; Text = ($out | Out-String) }
            } finally {
                Remove-Item Env:\FAKE_ANALYZER_EXIT -ErrorAction SilentlyContinue
            }
        }
    }
    AfterAll { Remove-Item -LiteralPath $script:work -Recurse -Force -ErrorAction SilentlyContinue }

    It "ステージに .ps1 があれば、そのファイルを -Path に付けて呼ぶ" {
        $r = runHook @("tools/check_analyzer.ps1", "README.md")
        $r.Code | Should -Be 0
        $r.Text | Should -Match "CALLED:tools/check_analyzer\.ps1"
    }

    It "<name>" -TestCases @(
        @{ name = "呼んだ静的解析が失敗したら、同じ終了コードで失敗する"; testExit = 0; fakeExit = 1; code = 1 }
        @{ name = "テストが落ちても静的解析は流し、テストの終了コードを返す"; testExit = 2; fakeExit = 0; code = 2 }
        @{ name = "テストも静的解析も落ちたら、テストの終了コードを返す"; testExit = 2; fakeExit = 1; code = 2 }
        @{ name = "どちらも通れば 0"; testExit = 0; fakeExit = 0; code = 0 }
    ) {
        param($name, $testExit, $fakeExit, $code)
        $r = runHook @("tools/check_analyzer.ps1") @() $fakeExit $testExit
        $r.Code | Should -Be $code
        $r.Text | Should -Match "CALLED"
    }

    It "既定の版は CI が固定した版（test.yml の PSSA_VERSION）" {
        $pinned = @(& powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $script:runner -ListAnalyzerVersion -Files "README.md")[0]
        $pinned | Should -Match '^\d+(\.\d+)+$'
        @(Select-String -LiteralPath "$PSScriptRoot\..\..\.github\workflows\test.yml" -Pattern "PSSA_VERSION:\s*$([regex]::Escape($pinned))\s*$").Count | Should -Be 1
    }

    It "入っている版を PSSA_VERSION に入れて子に渡す" {
        $r = runHook @("tools/check_analyzer.ps1")
        $r.Code | Should -Be 0
        $r.Text | Should -Match "CALLED:tools/check_analyzer\.ps1 V:$([regex]::Escape($script:pesterVersion))"
    }

    It "固定した版が手元に入っていないときは、呼ばずに注意を出して 0" {
        $r = runHook @("tools/check_analyzer.ps1") @("-AnalyzerVersion", "0.0.1") 1
        $r.Code | Should -Be 0
        $r.Text | Should -Not -Match "CALLED"
        $r.Text | Should -Match "飛ばします"
    }

    It ".md だけなら呼ばない" {
        $r = runHook @("README.md", "docs/design/testing/ci.md") @() 1
        $r.Code | Should -Be 0
        $r.Text | Should -Not -Match "CALLED"
    }

    It "<name>" -TestCases @(
        @{ name = "PSScriptAnalyzer が無いときは、呼ばずに注意を出して 0"; extra = @("-AnalyzerModule", "NoSuchModule_for_test") }
        @{ name = "Windows PowerShell 以外で動いたときは、呼ばずに注意を出して 0"; extra = @("-Edition", "Core") }
    ) {
        param($name, $extra)
        $r = runHook @("tools/check_analyzer.ps1") $extra 1
        $r.Code | Should -Be 0
        $r.Text | Should -Not -Match "CALLED"
        $r.Text | Should -Match "飛ばします"
    }
}
