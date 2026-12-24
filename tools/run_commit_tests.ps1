# コミット前のフック（tools/hooks/pre-commit）で流すテストを、ステージした変更から選んで流す。
#
#   .\tools\run_commit_tests.ps1                      ステージした変更に応じたテストを流す
#   .\tools\run_commit_tests.ps1 -List -Files a,b     変更したファイルを指定し、選んだテストを出すだけ（テスト用）
#   .\tools\run_commit_tests.ps1 -Base HEAD^1         <Base> から HEAD までの変更に応じたテストを流す（CI の PR。test.yml）
#
# 選び方（パスはリポジトリからの相対パス）:
#   - scripts/<パス>.ps1 は tests/<パス>.Tests.ps1 と、構成を守るテスト（structure・layers）
#     scripts/tebunko/indexer.ps1 は tests/tebunko/indexer/indexer.Tests.ps1
#   - scripts/ の .ps1 は、設計の決まりの検査（tests/meta/error_messages・function_size）も
#   - docs/design/indexing/errors*.md・log-warnings*.md と docs/design/gui/messages*.md は、links のほか error_messages
#   - 画面層（scripts/tebunko/ui/・scripts/shared/ui/ の .ps1 と scripts/tebunko/gui.ps1）と scripts/ の .xaml、数える道具（tools/gui_structure.ps1）は、
#     画面層の作りの決まりの検査（tests/meta/gui_structure）も
#   - scripts/ の .xaml は structure（XML として読めるか・画面の部品の名前）と table_border（表に外枠を付けない）
#   - scripts/native/ の .cs（C# の部品）と build.ps1 は、ビルド・版の印・読み込みのテスト（tests/tebunko/core/native）と safety
#     （C# のソースの禁止の語・コンパイラを呼ぶ所）。build.ps1 は、scripts/ の .ps1 と同じ構成と設計の決まりの検査も
#   - 本文の組み立て（scripts/native/ContentIndexBuilder.cs・scripts/tebunko/index/content_index_store.ps1・content_index_format.ps1・index_name.ps1）は、
#     2 つの道が同じ本文インデックスを作る表（tests/tebunko/index/content_index_native）も
#   - Word・PowerPoint の読み手（scripts/native/OfficeReader.cs・scripts/shared/office/office_reader.ps1）は、2 つの読み手が同じ結果を出す表
#     （tests/tebunko/core/native_office）も
#   - Excel の図形・コメント・ヘッダー/フッターの読み手（scripts/native/XlsxObjects.cs・OfficeReader.cs・scripts/shared/office/office_reader.ps1）は、
#     2 つの読み手が同じ結果を出す表（tests/tebunko/core/native_xlsx_objects）も
#   - .xlsx の書式の再現（scripts/native/XlsxFormat.cs）は、試験ブックと Excel の答えの表（tests/tebunko/core/native_xlsx_format）と
#     ブックの読み手の表（tests/tebunko/core/native_xlsx）も。ブックの読み手（scripts/native/XlsxReader.cs）は native_xlsx も
#   - 結果の表の見出し分け（scripts/native/ResultGroups.cs・scripts/tebunko/ui/result_list.ps1・ui/search/の result_types・search_session）は、
#     2 つの道が同じ見出しを作る表（tests/tebunko/ui/search/native_result_groups）も
#   - tests/gui/（本物の画面を開くテスト。タグ Gui）は選ばない。毎日の CI（nightly.yml から呼ぶ gui.yml）と手元の -Tag Gui で流す
#   - tests/ の *.Tests.ps1 はそのテスト自身
#   - tools/<名前>.ps1 は tests/tools/<名前>.Tests.ps1（無ければ流さない）。check_markdown_links.ps1 は links も
#     cp932.ps1（CP932 で表せるかの判定）は、それを使う check_commit・encoding・new_single_script
#     single_script_guard.ps1・single_script_license.ps1 は new_single_script も
#   - tools/isolation/*.ps1（既定のワークスペースを守る共通の関数）は tests/tools/run_isolated.Tests.ps1
#   - tests/testdata/scrub_personal.ps1 は tests/testdata/scrub_personal.Tests.ps1
#   - 合成の .xlsx の試験ブックの山のコミットの固定（tests/testdata/xlsx_corpus.pin）は、山を読むテスト（ブックの読み手の表 native_xlsx・
#     試験ブックと答えの xlsx_answers・取り込みの道の extract_office・影の運転の compare_xlsx_paths・山を作る道具の make_xlsx_corpus）
#   - .md と docs/ の中は links（リンク先のファイル・見出し）
#   - 次のものは、どのテストに効くか分からないため速いテスト（Unit・Meta）を全部流す
#     対応するテストが無い・消した scripts/ の .ps1、tests/ の上のどれにも当たらないもの（run.ps1・helpers・testdata など）
#   - それ以外（.github/・画像・設定など）はテストを流さない
# -Base のとき（CI の PR）は、全部を流すと決めたら、速いテストだけでなく既定のタグ（Unit・Io・Meta）を全部流す。
# -Base のとき（CI の PR）は、上の表より広く選ぶ（コミット前のフックは速さのため上の表だけ）。nightly で初めて落ちることを防ぐため。
#   - 変えたファイルのパスか、リポジトリで 1 つしかない（か消した）ファイル名が書いてあるテスト（.github/ の設定を読むテスト、tools/perf/ の道具を呼ぶテストなど）
#   - 文書（.md・docs/）でないものを変えたら、tests/meta/ の全部（リポジトリ全体を調べる決まりの検査）
# -Native（CI の PR の DLL ありの回）は、C# に切り替えた道具のいつも流すテストと、選んだテスト（全部なら全テスト）のうち
# DLL の有無で道が変わるテスト（DLL を置いたときだけ流すものなど）を流す。
# 選んだテストファイルは既定のタグ（Unit・Io・Meta）で流す。文字コード（BOM・CRLF・scripts/ が CP932 で表せること）は、
# ここで選ぶテスト（tests/meta/encoding）ではなく、変えたファイルを必ず調べる tools/check_commit.ps1 が確かめる。
# あわせて、ステージした scripts・tools・tests の .ps1 だけに PSScriptAnalyzer をかけ（tools/check_analyzer.ps1 -Path）、
# ベースラインより指摘が増えたら失敗にする。PSScriptAnalyzer が無い手元・Windows PowerShell 以外で動いたときは、注意を出して飛ばす。
# 全テストと全体の静的解析は CI（test）が確かめる。
param (
    [string[]]$Files,  # 変更したファイル（既定はステージした変更）
    [string]$Base,     # 指定すると、ステージした変更の代わりに <Base> から HEAD までの変更を使う（CI の PR）
    [switch]$List,     # テストを流さず、選んだテストファイル（全部なら "all"）を出す
    [switch]$ListAnalyzer,  # 静的解析をかけるファイルを出すだけ（テスト用）
    [switch]$ListAnalyzerVersion,  # 静的解析に使う PSScriptAnalyzer の版（CI が固定した版）を出すだけ（テスト用）
    [int]$TestExit = -1,   # 0 以上なら、テストを流さず、そのテストの終了コードとして扱う（テスト用）
    [string]$AnalyzerVersion,  # PSScriptAnalyzer の版（既定は .github/workflows/test.yml の PSSA_VERSION。テストで差し替える）
    [string]$AnalyzerScript = "$PSScriptRoot\check_analyzer.ps1",  # 静的解析のスクリプト（テストで差し替える）
    [string]$AnalyzerModule = "PSScriptAnalyzer",  # 静的解析のモジュール名（テストで差し替える）
    [string]$Edition = $PSVersionTable.PSEdition,  # PowerShell の版（テストで差し替える）
    [switch]$Wide,     # CI の PR と同じ広い選び方にする（-Base のときは指定しなくても広くする。-List で確かめる用）
    [switch]$Native    # DLL ありの回（CI の PR）。選んだテストのうち DLL の有無で道が変わるものと、いつも流す C# の道具のテストを流す。静的解析はかけない
)

$ErrorActionPreference = "Stop"

$rootDir = [System.IO.Path]::GetFullPath("$PSScriptRoot\..")

# 変更したファイルから流すテストを選ぶ。All が $true なら速いテストを全部流す。Paths は tests/ からの相対パス
function selectCommitTests([string[]]$files, [string]$root) {
    $paths = New-Object System.Collections.Generic.List[string]
    $add = {
        param([string]$path)
        if (!$paths.Contains($path)) { $paths.Add($path) }
    }
    foreach ($file in @($files | Where-Object { $_ })) {
        $file = $file.Replace('\', '/')
        $exists = Test-Path -LiteralPath (Join-Path $root $file)
        if ($file -match '(?i)^docs/design/(indexing/(errors[^/]*|log-warnings[^/]*)|gui/messages[^/]*)\.md$') {
            & $add "tests/meta/error_messages.Tests.ps1"
        }
        if ($file -match '(?i)\.md$' -or $file -match '^docs/') {
            & $add "tests/meta/links.Tests.ps1"
            continue
        }
        if ($file -match '(?i)^scripts/.+\.xaml$') {
            & $add "tests/meta/structure.Tests.ps1"
            & $add "tests/meta/table_border.Tests.ps1"
            & $add "tests/meta/settings_file_text.Tests.ps1"
            & $add "tests/meta/gui_structure.Tests.ps1"
            continue
        }
        # 本文の組み立ては C# と PowerShell の 2 つ。どちらを変えても、同じ本文インデックスを作ることの表（content_index_native）を流す
        if ($file -match '(?i)^scripts/(native/ContentIndexBuilder\.cs|tebunko/index/content_index_(store|format)\.ps1|tebunko/index/index_name\.ps1)$') {
            & $add "tests/tebunko/index/content_index_native.Tests.ps1"
        }
        # Word・PowerPoint の読み手は C# と PowerShell の 2 つ。どちらを変えても、同じ結果を出すことの表（native_office）を流す
        if ($file -match '(?i)^scripts/(native/OfficeReader\.cs|shared/office/office_reader\.ps1)$') {
            & $add "tests/tebunko/core/native_office.Tests.ps1"
        }
        # Excel の図形・コメント・ヘッダー/フッターの読み手も C# と PowerShell の 2 つ（C# は OfficeReader.cs の口と XML の読み方を使う）。
        # どちらを変えても、同じ結果を出すことの表（native_xlsx_objects）を流す
        if ($file -match '(?i)^scripts/(native/(OfficeReader|XlsxObjects)\.cs|shared/office/office_reader\.ps1)$') {
            & $add "tests/tebunko/core/native_xlsx_objects.Tests.ps1"
        }
        # .xlsx の書式の再現は C# だけにある。変えたら、試験ブックと Excel の答えの表（native_xlsx_format）と、それを使うブックの読み手の表（native_xlsx）を流す
        if ($file -match '(?i)^scripts/native/XlsxFormat\.cs$') {
            & $add "tests/tebunko/core/native_xlsx_format.Tests.ps1"
            & $add "tests/tebunko/core/native_xlsx.Tests.ps1"
        }
        # .xlsx のブックの読み手も C# だけにある。変えたら、試験ブックと Excel の答え・Excel に回す理由の表（native_xlsx）を流す
        if ($file -match '(?i)^scripts/native/XlsxReader\.cs$') {
            & $add "tests/tebunko/core/native_xlsx.Tests.ps1"
        }
        # 結果の表の見出し分けは C# と PowerShell の 2 つ。どちらを変えても、同じ見出しを作ることの表（native_result_groups）を流す
        if ($file -match '(?i)^scripts/(native/ResultGroups\.cs|tebunko/ui/(result_list|search/(result_types|search_session))\.ps1)$') {
            & $add "tests/tebunko/ui/search/native_result_groups.Tests.ps1"
        }
        if ($file -match '(?i)^scripts/native/[^/]+\.(cs|ps1)$') {
            & $add "tests/tebunko/core/native.Tests.ps1"
            & $add "tests/meta/safety.Tests.ps1"
            if ($file -match '(?i)\.ps1$') {
                & $add "tests/meta/structure.Tests.ps1"
                & $add "tests/meta/layers.Tests.ps1"
                & $add "tests/meta/error_messages.Tests.ps1"
                & $add "tests/meta/function_size.Tests.ps1"
            }
            continue
        }
        if ($file -match '(?i)^scripts/(.+)\.ps1$') {
            $test = if ($file -ieq "scripts/tebunko/indexer.ps1") { "tests/tebunko/indexer/indexer.Tests.ps1" } else { "tests/$($Matches[1]).Tests.ps1" }
            if (!$exists -or !(Test-Path -LiteralPath (Join-Path $root $test))) {
                return @{ All = $true; Paths = @() }
            }
            & $add $test
            & $add "tests/meta/structure.Tests.ps1"
            & $add "tests/meta/layers.Tests.ps1"
            & $add "tests/meta/error_messages.Tests.ps1"
            & $add "tests/meta/function_size.Tests.ps1"
            # 画面層のファイルは、作りの決まり（外側の文・状態の持ち主・画面どうしの呼び出し・$ui の名前）の検査も
            if ($file -match '(?i)^scripts/(tebunko/ui/|shared/ui/|tebunko/gui\.ps1$)') { & $add "tests/meta/gui_structure.Tests.ps1" }
            continue
        }
        if ($file -match '(?i)^tests/gui/') {
            continue
        }
        if ($file -match '(?i)^tests/.+\.Tests\.ps1$') {
            if ($exists) { & $add $file }
            continue
        }
        if ($file -ieq "tests/testdata/scrub_personal.ps1") {
            & $add "tests/testdata/scrub_personal.Tests.ps1"
            continue
        }
        # 合成の .xlsx の試験ブックの山のコミットを変えたら、取ってきた山を読むテストを流す
        if ($file -ieq "tests/testdata/xlsx_corpus.pin") {
            & $add "tests/tebunko/core/native_xlsx.Tests.ps1"
            & $add "tests/tebunko/indexer/xlsx_answers.Tests.ps1"
            & $add "tests/tebunko/indexer/extract_office.Tests.ps1"
            & $add "tests/tools/compare_xlsx_paths.Tests.ps1"
            & $add "tests/testdata/make_xlsx_corpus.Tests.ps1"
            continue
        }
        if ($file -match '^tests/') {
            return @{ All = $true; Paths = @() }
        }
        if ($file -match '(?i)^tools/isolation/[^/]+\.ps1$') {
            & $add "tests/tools/run_isolated.Tests.ps1"
            continue
        }
        if ($file -match '(?i)^tools/([^/]+)\.ps1$') {
            $test = "tests/tools/$($Matches[1]).Tests.ps1"
            if (Test-Path -LiteralPath (Join-Path $root $test)) { & $add $test }
            if ($Matches[1] -ieq "check_markdown_links") { & $add "tests/meta/links.Tests.ps1" }
            if ($Matches[1] -ieq "gui_structure") { & $add "tests/meta/gui_structure.Tests.ps1" }
            if ($Matches[1] -ieq "cp932") {
                & $add "tests/tools/check_commit.Tests.ps1"
                & $add "tests/meta/encoding.Tests.ps1"
                & $add "tests/tools/new_single_script.Tests.ps1"
            }
            # 単一 .ps1 の包みの守り・ライセンスの頭は、組み立てた単一 .ps1 を確かめる new_single_script のテストも
            if ($Matches[1] -in @("single_script_guard", "single_script_license")) { & $add "tests/tools/new_single_script.Tests.ps1" }
            continue
        }
    }
    return @{ All = $false; Paths = $paths.ToArray() }
}

# 選ぶ対象のテストファイル（git が管理する tests/ の *.Tests.ps1。画面のテスト tests/gui/ は除く）。tests/ からの相対パス（/ 区切り）
function getCommitTestFiles([string]$root) {
    $all = @(git -C $root -c core.quotepath=off ls-files -- "tests/*.Tests.ps1")
    if ($LASTEXITCODE -ne 0) { throw "git ls-files が失敗しました" }
    return @($all | Where-Object { $_ -notmatch '(?i)^tests/gui/' })
}

# 変えたファイルのパス（/ と \ の両方）か、リポジトリで 1 つしかない（か消した）ファイル名が書いてあるテストを選ぶ。
# 対応表に無いつながり（perf.yml を読むテスト、tools/perf/ の道具を呼ぶテストなど）を拾うため
function selectReferencingTests([string[]]$changed, [string]$root) {
    $leafCount = @{}
    foreach ($tracked in @(git -C $root -c core.quotepath=off ls-files)) {
        $leaf = [System.IO.Path]::GetFileName($tracked).ToLowerInvariant()
        $leafCount[$leaf] = 1 + [int]$leafCount[$leaf]
    }
    # 区切りの無い名前（ファイル名・リポジトリの直下のファイル）は、ほかの名前の一部（xlsx_perf.yml の perf.yml など）に当たらないよう、前に名前の字が無い所だけ
    $patterns = New-Object System.Collections.Generic.List[string]
    foreach ($file in @($changed | Where-Object { $_ -and $_ -notmatch '(?i)^tests/gui/' })) {
        $leaf = [System.IO.Path]::GetFileName($file)
        $names = @($file, $file.Replace('/', '\'))
        if ([int]$leafCount[$leaf.ToLowerInvariant()] -le 1) { $names += $leaf }
        foreach ($name in $names) {
            $boundary = if ($name -match '[\\/]') { "" } else { '(?<![\w.\\/-])' }
            $patterns.Add($boundary + [regex]::Escape($name))
        }
    }
    $found = New-Object System.Collections.Generic.List[string]
    if ($patterns.Count -eq 0) { return $found.ToArray() }
    $regex = [regex]::new("(?i)" + ($patterns -join "|"))
    foreach ($test in getCommitTestFiles $root) {
        if ($regex.IsMatch([System.IO.File]::ReadAllText((Join-Path $root $test)))) { $found.Add($test) }
    }
    return $found.ToArray()
}

# CI の PR の広い選び方。対応表で選んだテストに、変えたファイルを書いてあるテストと、
# 文書（.md・docs/）でないものを変えたときは tests/meta/ の全部（リポジトリ全体を調べる決まりの検査）を足す
function addWideTests($selected, [string[]]$files, [string]$root) {
    if ($selected.All) { return $selected }
    $changed = @($files | Where-Object { $_ } | ForEach-Object { $_.Replace('\', '/') })
    $paths = New-Object System.Collections.Generic.List[string]
    $wanted = @($selected.Paths) + @(selectReferencingTests $changed $root)
    if (@($changed | Where-Object { $_ -notmatch '(?i)(\.md$|^docs/)' }).Count -gt 0) {
        $wanted += @(getCommitTestFiles $root | Where-Object { $_ -match '^tests/meta/' })
    }
    foreach ($path in $wanted) { if ($path -and !$paths.Contains($path)) { $paths.Add($path) } }
    return @{ All = $false; Paths = $paths.ToArray() }
}

# DLL ありの回でいつも流す、C# に切り替えた道具のテスト（docs/design/testing/ci.md「test.yml」）
$script:alwaysNativeTests = @(
    "tests/tebunko/core/native.Tests.ps1", "tests/meta/safety.Tests.ps1", "tests/tebunko/core/native_office.Tests.ps1",
    "tests/tebunko/core/native_xlsx_objects.Tests.ps1", "tests/tebunko/indexer/extract_office.Tests.ps1",
    "tests/tebunko/index/content_index_native.Tests.ps1", "tests/tebunko/index/content_index_store.Tests.ps1",
    "tests/tebunko/index/gram_native.Tests.ps1", "tests/tebunko/index/gram_index_store.Tests.ps1", "tests/tebunko/index/gram_build.Tests.ps1",
    "tests/tebunko/search", "tests/tebunko/core/native_xlsx_format.Tests.ps1", "tests/tebunko/core/native_xlsx.Tests.ps1",
    "tests/tebunko/ui/search/native_result_groups.Tests.ps1", "tests/tebunko/ui/result_list.Tests.ps1"
)

# DLL ありの回に流すテスト。いつも流すテストに、選んだテスト（全部なら全テスト）のうち DLL の有無で道が変わるもの
# （DLL を置いたときだけ流す $dllPlaced・道の切り替え・DLL のファイル名が書いてあるもの）を足す
function selectNativeTests($selected, [string]$root) {
    $candidates = if ($selected.All) { getCommitTestFiles $root } else { @($selected.Paths) }
    $paths = New-Object System.Collections.Generic.List[string]
    foreach ($path in $script:alwaysNativeTests) { $paths.Add($path) }
    foreach ($test in @($candidates)) {
        $full = Join-Path $root $test
        if ($paths.Contains($test) -or $test -match '(?i)^tests/tebunko/search/' -or !(Test-Path -LiteralPath $full -PathType Leaf)) { continue }
        if ([System.IO.File]::ReadAllText($full) -match 'dllPlaced|getNativeCore|setNativeCoreEnabled|tebunko\.core\.dll') { $paths.Add($test) }
    }
    return @{ All = $false; Paths = $paths.ToArray() }
}

# CI が固定した PSScriptAnalyzer の版（.github/workflows/test.yml の PSSA_VERSION）。無ければ空
function readPinnedAnalyzerVersion([string]$root) {
    $yml = Join-Path $root ".github\workflows\test.yml"
    if (!(Test-Path -LiteralPath $yml)) { return "" }
    foreach ($line in [System.IO.File]::ReadAllLines($yml)) {
        if ($line -match '^\s*PSSA_VERSION:\s*([0-9][0-9.]*)\s*$') { return $Matches[1] }
    }
    return ""
}

# テストと静的解析の終了コードから、フックの終了コードを決める（テストの失敗を先に返す）
function decideCommitExit([int]$testExit, [int]$analyzerExit) {
    if ($testExit -ne 0) { return $testExit }
    return $analyzerExit
}

# 選んだファイルに check_analyzer.ps1 -Path をかける。戻り値は終了コード（飛ばしたときは 0）。
# ベースラインは CI が固定した版の件数なので、その版が手元に無いときも飛ばす（版が違うと件数がずれ、コードを変えなくても止まるため）
function runCommitAnalyzer([string[]]$targets, [string]$script, [string]$module, [string]$version, [string]$edition) {
    if ($targets.Count -eq 0) { return 0 }
    if ($edition -ne "Desktop") {
        Write-Warning "Windows PowerShell 以外で動いているため、静的解析を飛ばします（CI が検査します）。powershell.exe で実行してください。"
        return 0
    }
    $installed = @(Get-Module -ListAvailable -Name $module)
    if ($installed.Count -eq 0) {
        Write-Warning "$module が入っていないため、静的解析を飛ばします（CI が検査します）。"
        return 0
    }
    if ($version -and !(@($installed | Where-Object { $_.Version.ToString() -eq $version }).Count)) {
        Write-Warning "$module $version が入っていないため、静的解析を飛ばします（ベースラインはこの版の件数。CI が検査します）。"
        return 0
    }
    "静的解析をかけます: $($targets -join ', ')" | Out-Host
    $was = $env:PSSA_VERSION
    try {
        if ($version) { $env:PSSA_VERSION = $version }
        & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $script -Path ($targets -join ",") | Out-Host
        return $LASTEXITCODE
    } finally {
        $env:PSSA_VERSION = $was
    }
}

if ($PSBoundParameters.ContainsKey("Files")) {
    # powershell.exe -File で呼ぶと、-Files a,b は配列にならず 1 つの文字列で渡るため、カンマで分ける
    $Files = @($Files | ForEach-Object { $_ -split "," } | ForEach-Object { $_.Trim() })
} elseif ($Base) {
    $Files = @(git -C $rootDir -c core.quotepath=off diff --name-only --no-renames $Base HEAD)
    if ($LASTEXITCODE -ne 0) { throw "git diff $Base HEAD が失敗しました" }
} else {
    # 名前を変えたファイルは、消したファイルと足したファイルに分けて受け取る（消した側も選ぶ材料にするため）
    $Files = @(git -C $rootDir -c core.quotepath=off diff --cached --name-only --no-renames)
    if ($LASTEXITCODE -ne 0) { throw "git diff --cached が失敗しました" }
}

. (Join-Path $PSScriptRoot "analyzer_baseline.ps1")
if (!$PSBoundParameters.ContainsKey("AnalyzerVersion")) { $AnalyzerVersion = readPinnedAnalyzerVersion $rootDir }
$selected = selectCommitTests $Files $rootDir
if ($Base -or $Wide) { $selected = addWideTests $selected $Files $rootDir }
if ($Native) { $selected = selectNativeTests $selected $rootDir }
$analyzerTargets = @(selectAnalyzerFiles $Files $rootDir)

if ($List) {
    if ($selected.All) { "all" } else { $selected.Paths }
    exit 0
}
if ($ListAnalyzerVersion) {
    $AnalyzerVersion
    exit 0
}
if ($ListAnalyzer) {
    $analyzerTargets
    exit 0
}

# 静的解析はテストより先に流す。scripts・tools の設定の PSScriptAnalyzer は 2 GB 近く使い、テストの後に流すと、
# テスト（このプロセスで流す）が持ったままのメモリと重なるため。どちらかが落ちても両方を流し、テストの終了コードを先に返す
# DLL ありの回（-Native）は、同じ変更に 1 回目（DLL なし）がかけたので、かけない
$analyzerExit = if ($Native) { 0 } else { runCommitAnalyzer $analyzerTargets $AnalyzerScript $AnalyzerModule $AnalyzerVersion $Edition }

$run = Join-Path $rootDir "tests\run.ps1"
$testCode = 0
if ($TestExit -ge 0) {
    $testCode = $TestExit
} elseif ($selected.All -and $Base) {
    "既定のテスト（Unit・Io・Meta）を全部流します。" | Out-Host
    & $run -Quiet
    $testCode = $LASTEXITCODE
} elseif ($selected.All) {
    Write-Host "速いテスト（Unit・Meta）を全部流します。"
    & $run -Tag Unit, Meta -Quiet
    $testCode = $LASTEXITCODE
} elseif ($selected.Paths.Count -eq 0) {
    Write-Host "変更に対応するテストはありません（全部のテストは CI の毎日の実行で流します）。"
} else {
    Write-Host "変更に対応するテストを流します: $(($selected.Paths | ForEach-Object { $_ -replace '^tests/', '' }) -join ', ')"
    & $run -Path @($selected.Paths | ForEach-Object { Join-Path $rootDir $_ }) -Quiet
    $testCode = $LASTEXITCODE
}

exit (decideCommitExit $testCode $analyzerExit)
