# 検索の終わり（tebunko\ui\search\search_session.ps1 の finishSearch）のうち、gram 索引を裏で作る頼みと、0 件の画面の出し入れのテスト。
# 関数だけをファイルから取り出し、画面の部品と表示の関数は偽物にする（ファイルは画面を作る処理を含むため、そのままは読み込まない）。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$tokens, [ref]$errors)
    $names = @("startSearch", "clearSearchView", "finishSearch", "setNoResultTitle", "testNoResultShown")
    $definitions = $ast.FindAll({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -in $names }, $true)
    foreach ($definition in $definitions) {
        . ([scriptblock]::Create($definition.Extent.Text))
    }

    function markTrace { param ($a, $b) }
    function writeTrace { param ($a, $b, [switch]$Once) }
    function isIndexing { $false }
    function updateSearchButton { }
    function finishResults { }
    function updateExportButton { }
    function setStatus { param ($text) }
    function getNoKindMatchText { param ($kinds) "" }
    function getNoHitText { "0 件の文" }
    function getNoResultTitle { param ($shared, $hits, $noKindText) if ($shared.Cancelled) { "" } else { "0 件の画面の文" } }
    function getSearchFinishSummaryText { "" }
    function getSearchFinishStatusText { "" }
    function describeSearchOption { param ($option) "" }
    function getSkippedContentIndexText { param ($count) "" }
    function startPendingExport { }
    function requestGramBuild { param ($reason) $script:gramRequests.Add($reason) }
}

Describe "finishSearch（gram 索引の頼み）" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "目録の無いインデックスを照合したら、裏で作る（stale）"; stale = $true; errorText = $null; expected = @("stale") }
        @{ label = "目録がそろっていれば頼まない"; stale = $false; errorText = $null; expected = @() }
        @{ label = "検索できなかったときは頼まない"; stale = $true; errorText = "失敗"; expected = @() }
    ) {
        $script:gramRequests = New-Object System.Collections.Generic.List[string]
        $script:workspace = [pscustomobject]@{ TraceDir = "C:\trace" }
        $script:taskbar = [pscustomobject]@{ ProgressState = "" }
        $script:ui = @{}
        foreach ($name in @("SearchProgress", "SummaryText", "NoHitText", "NoResultState", "NoResultTitle", "ResultListHost", "PreviewSplitter", "PreviewHost")) {
            $script:ui[$name] = [pscustomobject]@{ Visibility = ""; Text = "" }
        }
        $script:searchTimer = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name Stop -Value { } -PassThru
        $script:hitCount = 0
        $script:fileGroups = @{}
        $shared = @{ Error = $errorText; GramStale = $stale; GramUsed = $true; IndexTotal = 1; Total = 1; Skipped = @(); Folders = @() }
        $script:search = @{ Shared = $shared; Start = (Get-Date); Word = "語"; Option = @{} }

        finishSearch

        @($script:gramRequests) | Should -Be @($expected)
    }
}

Describe "0 件の画面の出し入れ" -Tag Unit {
    BeforeAll {
        # startSearch・clearSearchView が、結果を消すまでに呼ぶもの
        function testJobFlag { param ($name) $false }
        function testIndexReadAllowed { param ($moving) $true }
        function getWordText { "語" }
        function getCurrentWordNotice { $null }
        function getFileKindsFromUi { @() }
        function getSearchKindBalloonText { param ($kinds) "" }
        function setSearchKindBalloon { param ($text) }
        function getSearchOptionFromUi { @{ UseRegex = $false; CaseSensitive = $false } }
        function saveSearchOption { param ($option) }
        function newSearchRegex { param ($word, $simple, $case) @{ SimpleMatch = $true; Regex = $null } }
        function clearResults { param ($word, $pattern) }
        function clearDetail { }
        function clearExport { }
        function cancelPendingSourceLookup { }
        function getSearchTargets { @() }

        function finishWithNoHit {
            param ([bool]$cancelled = $false)
            $shared = @{ Error = $null; Cancelled = $cancelled; GramStale = $false; GramUsed = $false; IndexTotal = 1; Total = 1; Skipped = @(); Folders = @() }
            $script:search = @{ Shared = $shared; Start = (Get-Date); Word = "語"; Option = @{} }
            finishSearch
        }
        function getLowerVisibility {
            return (@("ResultListHost", "PreviewSplitter", "PreviewHost") | ForEach-Object { $script:ui[$_].Visibility }) -join ","
        }
    }

    BeforeEach {
        $script:workspace = [pscustomobject]@{ TraceDir = "C:\trace" }
        $script:taskbar = [pscustomobject]@{ ProgressState = "" }
        $script:ui = @{}
        foreach ($name in @("SearchProgress", "SummaryText", "FilterBox", "NoResultTitle")) {
            $script:ui[$name] = [pscustomobject]@{ Visibility = "Visible"; Text = "" }
        }
        foreach ($name in @("NoHitText", "NoResultState")) {
            $script:ui[$name] = [pscustomobject]@{ Visibility = "Collapsed"; Text = "" }
        }
        foreach ($name in @("ResultListHost", "PreviewSplitter", "PreviewHost")) {
            $script:ui[$name] = [pscustomobject]@{ Visibility = "Visible" }
        }
        $script:searchTimer = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name Stop -Value { } -PassThru
        $script:hitCount = 0
        $script:fileGroups = @{}
    }

    It "最後まで検索して 0 件なら 0 件の画面を出し、結果を消すと元に戻す（<label>）" -TestCases @(
        @{ label = "検索対象を選ばずに検索"; action = { startSearch } }
        @{ label = "ワークスペースを変えた"; action = { clearSearchView } }
    ) {
        finishWithNoHit
        testNoResultShown | Should -BeTrue
        $script:ui.NoResultTitle.Text | Should -Be "0 件の画面の文"
        getLowerVisibility | Should -Be "Hidden,Hidden,Hidden"
        $script:ui.NoHitText.Visibility | Should -Be "Collapsed"

        . $action

        testNoResultShown | Should -BeFalse
        getLowerVisibility | Should -Be "Visible,Visible,Visible"
    }

    It "途中で中止して 0 件のときは、0 件の画面にせず、表の空いた所に文を出す" {
        finishWithNoHit $true
        testNoResultShown | Should -BeFalse
        getLowerVisibility | Should -Be "Visible,Visible,Visible"
        $script:ui.NoHitText.Visibility | Should -Be "Visible"
        $script:ui.NoHitText.Text | Should -Be "0 件の文"
    }
}
