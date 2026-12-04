# 検索の終わり（tebunko\ui\search\search_session.ps1 の finishSearch）のうち、gram 索引を裏で作る頼みのテスト。
# 関数だけをファイルから取り出し、画面の部品と表示の関数は偽物にする（ファイルは画面を作る処理を含むため、そのままは読み込まない）。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$tokens, [ref]$errors)
    $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq "finishSearch" }, $true)
    . ([scriptblock]::Create($definition.Extent.Text))

    function markTrace { param ($a, $b) }
    function writeTrace { param ($a, $b, [switch]$Once) }
    function isIndexing { $false }
    function updateSearchButton { }
    function finishResults { }
    function updateExportButton { }
    function setStatus { param ($text) }
    function getNoKindMatchText { param ($kinds) "" }
    function getNoHitText { "" }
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
        foreach ($name in @("SearchProgress", "SummaryText", "NoHitText")) {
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
