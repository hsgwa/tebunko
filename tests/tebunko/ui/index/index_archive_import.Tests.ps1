# インポートが終わった後の画面の処理（tebunko\ui\index\index_archive.ps1 の continueImportIndex の、成功したときの処理）のテスト。
# 関数だけをファイルから取り出し、ダイアログ・裏の仕事・画面の読み直しは偽物にする。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_archive_view.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\index\index_archive.ps1", [ref]$tokens, [ref]$errors)
    $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq "continueImportIndex" }, $true)
    . ([scriptblock]::Create($definition.Extent.Text))

    function getUsedIndexNames { param ($items, $exclude, $leftover) , @() }
    function getImportSuggestedName { param ($name, $used) $name }
    function showIndexImportDialog { param ($name, $info) @{ CollisionMode = "Rename"; Name = $name; Path = "C:\元\営業" } }
    function startIndexArchiveJob {
        # 裏の仕事は出さず、成功したときの処理を取っておく（テストが呼んで、終わったことにする）
        param ($operation, $scriptBlock, $arguments, $onSuccess, $paths, $busyText, $progress)
        $script:onSuccess = $onSuccess
    }
    function loadTargets { $script:calls.Add("loadTargets") }
    function refreshIndexViews { $script:calls.Add("refreshIndexViews") }
    function requestGramBuild { param ($reason) $script:calls.Add("requestGramBuild:$reason") }
    function setStatus { param ($text) $script:statuses.Add($text) }
    function startIndexing { $script:calls.Add("startIndexing") }
}

Describe "continueImportIndex（インポートが終わった後）" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "ローカルのワークスペースは、裏で準備を進めると知らせる"; queue = "default"; expected = "インデックス [営業] をインポートしました（3 ファイル）。 検索を速くする準備を裏で進めています（検索はすぐ使えます）。" }
        @{ label = "ネットワークのワークスペースは、次の更新まで遅いことがあると知らせる"; queue = "network"; expected = "インデックス [営業] をインポートしました（3 ファイル）。 次の更新までは、検索が遅くなることがあります。" }
    ) {
        $script:calls = New-Object System.Collections.Generic.List[string]
        $script:statuses = New-Object System.Collections.Generic.List[string]
        $script:workspace = [pscustomobject]@{ Dir = "C:\ws" }
        Mock getWorkspaceJobQueue { $queue }

        continueImportIndex "C:\営業.zip" @{ IndexName = "営業" }
        & $script:onSuccess @{ Name = "営業"; Files = 3; Warnings = @(); Enabled = $true }

        @($script:statuses) | Should -Be @($expected)
        @($script:calls) | Should -Be @("loadTargets", "refreshIndexViews", "requestGramBuild:import") -Because "確認を出さず、更新も始めない"
    }

    It "置き換えを取りやめた（結果が無い）ときは、何もしない" {
        $script:calls = New-Object System.Collections.Generic.List[string]
        $script:statuses = New-Object System.Collections.Generic.List[string]
        $script:workspace = [pscustomobject]@{ Dir = "C:\ws" }

        continueImportIndex "C:\営業.zip" @{ IndexName = "営業" }
        & $script:onSuccess $null

        $script:calls.Count | Should -Be 0
        $script:statuses.Count | Should -Be 0
    }
}
