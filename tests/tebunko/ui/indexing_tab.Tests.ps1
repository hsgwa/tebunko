# インデックス作成の開始（tebunko\ui\indexing_tab.ps1 の startIndexing）のテスト。
# 画面と裏の列は偽物にする。ワークスペースが共有フォルダにある場面は、実在しない UNC のパスで表す。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState   # 仕事の旗の入れ物（どれも下りた状態）

    $script:statuses = New-Object System.Collections.Generic.List[string]
    $script:jobs = New-Object System.Collections.Generic.List[object]
    $script:continued = New-Object System.Collections.Generic.List[object]
    $script:buttonUpdates = 0

    function setStatus { param([string]$text) $script:statuses.Add($text) }
    function startJob {
        # 裏の列には出さず、依頼を取っておく（テストが onDone を呼んで、終わったことにする）
        param ([scriptblock]$scriptBlock, [object[]]$arguments, [scriptblock]$onDone, [string]$queue = "default")
        $script:jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments; OnDone = $onDone; Queue = $queue })
    }
    function updateIndexingButton { $script:buttonUpdates++ }
    function showMessage { param($text, $button, $kind) $script:statuses.Add("message:$text") }
    function selectScreen { param($name) }
    function showIndexingConfirmDialog { param ($plan) $script:dialogAnswer }
    function answerIndexingPlan { param ($channel, $answer) }
    function showIndexTextExtensionsDialog { param ($Owner, $IndexName, $Excluded, $Counts, $CountsSource, $CountsTime) $null }  # 拡張子を選ぶダイアログ（画面。Mock で差し替える）
    function continueStartIndexing {
        # 続きの中身（前の版のインデックスの確かめとインデクサの開始）は画面を使うため、受け取った引数だけを記録する
        param ($legacyState, [string[]]$onlyNames)
        $script:continued.Add(@{ LegacyState = $legacyState; OnlyNames = $onlyNames })
    }

    . "${scriptsDir}\tebunko\ui\indexing_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"   # 開始の可否（getJobGates）

    # 画面の型を使うファイルは読み込まず、必要な関数だけを取り出す
    # （dot-source は、この場の scope で行う）
    foreach ($source in @(
            @{ File = "${scriptsDir}\tebunko\ui\indexing_tab.ps1"; Names = @("startIndexing", "finishWorkspaceCheck", "confirmIndexingTargets", "changeIndexingTextExtensions", "restartIndexingIfRequested", "startIndexingForRestart", "waitAndRestartIndexing", "getIndexingScanText", "finishIndexing", "showIndexingFinishCounts", "updateIndexingConfirmTotal", "updateIndexingProgress", "setIndexingStopping") }
            @{ File = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Names = @("isIndexing", "isIndexingOrPreparing") }
        )) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($source.File, [ref]$null, [ref]$null)
        foreach ($functionName in $source.Names) {
            $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $functionName }, $true)
            . ([scriptblock]::Create($node.Extent.Text))
        }
    }

    function runJob {
        # 裏の仕事の中身を、この場の Mock が効くように作り直して（startJob と同じく文字列から）流す
        param ($job)
        $block = [scriptblock]::Create($job.ScriptBlock.ToString())
        $jobArguments = $job.Arguments
        & $block @jobArguments
    }
}

Describe "startIndexing" -Tag Unit {
    BeforeEach {
        $script:statuses.Clear()
        $script:jobs.Clear()
        $script:continued.Clear()
        $script:buttonUpdates = 0
        $script:indexingSession = $null
        setJobFlag "Preparing" $false
        Mock getWorkspaceBlockMessage { "" }
    }

    Context "ネットワークのワークスペース" {
        BeforeEach {
            $script:workspace = newTestWorkspace @{ Dir = "\\fileserver\共有\ws" }
        }

        It "場所に触れず、裏の列（network）に出して、確かめている間は他の操作を止める" {
            Mock getLegacyIndexState { throw "画面のスレッドで調べた" }

            startIndexing @("営業")

            Should -Invoke getLegacyIndexState -Times 0
            $script:jobs.Count | Should -Be 1
            $script:jobs[0].Queue | Should -Be "network"
            (testJobFlag "Preparing") | Should -Be $true
            (isIndexingOrPreparing) | Should -Be $true
            $script:buttonUpdates | Should -BeGreaterThan 0
            $script:statuses[0] | Should -Be (getWorkspaceCheckingStatus)
            $script:continued.Count | Should -Be 0
        }

        It "確かめている間に、もう一度押しても、新しい依頼は出さない" {
            startIndexing
            startIndexing

            $script:jobs.Count | Should -Be 1
        }

        It "裏の仕事: 届かないときは、前の版のインデックスを調べずに知らせる" {
            Mock getPathState { @{ State = "Unreachable" } }
            Mock getLegacyIndexState { throw "届かない場所を調べた" }
            startIndexing

            $result = @(runJob $script:jobs[0])[0]

            $result.Unreachable | Should -Be $true
            Should -Invoke getLegacyIndexState -Times 0
        }

        It "裏の仕事: 届くときは、前の版のインデックスの状態を返す" {
            Mock getPathState { @{ State = "Found" } }
            Mock getLegacyIndexState { @{ HasLegacyIndex = $true; ContentEmpty = $false } }
            startIndexing

            $result = @(runJob $script:jobs[0])[0]

            $result.Unreachable | Should -Be $false
            $result.LegacyState.HasLegacyIndex | Should -Be $true
        }

        It "確かめが終わったら、止めていた操作を戻して、続きを始める（選んだ名前を引き継ぐ）" {
            startIndexing @("営業")

            & $script:jobs[0].OnDone @(@{ Unreachable = $false; LegacyState = @{ HasLegacyIndex = $false } }) ""

            (testJobFlag "Preparing") | Should -Be $false
            $script:continued.Count | Should -Be 1
            $script:continued[0].OnlyNames | Should -Be @("営業")
            $script:statuses[$script:statuses.Count - 1] | Should -Be ""
        }

        It "届かなかったら、接続できないことを出して、始めない" {
            startIndexing

            & $script:jobs[0].OnDone @(@{ Unreachable = $true; LegacyState = $null }) ""

            (testJobFlag "Preparing") | Should -Be $false
            $script:continued.Count | Should -Be 0
            $script:statuses[$script:statuses.Count - 1] | Should -Be "ワークスペースに接続できません：\\fileserver\共有\ws"
        }

        It "確かめに失敗したときも、始めない（止めていた操作は戻す）" {
            startIndexing

            & $script:jobs[0].OnDone @() "届きません"

            (testJobFlag "Preparing") | Should -Be $false
            $script:continued.Count | Should -Be 0
            $script:statuses[$script:statuses.Count - 1] | Should -BeLike "ワークスペースに接続できません：*"
        }
    }

    Context "ローカルのワークスペース" {
        It "裏の仕事は出さず、その場で前の版のインデックスを調べて続きを始める" {
            $script:workspace = newTestWorkspace @{ Dir = "C:\Users\test\tebunko_ws" }
            Mock getLegacyIndexState { @{ HasLegacyIndex = $false; ContentEmpty = $true } }

            startIndexing @("営業")

            $script:jobs.Count | Should -Be 0
            (testJobFlag "Preparing") | Should -Be $false
            $script:continued.Count | Should -Be 1
            $script:continued[0].OnlyNames | Should -Be @("営業")
        }
    }

    It "既定のワークスペースにほかのファイルがあるときは、確かめず始めない" {
        $script:workspace = newTestWorkspace @{ Dir = "\\fileserver\共有\ws" }
        Mock getWorkspaceBlockMessage { "ほかのファイルがあります" }

        startIndexing

        $script:jobs.Count | Should -Be 0
        $script:continued.Count | Should -Be 0
        (testJobFlag "Preparing") | Should -Be $false
    }
}

Describe "updateIndexingConfirmTotal の主ボタン" -Tag Unit {
    BeforeEach {
        $names = @("StartButton", "TotalText", "SubfolderRemovalNote", "TextExcludeRemovalNote", "RetryCheck", "CloudWarnText", "CloudCheck", "CloudRememberCheck")
        $ctrl = @{}
        foreach ($name in $names) {
            $ctrl[$name] = [pscustomobject]@{ Content = ""; Text = ""; Visibility = ""; IsChecked = $false; IsEnabled = $false }
        }
        $script:confirmDialog = @{ Plan = @(); Ctrl = $ctrl; View = $null }
        $script:indexingOnlyNames = @("営業")
        Mock getIndexingConfirmView {
            @{ Confirm = @{ Text = "合計"; Button = "更新を開始" }; SubfolderRemovalNote = ""; TextExcludeRemovalNote = ""; RetryVisible = $false; RetryText = ""
                CloudVisible = $false; CloudWarn = ""; CloudCheckText = ""; Include = $false }
        }
    }

    It "主ボタンは、判断層が決めた文言（何度書き直しても同じ）" {
        updateIndexingConfirmTotal
        updateIndexingConfirmTotal

        $script:confirmDialog.Ctrl.StartButton.Content | Should -Be "更新を開始"
        $script:confirmDialog.Ctrl.TotalText.Text | Should -Be "合計"
    }
}

Describe "finishIndexing" -Tag Unit {
    BeforeAll {
        function closeIndexingWait { }
        function rememberTextExtCounts { param ($plan) }
        function setIndexingBanner { param ($level, $kind) }
        function setIndexingBannerBehavior { }
        function getIndexingBannerLevel { param ($exitCode, $failed) "warn" }
        function getIndexingSkippedView { param ($skipped) $null }
        function refreshIndexingState { }
        function refreshIndexSummary { }
        function loadIndexTree { }
        function refreshLeftoverIndexes { }
        function restartIndexingIfRequested { param ($exitCode) }
        function closeIndexingBanner { $script:bannerClosed++ }
        function getIndexingProgress { $null }
        function requestGramBuild { param ($reason) $script:gramRequests.Add($reason) }
    }

    BeforeEach {
        $script:statuses.Clear()
        $script:gramRequests = New-Object System.Collections.Generic.List[string]
        $script:bannerClosed = 0
        $script:taskbar = [pscustomobject]@{ ProgressState = "" }
        $script:indexingTimer = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name Stop -Value { } -PassThru
        $script:ui = @{}
        foreach ($name in @("IndexingProgress", "IndexingProgressText", "IndexingProgressDetail", "IndexingProgressEta", "IndexingStopButton", "IndexingProgressPanel", "IndexingSearchButton")) {
            $script:ui[$name] = [pscustomobject]@{ IsIndeterminate = $false; Value = 0; Text = ""; Visibility = "" }
        }
        $script:indexingRestart = $null
    }

    It "拡張子を変えて取りやめた回（始め直しの印あり）は、ステータスに出さず、帯も閉じない" {
        $script:indexingCanceledAtConfirm = $true
        $script:indexingRestart = @{ OnlyNames = @("営業") }
        $script:indexingSession = [pscustomobject]@{ Channel = @{ OnlySkipped = @(); Plan = @{} } } |
            Add-Member -MemberType ScriptMethod -Name GetExitCode -Value { 2 } -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetError -Value { "" } -PassThru |
            Add-Member -MemberType ScriptMethod -Name Close -Value { } -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetCloudSkipped -Value { @() } -PassThru

        finishIndexing

        $script:bannerClosed | Should -Be 0
        @($script:statuses).Count | Should -Be 0
    }

    It "<label>" -TestCases @(
        @{ label = "確認で取りやめたら、帯もステータスも触らない。始める前に止めた gram 索引の裏の仕事を頼み直す"; exit = 2; canceled = $true; closed = 0; statuses = @(); resume = "import"; gram = @("import") }
        @{ label = "更新を中止したときは、帯もステータスも触らない。止めた裏の仕事を頼み直す"; exit = 2; canceled = $false; closed = 0; statuses = @(); resume = "open"; gram = @("open") }
        @{ label = "始める前に止めた裏の仕事が無ければ、中止でも頼まない"; exit = 2; canceled = $false; closed = 0; statuses = @(); resume = $null; gram = @() }
        @{ label = "完了したときは、gram 索引は回の終わりに作ったので頼まない"; exit = 0; canceled = $false; closed = 0; statuses = @(); resume = "import"; gram = @() }
        @{ label = "続けられなかったときは、エラーのメッセージだけ。止めた裏の仕事を頼み直す"; exit = 1; canceled = $false; closed = 0; statuses = @("message:インデックスを更新できませんでした。`n`n詳しくはログを確認してください。"); resume = "import"; gram = @("import") }
    ) {
        param ($label, $exit, $canceled, $closed, $statuses, $resume, $gram)
        $script:gramBuildResumeAfterIndexing = $resume
        $script:indexingCanceledAtConfirm = $canceled
        $code = $exit
        $script:indexingSession = [pscustomobject]@{ Channel = @{ OnlySkipped = @(); Plan = @{} } } |
            Add-Member -MemberType ScriptMethod -Name GetExitCode -Value { $code }.GetNewClosure() -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetError -Value { "" } -PassThru |
            Add-Member -MemberType ScriptMethod -Name Close -Value { } -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetCloudSkipped -Value { @() } -PassThru

        finishIndexing

        $script:bannerClosed | Should -Be $closed
        @($script:statuses) | Should -Be @($statuses)
        @($script:gramRequests) | Should -Be @($gram)
        $script:gramBuildResumeAfterIndexing | Should -BeNullOrEmpty -Because "次の回に持ち越さない"
    }

    It "回の終わりで、行に置いた割合の控えを消す" {
        $script:indexRowsPercent = 45
        $script:indexingSession = [pscustomobject]@{ Channel = @{ OnlySkipped = @(); Plan = @{} } } |
            Add-Member -MemberType ScriptMethod -Name GetExitCode -Value { 0 } -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetError -Value { "" } -PassThru |
            Add-Member -MemberType ScriptMethod -Name Close -Value { } -PassThru |
            Add-Member -MemberType ScriptMethod -Name GetCloudSkipped -Value { @() } -PassThru

        finishIndexing

        $script:indexRowsPercent | Should -BeNullOrEmpty
    }
}

Describe "confirmIndexingTargets" -Tag Unit {
    BeforeEach {
        $script:statuses.Clear()
        $script:indexingConfirmed = $false
        $script:indexingCanceledAtConfirm = $false
        $script:indexingRate = 1
        $script:indexingSession = @{ Channel = @{ Plan = @{} } }
        $script:ui = @{
            IndexingProgress     = [pscustomobject]@{ IsIndeterminate = $false }
            IndexingProgressText = [pscustomobject]@{ Text = "" }
            IndexingProgressDetail = [pscustomobject]@{ Text = "" }
            IndexingStopButton   = [pscustomobject]@{ IsEnabled = $true }
        }
    }

    It "更新を始める返事のときは、前の操作の結果の文を消す" {
        $script:dialogAnswer = @{ RetryFailed = $false; IncludeCloud = $false }

        confirmIndexingTargets

        $script:statuses.Count | Should -Be 1
        $script:statuses[0] | Should -Be ""
    }

    It "取りやめたときは、ステータスバーの文に触れない" {
        $script:dialogAnswer = $null

        confirmIndexingTargets

        $script:indexingCanceledAtConfirm | Should -Be $true
        $script:statuses.Count | Should -Be 0
    }
}

Describe "更新を始める道（continueStartIndexing から確認まで）のステータスバーの文" -Tag Unit {
    BeforeAll {
        # 続きの本物と、一覧の保存の本物を取り出し、画面と状態を触る口だけを偽物にして、道の全体を通す
        foreach ($source in @(
                @{ File = "${scriptsDir}\tebunko\ui\indexing_tab.ps1"; Names = @("continueStartIndexing") }
                @{ File = "${scriptsDir}\tebunko\ui\index\index_list.ps1"; Names = @("saveTargets") }
            )) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($source.File, [ref]$null, [ref]$null)
            foreach ($functionName in $source.Names) {
                $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $functionName }, $true)
                . ([scriptblock]::Create($node.Extent.Text))
            }
        }
        function writeTargetFolders { param ($folders) }
        function getTargetFolders { @() }
        function getTargetsKey { param ($folders) "" }
        function updateIndexDetailPanel { }
        function newIndexerChannel { param ($confirmTargets, $onlyNames) @{ Plan = @{} } }
        function newIndexingSession { param ($channel) $script:startOrder.Add("newIndexingSession"); @{ Channel = $channel } }
        function showIndexingPanel { }
        function stopGramBuild { $script:startOrder.Add("stopGramBuild"); return "open" }
    }

    BeforeEach {
        $script:statuses.Clear()
        $script:targetItems = @()
        $script:indexingTimer = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name Start -Value { } -PassThru
        $script:indexingConfirmed = $false
        $script:ui = @{
            IndexingProgress       = [pscustomobject]@{ IsIndeterminate = $false }
            IndexingProgressText   = [pscustomobject]@{ Text = "" }
            IndexingProgressDetail = [pscustomobject]@{ Text = "" }
            IndexingStopButton     = [pscustomobject]@{ IsEnabled = $true }
        }
        $script:startOrder = New-Object System.Collections.Generic.List[string]
        $legacy = @{ HasLegacyIndex = $false; ContentEmpty = $true }
        continueStartIndexing $legacy @()
    }

    It "インデクサを始める前に gram 索引の裏の仕事を止め、止めた仕事の時機を覚える" {
        @($script:startOrder) | Should -Be @("stopGramBuild", "newIndexingSession")
        $script:gramBuildResumeAfterIndexing | Should -Be "open"
    }

    It "確認で取りやめたら、ステータスバーに何も出さない（前の操作の結果を残す）" {
        $script:dialogAnswer = $null

        confirmIndexingTargets

        $script:statuses.Count | Should -Be 0
    }

    It "確認で進めたら、前の操作の結果の文を消す（空の 1 回だけ）" {
        $script:dialogAnswer = @{ RetryFailed = $false; IncludeCloud = $false }

        confirmIndexingTargets

        $script:statuses.Count | Should -Be 1
        $script:statuses[0] | Should -Be ""
    }
}

Describe "saveTargets" -Tag Unit {
    BeforeAll {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\index\index_list.ps1", [ref]$null, [ref]$null)
        $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq "saveTargets" }, $true)
        . ([scriptblock]::Create($node.Extent.Text))
        function writeTargetFolders { param ($folders) }
        function getTargetFolders { @() }
        function getTargetsKey { param ($folders) "" }
    }

    BeforeEach {
        $script:statuses.Clear()
        $script:targetItems = @()
    }

    It "ふだんは、保存した旨をステータスバーに出す" {
        saveTargets

        $script:statuses.Count | Should -Be 1
        $script:statuses[0] | Should -BeLike "インデックス一覧を保存しました（*）"
    }

    It "-Quiet のときは、保存しても文を出さない" {
        saveTargets -Quiet

        $script:statuses.Count | Should -Be 0
    }
}

Describe "getWorkspaceCheckingStatus / getWorkspaceUnreachableStatus" -Tag Unit {
    It "確かめている間は、接続できないときに時間がかかることを知らせる" {
        getWorkspaceCheckingStatus | Should -Be "ワークスペースを確かめています…（共有フォルダに接続できないときは、しばらくかかります）"
    }

    It "届かないときは、場所を添えて知らせる" {
        getWorkspaceUnreachableStatus "\\fileserver\共有\ws" | Should -Be "ワークスペースに接続できません：\\fileserver\共有\ws"
    }
}

Describe "確認での取り込む拡張子の変更と、始め直し" -Tag Unit {
    BeforeEach {
        $script:indexingRestart = $null
        $script:indexingRecounting = $false
        $script:indexingOnlyNames = @("売上")
        $script:indexingSession = $null
        setJobFlag "Preparing" $false
        $window = [pscustomobject]@{ DialogResult = $null }
        $planRow = [pscustomobject]@{ インデックス名 = "売上"; 区分 = ${planKindIngest}; TextExtensionCounts = @{ ".log" = 5 } }
        $script:confirmDialog = @{ Window = $window; Plan = @($planRow); TextExcludes = @{ "売上" = @(".log") } }
        Mock writeIndexTextExcludes { }
        Mock startIndexing { }
    }

    It "選びが変わった［OK］は、設定にすぐ書き、同じ対象での始め直しの印を立てて、確認を取りやめとして閉じる" {
        Mock showIndexTextExtensionsDialog { , @(".log", ".csv") }

        changeIndexingTextExtensions "売上"

        Should -Invoke writeIndexTextExcludes -Times 1 -ParameterFilter { $name -eq "売上" -and (@($excluded) -join ",") -eq ".log,.csv" }
        $script:indexingRestart.OnlyNames | Should -Be @("売上")
        $script:confirmDialog.Window.DialogResult | Should -Be $false
        # ダイアログには、今数えた件数と今の選びを渡す
        Should -Invoke showIndexTextExtensionsDialog -Times 1 -ParameterFilter { $IndexName -eq "売上" -and $CountsSource -eq "now" -and $Counts[".log"] -eq 5 -and (@($Excluded) -join ",") -eq ".log" }
    }

    It "選びを変えたら、始め直しで同じ対象の startIndexing を呼ぶ" {
        Mock showIndexTextExtensionsDialog { , @(".log", ".csv") }

        changeIndexingTextExtensions "売上"
        restartIndexingIfRequested 2

        Should -Invoke startIndexing -Times 1 -ParameterFilter { (@($onlyNames) -join ",") -eq "売上" }
    }

    It "全部戻す（空の配列）［OK］も、選びが変わったものとして書く" {
        Mock showIndexTextExtensionsDialog { , @() }

        changeIndexingTextExtensions "売上"

        Should -Invoke writeIndexTextExcludes -Times 1
        $script:indexingRestart | Should -Not -BeNullOrEmpty
    }

    It "［キャンセル］と、選びが変わらない［OK］では、何もしない" -TestCases @(
        @{ result = "cancel" }
        @{ result = "same" }
    ) {
        param ($result)
        if ($result -eq "cancel") { Mock showIndexTextExtensionsDialog { $null } } else { Mock showIndexTextExtensionsDialog { , @(".LOG") } }

        changeIndexingTextExtensions "売上"

        Should -Invoke writeIndexTextExcludes -Times 0
        $script:indexingRestart | Should -BeNullOrEmpty
        $script:confirmDialog.Window.DialogResult | Should -BeNullOrEmpty
    }

    It "取りやめた回が終わったら、同じ onlyNames で startIndexing を 1 回だけ呼び、印は消える（2 回目は呼ばない）" {
        $script:indexingRestart = @{ OnlyNames = @("売上", "経理") }

        restartIndexingIfRequested 2
        restartIndexingIfRequested 2

        Should -Invoke startIndexing -Times 1 -ParameterFilter { (@($onlyNames) -join ",") -eq "売上,経理" }
        $script:indexingRestart | Should -BeNullOrEmpty
    }

    It "一覧の読み込みが続いている（仕事の旗の Naming。ネットワークのワークスペース）間は、すぐには呼ばず、待つ関数に任せる（更新の流れが消えない）" {
        Mock waitAndRestartIndexing {}
        $script:indexingRestart = @{ OnlyNames = @("売上") }
        setJobFlag "Naming" $true
        try {
            restartIndexingIfRequested 2
        } finally {
            setJobFlag "Naming" $false
        }

        Should -Invoke startIndexing -Times 0
        Should -Invoke waitAndRestartIndexing -Times 1 -ParameterFilter { (@($onlyNames) -join ",") -eq "売上" }
        $script:indexingRestart | Should -BeNullOrEmpty
    }

    It "エラーで終わった回では始め直さず、印を消す" {
        $script:indexingRestart = @{ OnlyNames = @("売上") }

        restartIndexingIfRequested 1

        Should -Invoke startIndexing -Times 0
        $script:indexingRestart | Should -BeNullOrEmpty
        $script:indexingRecounting | Should -Be $false
    }

    It "印が無ければ何も呼ばない" {
        restartIndexingIfRequested 0

        Should -Invoke startIndexing -Times 0
    }

    It "startIndexing が断られた（インデクサも準備中も無いまま）ときは、印も数えの印も消えて、もう呼ばない" {
        $script:indexingRestart = @{ OnlyNames = @() }

        restartIndexingIfRequested 2
        restartIndexingIfRequested 2

        Should -Invoke startIndexing -Times 1
        $script:indexingRestart | Should -BeNullOrEmpty
        $script:indexingRecounting | Should -Be $false
    }

    It "始め直しの数えの間だけ、帯に数えたファイル数を出す（ふだんは今までの文。口が無いときは読まない）" {
        $script:indexingSession = @{ Channel = @{ CountedFiles = 1240 } }
        getIndexingScanText | Should -Be "更新するファイルを調べています…"
        $script:indexingRecounting = $true
        getIndexingScanText | Should -Be "数えています…（1,240 ファイル）"
        $script:indexingSession = @{ Channel = @{ CountedFiles = 0 } }
        getIndexingScanText | Should -Be "数えています…"
        $script:indexingSession = $null
        getIndexingScanText | Should -Be "更新するファイルを調べています…"
    }
}

Describe "startIndexing（行の進み具合の控え）" -Tag Unit {
    It "新しい回の始めで、行に置いた割合の控えを消す" {
        $script:indexingSession = $null
        setJobFlag "Preparing" $false
        setJobFlag "Naming" $false
        $script:indexRowsPercent = 45
        $script:workspace = newTestWorkspace @{ Dir = "\\fileserver\共有\ws" }
        Mock getWorkspaceBlockMessage { "" }

        startIndexing @("営業")

        $script:indexRowsPercent | Should -BeNullOrEmpty
    }
}

Describe "updateIndexingProgress（詳細欄の置き直し）" -Tag Unit {
    BeforeAll {
        function markTrace { param ($a, $b) }
        function updateIndexingWait { param ($progress) }
        function updateIndexTabBadge { }
        function updateIndexRowsProgress { }
        function updateIndexingEta { param ($progress) }
        function getIndexingCurrentName { param ([string]$current) "営業" }
        function getIndexTargetItem { $script:detailItem }
        function updateIndexDetailPanel { $script:detailCalls++ }
        function getIndexingProgress { @{ Processed = 5; Remaining = 5; Scanned = $true; Confirming = $false; Finishing = $false; Failed = 0; Current = "営業\a.xlsx"; Detail = "" } }
    }

    BeforeEach {
        $script:detailCalls = 0
        $script:detailItem = $null
        $script:indexTraceProgress = $true
        $script:indexingEta = ""
        $script:taskbar = [pscustomobject]@{ ProgressState = ""; ProgressValue = 0 }
        $script:ui = @{}
        foreach ($name in @("IndexingProgress", "IndexingProgressText", "IndexingProgressDetail", "IndexingStopButton")) {
            $script:ui[$name] = [pscustomobject]@{ IsIndeterminate = $false; Value = 0; Text = ""; IsEnabled = $true }
        }
        $script:indexingSession = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name IsRunning -Value { $true } -PassThru
    }

    It "<label>" -TestCases @(
        @{ label = "詳細に出している行が更新中なら、詳細欄を置く"; item = [pscustomobject]@{ IndexLevel = "Run" }; calls = 1 }
        @{ label = "詳細に出している行が更新中でなければ、詳細欄を置かない"; item = [pscustomobject]@{ IndexLevel = "Ok" }; calls = 0 }
        @{ label = "詳細に出している行が無ければ、詳細欄を置かない"; item = $null; calls = 0 }
    ) {
        param ($label, $item, $calls)
        $script:detailItem = $item

        updateIndexingProgress

        $script:detailCalls | Should -Be $calls
        $script:indexingView.Processed | Should -Be 5
    }
}

Describe "updateIndexingProgress（中止を頼んだあとの詳細の文）" -Tag Unit {
    BeforeAll {
        function markTrace { param ($a, $b) }
        function updateIndexingWait { param ($progress) }
        function getIndexingProgress { @{ Processed = 0; Remaining = 0; Scanned = $false; Confirming = $false; Finishing = $false; Failed = 0; Current = ""; Detail = "C:\共有\営業部 を見ています" } }
    }

    BeforeEach {
        $script:indexTraceProgress = $true
        $script:indexingRecounting = $false
        $script:taskbar = [pscustomobject]@{ ProgressState = "" }
        $script:ui = @{}
        foreach ($name in @("IndexingProgress", "IndexingProgressText", "IndexingProgressDetail", "IndexingStopButton")) {
            $script:ui[$name] = [pscustomobject]@{ IsIndeterminate = $false; Text = "中止しています…"; IsEnabled = $true }
        }
        $script:indexingSession = [pscustomobject]@{} | Add-Member -MemberType ScriptMethod -Name IsRunning -Value { $true } -PassThru
    }

    It "<label>" -TestCases @(
        @{ label = "中止を頼んだあと（［中止］を押せない）は、数える間の詳細の文を上書きしない"; stopping = $true; detail = "中止しています…" }
        @{ label = "中止を頼んでいなければ、数える間の詳細の文を、インデクサが書いた内容にする"; stopping = $false; detail = "C:\共有\営業部 を見ています" }
    ) {
        param ($label, $stopping, $detail)
        setIndexingStopping $stopping

        updateIndexingProgress

        $ui.IndexingProgressDetail.Text | Should -Be $detail
    }

    It "setIndexingStopping は、［中止］の可否と状態を同じ向きに当てる（<stopping>）" -TestCases @(
        @{ stopping = $true }
        @{ stopping = $false }
    ) {
        param ($stopping)

        setIndexingStopping $stopping

        $script:indexingStopping | Should -Be $stopping
        $ui.IndexingStopButton.IsEnabled | Should -Be (!$stopping)
    }
}
