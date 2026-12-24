# ワークスペースの移動を始める・終える処理（tebunko\ui\settings\settings.ps1 の startWorkspaceMove・finishWorkspaceMove・updateMainContentOperable）の、
# 移している間のナビ・中身の操作を止める動きのテスト。関数だけをファイルから取り出し、画面の部品は偽物にする。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState   # 仕事の旗の入れ物（どれも下りた状態）
    . "${scriptsDir}\tebunko\ui\shell\setting_saver.ps1"
    initSettingSaverState
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\settings\settings.ps1", [ref]$tokens, [ref]$errors)
    foreach ($name in "updateMainContentOperable", "startWorkspaceMove", "finishWorkspaceMove") {
        $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }

    function updateIndexingButton { }
    function setStatus { param ($text) }
    function showIndexingWait { param ($kind) }
    function closeIndexingWait { }
    function getWorkspaceJobQueue { param ($folders) return $null }
    function switchWorkspace { }
    function requestGramBuild { param ($reason) $global:moveProbe.GramRequests.Add($reason) }
    function showMessage { param ($text, $button, $icon) }
    function getWorkspaceMoveChange { param ($output) return $null }
    function getWorkspaceMoveOutcome {
        param ($change, $errorText, $closeRequested, $mode, $folder, $previous)
        if ($global:moveProbe.OutcomeThrow) { throw "結果を決められない" }
        return $global:moveProbe.Outcome
    }
    function startJob {
        param ($work, $arguments, $onDone, $queue)
        $global:moveProbe.EnabledAtStart = @($ui.NavHost.IsEnabled, $ui.ContentHost.IsEnabled)
        $global:moveProbe.Work = $work
        if ($global:moveProbe.Throw) { throw "始められない" }
    }
}

Describe "ワークスペースの移動中のナビ・中身の操作" -Tag Unit {
    BeforeEach {
        $script:ui = @{ NavHost = [pscustomobject]@{ IsEnabled = $true }; ContentHost = [pscustomobject]@{ IsEnabled = $true } }
        $ui = $script:ui
        $global:moveProbe = @{ EnabledAtStart = $null; Throw = $false; OutcomeThrow = $false; Outcome = $null; Work = $null; GramRequests = (New-Object System.Collections.Generic.List[string]) }
        $script:gramBuildResumeAfterMove = $null
        $script:workspace = [pscustomobject]@{ Dir = "C:\前" }
        $script:window = $null
        setJobFlag "Moving" $false
        $script:searchService = [pscustomobject]@{ Cancelled = 0 } | Add-Member -MemberType ScriptMethod -Name Cancel -Value { $this.Cancelled++ } -PassThru
    }
    AfterAll {
        Remove-Variable -Name moveProbe -Scope Global -ErrorAction SilentlyContinue
    }

    It "updateMainContentOperable は、移している間だけナビと中身を使えなくする" {
        setJobFlag "Moving" $true
        updateMainContentOperable
        $script:ui.NavHost.IsEnabled | Should -BeFalse
        $script:ui.ContentHost.IsEnabled | Should -BeFalse
        setJobFlag "Moving" $false
        updateMainContentOperable
        $script:ui.NavHost.IsEnabled | Should -BeTrue
        $script:ui.ContentHost.IsEnabled | Should -BeTrue
    }

    It "startWorkspaceMove は、裏の仕事を始める前にナビと中身を使えなくし、検索の司令の検索・用意の空の検索を止める" {
        startWorkspaceMove "move" "C:\前" "C:\後"
        @($global:moveProbe.EnabledAtStart) | Should -Be @($false, $false)
        (testJobFlag "Moving") | Should -BeTrue
        $script:searchService.Cancelled | Should -Be 1
    }

    It "startWorkspaceMove は、始められなかったら、印を下ろしてナビと中身を元に戻し、例外を返す" {
        $global:moveProbe.Throw = $true
        { startWorkspaceMove "move" "C:\前" "C:\後" } | Should -Throw
        (testJobFlag "Moving") | Should -BeFalse
        $script:ui.NavHost.IsEnabled | Should -BeTrue
        $script:ui.ContentHost.IsEnabled | Should -BeTrue
    }

    It "finishWorkspaceMove は、<name>でも、印を下ろしてナビと中身を元に戻す" -TestCases @(
        @{ name = "成功"; outcome = @{ Ok = $true; Close = $false; Status = ""; Warning = "" }; throws = $false; expectThrow = $false }
        @{ name = "失敗"; outcome = @{ Ok = $false; Close = $false; Status = ""; Warning = "移せませんでした" }; throws = $false; expectThrow = $false }
        @{ name = "結果の判断が例外"; outcome = $null; throws = $true; expectThrow = $true }
    ) {
        setJobFlag "Moving" $true
        updateMainContentOperable
        $script:ui.NavHost.IsEnabled | Should -BeFalse
        $global:moveProbe.Outcome = $outcome
        $global:moveProbe.OutcomeThrow = $throws
        $script:ui.WorkspaceBox = [pscustomobject]@{ Text = "" }
        if ($expectThrow) {
            { finishWorkspaceMove "move" "C:\前" "C:\後" $null "" } | Should -Throw
        } else {
            finishWorkspaceMove "move" "C:\前" "C:\後" $null ""
        }
        (testJobFlag "Moving") | Should -BeFalse
        $script:ui.NavHost.IsEnabled | Should -BeTrue
        $script:ui.ContentHost.IsEnabled | Should -BeTrue
    }

    It "finishWorkspaceMove は、<name>とき、移す前に止めた gram 索引の裏の仕事を<what>" -TestCases @(
        @{ name = "移せなかった"; what = "頼み直す"; ok = $false; expected = @("import") }
        @{ name = "移せた"; what = "頼み直さない（切り替えた先で開いたときに頼む）"; ok = $true; expected = @() }
    ) {
        $script:gramBuildResumeAfterMove = "import"
        $global:moveProbe.Outcome = @{ Ok = $ok; Close = $false; Status = ""; Warning = "移せませんでした" }
        $script:ui.WorkspaceBox = [pscustomobject]@{ Text = "" }
        finishWorkspaceMove "move" "C:\前" "C:\後" $null ""
        @($global:moveProbe.GramRequests) | Should -Be @($expected)
        $script:gramBuildResumeAfterMove | Should -BeNullOrEmpty -Because "次の移動に持ち越さない"
    }
}

Describe "ワークスペースを移す裏の仕事" -Tag Io {
    BeforeEach {
        $script:ui = @{ NavHost = [pscustomobject]@{ IsEnabled = $true }; ContentHost = [pscustomobject]@{ IsEnabled = $true } }
        $ui = $script:ui
        $global:moveProbe = @{ EnabledAtStart = $null; Throw = $false; OutcomeThrow = $false; Outcome = $null; Work = $null; GramRequests = (New-Object System.Collections.Generic.List[string]) }
        $script:window = $null
        setJobFlag "Moving" $false
        $script:searchService = $null
    }
    AfterAll {
        Remove-Variable -Name moveProbe -Scope Global -ErrorAction SilentlyContinue
    }

    It "今のワークスペースのフォルダが無くても、<mode> で移せる（gram 索引の鍵を待つ所で止めない）" -TestCases @(
        @{ mode = "move" }
        @{ mode = "reset" }
    ) {
        $base = Join-Path $TestDrive ([guid]::NewGuid().ToString("N"))
        $from = Join-Path $base "missing_ws"
        $to = Join-Path $base "new_ws"
        [void][System.IO.Directory]::CreateDirectory($to)
        $settings = Join-Path $base "setting.config"
        [System.IO.File]::WriteAllText($settings, "{}")
        $script:workspace = [pscustomobject]@{ Dir = $from }

        startWorkspaceMove $mode $from $to
        $global:moveProbe.Work | Should -Not -BeNullOrEmpty
        $result = & $global:moveProbe.Work $mode $from $to $settings

        $result.Ok | Should -BeTrue
        [System.IO.Directory]::Exists($from) | Should -BeFalse -Because "無いフォルダの鍵のファイルを作らない"
    }
}