# 前回残った Office の確認の画面（tebunko\ui\leftover_dialog.ps1 の decideLeftoverPrompt）のテスト。
# 出す時機の判断（getLeftoverPromptTiming）に、閉じる途中か（shell\app_flags.ps1 の testWindowClosing）を渡すこと。画面は偽物にする。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"

    function isIndexing { $false }
    function getLeftoverPrompt { param ($processes) @{ Count = @($processes).Count } }
    function getLeftoverPromptTiming {
        # 受け取った「閉じる途中か」を控え、答えはテストが決める
        param ($count, $closing, $indexing, $noticesOpen, $ownedCount)
        $script:timingArgs = @{ Closing = $closing; Indexing = $indexing }
        return $script:timing
    }
    function showLeftoverDialog { param ($prompt) $script:shown++; "keep" }

    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\leftover_dialog.ps1", [ref]$null, [ref]$null)
    $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq "decideLeftoverPrompt" }, $true)
    . ([scriptblock]::Create($node.Extent.Text))
}

Describe "decideLeftoverPrompt" -Tag Unit {
    BeforeEach {
        initAppFlagsState
        $script:shown = 0
        $script:timing = "Skip"
        $script:timingArgs = $null
        $script:leftoverPending = $null
        $script:leftoverNoticesOpen = $false
        $script:window = [pscustomobject]@{ OwnedWindows = @() }
    }

    It "閉じる途中か（<label>）を、出す時機の判断に渡す" -TestCases @(
        @{ label = "閉じる途中でない"; changes = @{}; closing = $false }
        @{ label = "インデックス作成が止まるのを待っている"; changes = @{ Waiting = $true }; closing = $true }
        @{ label = "待ち終えて閉じる"; changes = @{ Ready = $true }; closing = $true }
        @{ label = "削除の終わりを待って閉じるだけ"; changes = @{ AfterIndexJob = $true }; closing = $false }
    ) {
        param ($label, $changes, $closing)
        setCloseState $changes

        decideLeftoverPrompt @([pscustomobject]@{ Id = 1 })

        $script:timingArgs.Closing | Should -Be $closing
        $script:shown | Should -Be 0
    }

    It "見送る（Defer）と決まったら、残り物を控えて、確認を出さない" {
        $script:timing = "Defer"
        $processes = @([pscustomobject]@{ Id = 1 })

        decideLeftoverPrompt $processes

        @($script:leftoverPending).Count | Should -Be 1
        $script:shown | Should -Be 0
    }
}
