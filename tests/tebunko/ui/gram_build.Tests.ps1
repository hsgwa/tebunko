# gram 索引を作る裏の仕事の画面の側（tebunko\ui\gram_build.ps1）のテスト。
# 裏の列・タイマーは偽物にし、仕事は出さずに依頼を取っておく（テストが finishGramBuild を呼んで、終わったことにする）。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"
    initAppFlagsState   # 仕事の旗の入れ物（どれも下りた状態）

    $fake = @{ Jobs = (New-Object System.Collections.Generic.List[object]); Errors = (New-Object System.Collections.Generic.List[object]); Indexing = $false }
    function isIndexingOrPreparing { return $fake.Indexing }
    # 画面の共通部品（shared/ui/shell.ps1）の代わり。終わった仕事を受け取る
    function pollBackgroundQueue { param ($queue) return $queue.Poll() }
    function writeErrorLog {
        param ([string]$context, $record, [string[]]$lines = @(), [string]$kind = "エラー")
        $fake.Errors.Add(@{ Context = $context; Lines = $lines; Kind = $kind })
    }

    . "${scriptsDir}\tebunko\ui\gram_build_view.ps1"
    . "${scriptsDir}\tebunko\ui\gram_build.ps1"

    function script:newFakeQueue {
        # Poll が返す数・Abandon を呼んだかを持つ偽物の列
        $queue = [pscustomobject]@{ Pending = 0; Abandoned = $false }
        $queue | Add-Member -MemberType ScriptMethod -Name Poll -Value { return $this.Pending }
        $queue | Add-Member -MemberType ScriptMethod -Name Abandon -Value { $this.Abandoned = $true }
        return $queue
    }

    function script:newFakeTimer {
        $timer = [pscustomobject]@{ Running = $false }
        $timer | Add-Member -MemberType ScriptMethod -Name Start -Value { $this.Running = $true }
        $timer | Add-Member -MemberType ScriptMethod -Name Stop -Value { $this.Running = $false }
        return $timer
    }
}

Describe "requestGramBuild・finishGramBuild" -Tag Unit {
    BeforeEach {
        $fake.Jobs.Clear()
        $fake.Errors.Clear()
        $fake.Indexing = $false
        setJobFlag "Moving" $false
        $script:workspace = [pscustomobject]@{ Dir = "C:\Users\test\tebunko_ws" }
        $script:gramBuild = @{ Queue = (newFakeQueue); Signal = $null; Running = $false; Pending = $null; FinishedAt = $null; Timer = (newFakeTimer) }
        Mock postGramBuildJob { $fake.Jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments }) }
        Mock getWorkspaceJobQueue { "default" }
    }

    It "動いていなければ、ワークスペースの場所・止める印・目録だけを見るか（<reason> → <missingOnly>）を渡して始める" -TestCases @(
        @{ reason = "open"; missingOnly = $true }
        @{ reason = "import"; missingOnly = $false }
        @{ reason = "indexing"; missingOnly = $false }
    ) {
        requestGramBuild $reason
        $fake.Jobs.Count | Should -Be 1
        $fake.Jobs[0].Arguments[0] | Should -Be "C:\Users\test\tebunko_ws"
        $fake.Jobs[0].Arguments[1].Stop | Should -BeFalse
        $fake.Jobs[0].Arguments[2] | Should -Be $missingOnly
        $script:gramBuild.Running | Should -BeTrue
        $fake.Jobs[0].ScriptBlock.ToString() | Should -Match "invokeGramBuild"
    }

    It "動いている間に頼まれたら、終わった後にもう 1 回始める（全部を合わせる時機を優先する）" {
        requestGramBuild "open"
        requestGramBuild "import"
        requestGramBuild "open"
        $fake.Jobs.Count | Should -Be 1
        $script:gramBuild.Pending | Should -Be "import"
        finishGramBuild @(@{ Built = $true; Failed = @() }) ""
        $fake.Jobs.Count | Should -Be 2
        $fake.Jobs[1].Arguments[2] | Should -BeFalse
        $script:gramBuild.Pending | Should -BeNullOrEmpty
        $script:gramBuild.Running | Should -BeTrue
    }

    It "検索で分かった古さは、終えた直後なら作り直さない" {
        requestGramBuild "open"
        finishGramBuild @(@{ Built = $true; Failed = @() }) ""
        requestGramBuild "stale"
        $fake.Jobs.Count | Should -Be 1
        $script:gramBuild.Running | Should -BeFalse
    }

    It "<label>は始めない" -TestCases @(
        @{ label = "ネットワークのワークスペース"; queue = "network"; indexing = $false; moving = $false }
        @{ label = "インデックス作成中"; queue = "default"; indexing = $true; moving = $false }
        @{ label = "ワークスペースを移している間"; queue = "default"; indexing = $false; moving = $true }
    ) {
        Mock getWorkspaceJobQueue { $queue }
        $fake.Indexing = $indexing
        setJobFlag "Moving" $moving
        requestGramBuild "import"
        $fake.Jobs.Count | Should -Be 0
        $script:gramBuild.Running | Should -BeFalse
    }

    It "作れなかったインデックスは、画面エラーの記録に [裏の仕事] で残す。例外は裏の仕事の列が残すので、ここでは書かない" {
        requestGramBuild "open"
        finishGramBuild @(@{ Built = $true; Failed = @(@{ Name = "営業"; Reason = "壊れています" }) }) ""
        $fake.Errors.Count | Should -Be 1
        $fake.Errors[0].Lines | Should -Be @("gram 索引を作れませんでした（営業。次の機会に作り直します）: 壊れています")
        $fake.Errors[0].Kind | Should -Be "裏の仕事"
        finishGramBuild $null "読めません"
        $fake.Errors.Count | Should -Be 1
        $script:gramBuild.Running | Should -BeFalse
    }
}

Describe "stopGramBuild・closeGramBuild・pollGramBuild" -Tag Unit {
    BeforeEach {
        $fake.Jobs.Clear()
        setJobFlag "Moving" $false
        $script:workspace = [pscustomobject]@{ Dir = "C:\Users\test\tebunko_ws" }
        $script:gramBuild = @{ Queue = (newFakeQueue); Signal = $null; Running = $false; Pending = $null; FinishedAt = $null; Timer = (newFakeTimer) }
        Mock postGramBuildJob { $fake.Jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments }) }
        Mock getWorkspaceJobQueue { "default" }
    }

    It "止めると、動いている仕事の印が立ち、頼まれていた次の仕事も取りやめる" {
        requestGramBuild "open"
        requestGramBuild "import"
        $signal = $fake.Jobs[0].Arguments[1]
        stopGramBuild | Should -Be "import" -Because "止めたものの時機を返す（全部を合わせる時機を優先する）"
        $signal.Stop | Should -BeTrue
        $script:gramBuild.Pending | Should -BeNullOrEmpty
        finishGramBuild @(@{ Built = $true; Stopped = $true; Failed = @() }) ""
        $fake.Jobs.Count | Should -Be 1
    }

    It "止めたとき、動いている仕事の時機を返す。何も動いていなければ `$null" {
        stopGramBuild | Should -BeNullOrEmpty
        requestGramBuild "open"
        stopGramBuild | Should -Be "open"
        finishGramBuild @(@{ Built = $true; Stopped = $true; Failed = @() }) ""
        stopGramBuild | Should -BeNullOrEmpty -Because "終わった仕事は頼み直さない"
    }

    It "閉じると、印を立て、列を待たずに片付け、タイマーを止める" {
        requestGramBuild "open"
        $script:gramBuild.Timer.Start()
        closeGramBuild
        $fake.Jobs[0].Arguments[1].Stop | Should -BeTrue
        $script:gramBuild.Queue.Abandoned | Should -BeTrue
        $script:gramBuild.Timer.Running | Should -BeFalse
    }

    It "一度も始めていなければ、止める・閉じるは何もしない" {
        $script:gramBuild = @{ Queue = $null; Signal = $null; Running = $false; Pending = $null; FinishedAt = $null; Timer = $null }
        { stopGramBuild; closeGramBuild; pollGramBuild } | Should -Not -Throw
    }

    It "受け取りのタイマーは、列に仕事が残っていれば動かし続け、無くなれば止める" {
        $script:gramBuild.Timer.Start()
        $script:gramBuild.Queue.Pending = 1
        pollGramBuild
        $script:gramBuild.Timer.Running | Should -BeTrue
        $script:gramBuild.Queue.Pending = 0
        pollGramBuild
        $script:gramBuild.Timer.Running | Should -BeFalse
    }
}
