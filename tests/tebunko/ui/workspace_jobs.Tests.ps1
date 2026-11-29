# 起動と切り替えで使うワークスペースの調べ（tebunko\ui\workspace_jobs.ps1）のテスト。
# 画面と裏の列は偽物にする。ネットワークの場所は、実在しない UNC のパスで表す（調べる関数は Mock にして、触れないことも確かめる）。
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    $fake = @{ Statuses = (New-Object System.Collections.Generic.List[string]); Jobs = (New-Object System.Collections.Generic.List[object]) }
    function setStatus {
        param ([string]$text)
        $fake.Statuses.Add($text)
    }
    function startJob {
        # 裏の列には出さず、依頼を取っておく（テストが onDone を呼んで、終わったことにする）
        param ([scriptblock]$scriptBlock, [object[]]$arguments, [scriptblock]$onDone, [string]$queue = "default")
        $fake.Jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments; OnDone = $onDone; Queue = $queue })
    }

    . "${scriptsDir}\tebunko\ui\workspace_jobs.ps1"
}

Describe "testStartupIndexExists" -Tag Unit {
    It "ネットワークの場所は、場所に触れずに真を返す（［検索］を開く）" {
        Mock testIndexExists { throw "届かない場所を調べた" }

        testStartupIndexExists "\\fileserver\共有\tebunko_ws" | Should -Be $true
        Should -Invoke testIndexExists -Times 0
    }

    It "ローカルの場所は、testIndexExists の結果を返す" {
        Mock testIndexExists { $false }

        testStartupIndexExists "C:\Users\test\tebunko_ws" | Should -Be $false
        Should -Invoke testIndexExists -Times 1
    }
}

Describe "refreshLegacyIndexMessage" -Tag Unit {
    BeforeEach {
        $fake.Statuses.Clear()
        $fake.Jobs.Clear()
        $script:workspaceBlock = ""
        $script:legacyIndexMessage = ""
    }

    It "<kind>の場所は、場所に触れず、裏の列（<queue>）に出す" -TestCases @(
        @{ kind = "ローカル"; dir = "C:\Users\test\tebunko_ws"; queue = "default" }
        @{ kind = "ネットワーク"; dir = "\\fileserver\共有\tebunko_ws"; queue = "network" }
    ) {
        param ($kind, $dir, $queue)
        $script:workspace = [pscustomobject]@{ Dir = $dir }
        Mock getLegacyIndexState { throw "画面の流れで調べた" }

        refreshLegacyIndexMessage

        Should -Invoke getLegacyIndexState -Times 0
        $fake.Jobs.Count | Should -Be 1
        $fake.Jobs[0].Queue | Should -Be $queue
        $script:legacyIndexMessage | Should -Be ""
    }

    It "裏で見つかったら、知らせを覚えてステータスに出す" {
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\tebunko_ws" }
        refreshLegacyIndexMessage

        & $fake.Jobs[0].OnDone @("前の版のインデックスがあります") ""

        $script:legacyIndexMessage | Should -Be "前の版のインデックスがあります"
        $fake.Statuses | Should -Be @("前の版のインデックスがあります")
    }

    It "裏で見つからなければ（空）、ステータスに出さない" {
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\tebunko_ws" }
        refreshLegacyIndexMessage

        & $fake.Jobs[0].OnDone @("") ""

        $fake.Statuses.Count | Should -Be 0
    }

    It "裏の調べが失敗したら、何も出さない" {
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\tebunko_ws" }
        refreshLegacyIndexMessage

        & $fake.Jobs[0].OnDone @() "届きません"

        $script:legacyIndexMessage | Should -Be ""
        $fake.Statuses.Count | Should -Be 0
    }

    It "起動時に別の知らせを出しているときは、ステータスを上書きしない" {
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\tebunko_ws" }
        $script:workspaceBlock = "既定のワークスペースが使えません"
        refreshLegacyIndexMessage

        & $fake.Jobs[0].OnDone @("前の版のインデックスがあります") ""

        $script:legacyIndexMessage | Should -Be "前の版のインデックスがあります"
        $fake.Statuses.Count | Should -Be 0
    }

    It "待っている間に調べ直したら、前の依頼の結果は捨てる" {
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\tebunko_ws" }
        refreshLegacyIndexMessage
        $script:workspace = [pscustomobject]@{ Dir = "\\fileserver\共有\ほか" }
        refreshLegacyIndexMessage

        & $fake.Jobs[0].OnDone @("古い知らせ") ""
        $fake.Statuses.Count | Should -Be 0
        & $fake.Jobs[1].OnDone @("新しい知らせ") ""

        $script:legacyIndexMessage | Should -Be "新しい知らせ"
        $fake.Statuses | Should -Be @("新しい知らせ")
    }
}

Describe "前の版の gram 索引の作り直しの確認（refreshGramMigration・offerGramMigration）" -Tag Unit {
    BeforeAll {
        . "${scriptsDir}\tebunko\ui\indexing_view.ps1"
        # 確認・インデクサの回の開始・ステータスは偽物にする
        function showConfirm { param ($heading, $choices, $hint, $cancelText, $title) $fake.Confirms.Add($heading); return $fake.Answer }
        function startGramRebuild { $fake.Started++ }
        function isIndexingOrPreparing { return [bool]$fake.Busy }
        $fake.Confirms = New-Object System.Collections.Generic.List[string]
    }

    BeforeEach {
        $fake.Statuses.Clear(); $fake.Jobs.Clear(); $fake.Confirms.Clear()
        $fake.Started = 0; $fake.Busy = $false; $fake.Answer = "start"
        $script:gramMigrationAsked = $false
        $script:workspaceBlock = ""
        $script:workspace = [pscustomobject]@{ Dir = "C:\Users\test\tebunko_ws"; IndexDir = "C:\Users\test\tebunko_ws\store\content"; GramDir = "C:\Users\test\tebunko_ws\store\gram" }
    }

    It "探すのは裏の列。見つかった名前で確認を 1 回だけ出し、［作り直す］ならインデクサの回を始める" {
        refreshGramMigration
        $fake.Jobs.Count | Should -Be 1
        $fake.Confirms.Count | Should -Be 0
        & $fake.Jobs[0].OnDone @("営業") ""
        $fake.Confirms.Count | Should -Be 1
        $fake.Confirms[0] | Should -Be "高速化のためのインデックスを作り直しますか？"
        $fake.Started | Should -Be 1
        # 2 回目の読み直し（前面復帰など）では、探さない
        refreshGramMigration
        $fake.Jobs.Count | Should -Be 1
    }

    It "［あとで］なら始めず、ステータスに知らせる" {
        $fake.Answer = $null
        offerGramMigration @("営業")
        $fake.Started | Should -Be 0
        $fake.Statuses[$fake.Statuses.Count - 1] | Should -BeLike "高速化のためのインデックスは作り直していません。*"
        offerGramMigration @("営業")
        $fake.Confirms.Count | Should -Be 1
    }

    It "対象が無い・探せなかった・更新が動いているときは、確認を出さない" {
        offerGramMigration @()
        $fake.Busy = $true
        offerGramMigration @("営業")
        $fake.Confirms.Count | Should -Be 0
        refreshGramMigration
        $fake.Jobs.Count | Should -Be 0
        $fake.Busy = $false
        refreshGramMigration
        & $fake.Jobs[0].OnDone @() "失敗"
        $fake.Confirms.Count | Should -Be 0
    }
}
