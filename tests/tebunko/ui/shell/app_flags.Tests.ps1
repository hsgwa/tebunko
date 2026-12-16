# 画面をまたぐ仕事の旗の入れ物（tebunko\ui\shell\app_flags.ps1）と、操作の可否の表（index\index_edit_view.ps1 の getJobGates）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\shell\app_flags.ps1"

    function isIndexing { return $false }   # 偽物（テストごとに Mock で差し替える）
    $script:jobNames = @("Preparing", "IndexStore", "Archive", "Naming", "Moving")

    # 旗を入れ物へ移す前の式の写し（動きを変えていないことを、256 通りで比べるため）。
    #   OtherJobRunning: index_detail.ps1 の updateIndexingButton が［すべて更新］を押せなくした式
    #   IndexingStartAllowed: indexing_tab.ps1 の startIndexing の入口で断った式の否定
    #   Blocker: index_list.ps1 の getCurrentIndexJobBlocker の式（isIndexingOrPreparing = isIndexing -or indexingPreparing）
    function getOldGates {
        param ([bool]$indexBusy, [bool]$archiveBusy, [bool]$indexingPreparing, [bool]$targetsNaming, [bool]$workspaceMoving, [bool]$indexing, [bool]$extraIndexing, [bool]$indexerUnchecked)

        $isIndexingOrPreparing = $indexing -or [bool]$indexingPreparing
        return @{
            OtherJobRunning      = [bool]($indexBusy -or $archiveBusy -or $indexingPreparing -or $targetsNaming -or $workspaceMoving)
            IndexingStartAllowed = -not ($isIndexingOrPreparing -or $targetsNaming)
            Blocker              = (getIndexJobBlocker ($isIndexingOrPreparing -or $extraIndexing) ([bool]$indexBusy) ([bool]$archiveBusy) ([bool]$targetsNaming) ([bool]$workspaceMoving) $indexerUnchecked)
            ReadAllowed          = (testIndexReadAllowed ([bool]$workspaceMoving))
            ContentOperable      = (testMainContentOperable ([bool]$workspaceMoving))
        }
    }
}

Describe "仕事の旗の上げ下げ" -Tag Unit {
    BeforeEach {
        initAppFlagsState
    }

    It "作ったばかりの入れ物では、旗はどれも下りている" {
        foreach ($name in $script:jobNames) {
            testJobFlag $name | Should -BeFalse -Because $name
        }
        (getJobFlags).Keys | Sort-Object | Should -Be ($script:jobNames | Sort-Object)
    }

    It "<name> を上げると、その旗だけが上がり、下ろすと戻る" -TestCases @(
        @{ name = "Preparing" }
        @{ name = "IndexStore" }
        @{ name = "Archive" }
        @{ name = "Naming" }
        @{ name = "Moving" }
    ) {
        param ($name)

        setJobFlag $name $true

        foreach ($other in $script:jobNames) {
            testJobFlag $other | Should -Be ($other -eq $name) -Because $other
        }
        (getJobFlags)[$name] | Should -BeTrue

        setJobFlag $name $false

        testJobFlag $name | Should -BeFalse
    }

    It "getJobFlags は写しを返し、写しを変えても旗は変わらない" {
        $copy = getJobFlags
        $copy.Moving = $true

        testJobFlag "Moving" | Should -BeFalse
    }

    It "知らない名前は、上げ下げも読み取りも投げる（書き間違いを黙って通さない）" {
        { setJobFlag "Movin" $true } | Should -Throw "仕事の旗の名前が不明です: Movin"
        { testJobFlag "indexBusy" } | Should -Throw "仕事の旗の名前が不明です: indexBusy"
        (getJobFlags).ContainsKey("Movin") | Should -BeFalse
    }

    It "getCurrentJobGates は、いまの旗とインデックス作成中か（isIndexing）を集めて getJobGates に渡す" {
        Mock isIndexing { $true }
        setJobFlag "Archive" $true

        $gates = getCurrentJobGates $false $true

        $gates.Blocker | Should -Be "インデックス作成中"
        $gates.OtherJobRunning | Should -BeTrue
        $gates.IndexingStartAllowed | Should -BeFalse
        $gates.Flags.Archive | Should -BeTrue
    }

    It "getCurrentJobGates は、呼ぶたびに今の旗を読む（前の答えを使い回さない）" {
        Mock isIndexing { $false }
        (getCurrentJobGates).Blocker | Should -Be ""

        setJobFlag "Moving" $true

        (getCurrentJobGates).Blocker | Should -Be "ワークスペースの移動中"
        (getCurrentJobGates).ReadAllowed | Should -BeFalse
    }
}

Describe "getJobGates（操作の可否の表）" -Tag Unit {
    It "入力 8 つ（旗 5 つ・作成中・extraIndexing・indexerUnchecked）の 256 通りすべてで、入れ物へ移す前の式と同じ答えを返す" {
        $differences = New-Object System.Collections.Generic.List[string]
        for ($bits = 0; $bits -lt 256; $bits++) {
            $in = @{
                Preparing        = [bool]($bits -band 1)
                IndexStore       = [bool]($bits -band 2)
                Archive          = [bool]($bits -band 4)
                Naming           = [bool]($bits -band 8)
                Moving           = [bool]($bits -band 16)
                Indexing         = [bool]($bits -band 32)
                ExtraIndexing    = [bool]($bits -band 64)
                IndexerUnchecked = [bool]($bits -band 128)
            }
            $jobs = @{ Preparing = $in.Preparing; IndexStore = $in.IndexStore; Archive = $in.Archive; Naming = $in.Naming; Moving = $in.Moving }

            $new = getJobGates $jobs $in.Indexing $in.ExtraIndexing $in.IndexerUnchecked
            $old = getOldGates $in.IndexStore $in.Archive $in.Preparing $in.Naming $in.Moving $in.Indexing $in.ExtraIndexing $in.IndexerUnchecked

            foreach ($key in $old.Keys) {
                if ($new[$key] -isnot [object] -or $new[$key].GetType() -ne $old[$key].GetType() -or $new[$key] -ne $old[$key]) {
                    $differences.Add("bits=${bits} ${key}: 前=$($old[$key]) 後=$($new[$key])")
                }
            }
            if (-not [object]::ReferenceEquals($new.Flags, $jobs)) {
                $differences.Add("bits=${bits} Flags: 受け取った旗をそのまま返していない")
            }
        }

        ($differences -join "、") | Should -Be ""
    }

    It "旗が 1 つも無い（すべて下りている）ときは、何でもしてよい" {
        $gates = getJobGates @{ Preparing = $false; IndexStore = $false; Archive = $false; Naming = $false; Moving = $false } $false

        $gates.Blocker | Should -Be ""
        $gates.ReadAllowed | Should -BeTrue
        $gates.ContentOperable | Should -BeTrue
        $gates.IndexingStartAllowed | Should -BeTrue
        $gates.OtherJobRunning | Should -BeFalse
    }
}

Describe "閉じる状態" -Tag Unit {
    BeforeEach {
        initAppFlagsState
        $script:closed = New-Object System.Collections.Generic.List[string]
        $script:window = [pscustomobject]@{ Dispatcher = [pscustomobject]@{} }
        $script:window | Add-Member ScriptMethod Close { $script:closed.Add("Close:Ready=$((getCloseState).Ready)") }
        # 次の順番に回した閉じる操作は、控えて、テストが流す
        $script:queued = New-Object System.Collections.Generic.List[object]
        $script:window.Dispatcher | Add-Member ScriptMethod BeginInvoke { param ($action) $script:queued.Add($action) }
    }

    It "作ったばかりの入れ物では、閉じる途中でも待ってもいない" {
        $close = getCloseState
        @($close.Waiting, $close.Ready, $close.Killed, $close.AskedDuringIndexJob, $close.AfterIndexJob, $close.Confirming, $close.AfterWorkspaceMove) | Should -Be @($false, $false, $false, $false, $false, $false, $false)
        $close.Deadline | Should -BeNullOrEmpty
        testWindowClosing | Should -BeFalse
    }

    It "setCloseState は知らない名前を投げ、そのときは何も書かない" {
        { setCloseState @{ Ready = $true; Reddy = $true } } | Should -Throw "*Reddy*"
        (getCloseState).Ready | Should -BeFalse
    }

    It "getCloseState は写しを返し、写しを変えても状態は変わらない" {
        $copy = getCloseState
        $copy.Ready = $true
        (getCloseState).Ready | Should -BeFalse
    }

    It "testWindowClosing は、止まるのを待っている間か、待ち終えたあとに真（<label>）" -TestCases @(
        @{ label = "待っている"; changes = @{ Waiting = $true }; expected = $true }
        @{ label = "待ち終えた"; changes = @{ Ready = $true }; expected = $true }
        @{ label = "仕事の終わりを待って閉じるだけ"; changes = @{ AfterIndexJob = $true; AfterWorkspaceMove = $true }; expected = $false }
    ) {
        param ($label, $changes, $expected)
        setCloseState $changes

        testWindowClosing | Should -Be $expected
    }

    It "holdCloseForJob indexStore は、途中で閉じようとした印と、終わったら閉じる印を立てる" {
        holdCloseForJob "indexStore"

        $close = getCloseState
        @($close.AskedDuringIndexJob, $close.AfterIndexJob, $close.AfterWorkspaceMove) | Should -Be @($true, $true, $false)
        testCloseHeld "indexStore" | Should -BeTrue
        testCloseHeld "workspaceMove" | Should -BeFalse
    }

    It "holdCloseForJob workspaceMove は、移し終わったら閉じる印だけを立てる" {
        holdCloseForJob "workspaceMove"

        $close = getCloseState
        @($close.AskedDuringIndexJob, $close.AfterIndexJob, $close.AfterWorkspaceMove) | Should -Be @($false, $false, $true)
    }

    It "知らない種類は、待ちの関数がどれも投げる" {
        { holdCloseForJob "archive" } | Should -Throw "*archive*"
        { testCloseHeld "archive" } | Should -Throw "*archive*"
        { takeCloseHold "archive" } | Should -Throw "*archive*"
    }

    It "takeCloseHold indexStore（<label>）" -TestCases @(
        @{ label = "待っていて確認中でなければ、閉じてよいと返し、両方の印を下ろす"; start = @{ AskedDuringIndexJob = $true; AfterIndexJob = $true }; held = $true; asked = $false; after = $false }
        @{ label = "確認中なら、閉じてよいと返さず、終わったら閉じる印を残す（確認から戻った Closing が決める）"; start = @{ AskedDuringIndexJob = $true; AfterIndexJob = $true; Confirming = $true }; held = $false; asked = $false; after = $true }
        @{ label = "待っていなければ閉じない（途中で閉じようとした印は下ろす）"; start = @{ AskedDuringIndexJob = $true }; held = $false; asked = $false; after = $false }
        @{ label = "何も立っていなければ何もしない"; start = @{}; held = $false; asked = $false; after = $false }
    ) {
        param ($label, $start, $held, $asked, $after)
        setCloseState $start

        takeCloseHold "indexStore" | Should -Be $held

        $close = getCloseState
        $close.AskedDuringIndexJob | Should -Be $asked
        $close.AfterIndexJob | Should -Be $after
    }

    It "takeCloseHold workspaceMove は、移し終わったら閉じる印を読んで下ろす（<held>）" -TestCases @(
        @{ held = $true }
        @{ held = $false }
    ) {
        param ($held)
        setCloseState @{ AfterWorkspaceMove = $held }

        takeCloseHold "workspaceMove" | Should -Be $held

        (getCloseState).AfterWorkspaceMove | Should -BeFalse
    }

    It "requestWindowClose -Now は、その場で閉じる（Ready は変えない）" {
        setCloseState @{ Ready = $true }

        requestWindowClose -Now

        @($script:closed) | Should -Be @("Close:Ready=True")
        $script:queued.Count | Should -Be 0
    }

    It "requestWindowClose -Ready は、先に Ready を立て、次の順番で 1 回だけ閉じる" {
        requestWindowClose -Ready

        (getCloseState).Ready | Should -BeTrue
        $script:closed.Count | Should -Be 0
        $script:queued.Count | Should -Be 1
        $script:queued[0].Invoke()
        @($script:closed) | Should -Be @("Close:Ready=True")
    }

    It "requestWindowClose（スイッチ無し）は、Ready を立てずに、次の順番で 1 回だけ閉じる（Closing がふつうの道を通る）" {
        requestWindowClose

        $script:queued.Count | Should -Be 1
        $script:queued[0].Invoke()
        @($script:closed) | Should -Be @("Close:Ready=False")
    }
}
