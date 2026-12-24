# 設定の保存を裏のスレッドで行う部品（tebunko\ui\shell\setting_saver.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\shell\setting_saver.ps1"

    function startJob {
        # 裏の列には出さず、依頼を取っておく（テストが runJob で流して、終わったことにする）
        param ([scriptblock]$scriptBlock, [object[]]$arguments, [scriptblock]$onDone, [string]$queue = "default")
        $script:jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments; OnDone = $onDone; Queue = $queue })
    }
    function runJob {
        param ([int]$index)
        $job = $script:jobs[$index]
        $jobArguments = $job.Arguments
        $errorText = ""
        try { & $job.ScriptBlock @jobArguments } catch { $errorText = $_.Exception.Message }
        & $job.OnDone @() $errorText
    }
    function setStatus { param ([string]$text) $script:statuses.Add($text) }
    function reportBackgroundFailure { param ($context, $record) $script:failures.Add("$context : $($record.Exception.Message)") }
    function saveTestValue {
        param ([object[]]$values, [string]$path)
        if ($script:failSave) { throw "書けない" }
        $script:saved.Add($values -join ",")
    }
    function requestSave {
        param ([string]$name, [object[]]$values)
        saveSettingLater $name "saveTestValue" @($values, $settingsPath) $settingsPath "保存できなかった：$name"
    }
}

Describe "saveSettingLater・completeSettingSaves" -Tag Unit {
    BeforeEach {
        $settingsPath = "$TestDrive\setting.config"
        $script:jobs = New-Object System.Collections.Generic.List[object]
        $script:statuses = New-Object System.Collections.Generic.List[string]
        $script:failures = New-Object System.Collections.Generic.List[string]
        $script:saved = New-Object System.Collections.Generic.List[string]
        $script:failSave = $false
        initSettingSaverState
    }

    It "頼んだだけでは書かず、裏の仕事が書く" {
        requestSave "a" @("1", "2")
        $script:saved.Count | Should -Be 0

        runJob 0

        ($script:saved -join "|") | Should -Be "1,2"
        completeSettingSaves
        $script:saved.Count | Should -Be 1 -Because "書き終えた保存は、書き切りの対象に残らない"
    }

    It "続けて頼むと、始まる順が入れ替わっても、最後の 1 件だけが書く" {
        requestSave "a" @("古い")
        requestSave "a" @("新しい")

        runJob 1
        runJob 0

        ($script:saved -join "|") | Should -Be "新しい"
    }

    It "名前の違う保存は、互いに打ち消さない" {
        requestSave "a" @("1")
        requestSave "b" @("2")

        runJob 0
        runJob 1

        ($script:saved -join "|") | Should -Be "1|2"
    }

    It "書き切った後に裏の仕事が始まっても、もう書かない" {
        requestSave "a" @("1")

        completeSettingSaves
        ($script:saved -join "|") | Should -Be "1"
        runJob 0

        $script:saved.Count | Should -Be 1
    }

    It "裏で保存できなければ、渡された文をステータスに出す" {
        requestSave "a" @("1")
        $script:failSave = $true

        runJob 0

        ($script:statuses -join "|") | Should -Be "保存できなかった：a"
    }

    It "後の保存に替わった仕事の失敗は、知らせない" {
        requestSave "a" @("1")
        requestSave "a" @("2")

        & $script:jobs[0].OnDone @() "排他の待ちが時間切れ"

        $script:statuses.Count | Should -Be 0
    }

    It "書き切りで保存できなくても例外にせず、記録とステータスに出して残りを書く" {
        requestSave "a" @("1")
        $script:failSave = $true

        { completeSettingSaves } | Should -Not -Throw

        ($script:statuses -join "|") | Should -Be "保存できなかった：a"
        ($script:failures -join "|") | Should -Be "設定の保存 : 書けない"
    }

    It "ネットワークの設定ファイルは、専用の列に頼む" {
        Mock getWorkspaceJobQueue { "network" }
        requestSave "a" @("1")
        $script:jobs[0].Queue | Should -Be "network"
    }
}

Describe "検索対象の除外を、本物の裏のスレッドで保存する" -Tag Io {
    It "別のランスペースの関数で書き、番号の古い仕事は書かない" {
        $settingsPath = "$TestDrive\real.config"
        initSettingSaverState
        $script:realQueue = [BackgroundQueue]::new(1, (getPartLoad lib), $Host)
        Mock startJob { $script:realQueue.Post($scriptBlock.ToString(), $arguments, $onDone) }
        try {
            foreach ($folder in @("C:\ws\営業", "C:\ws\総務")) {
                saveSettingLater "searchExcludes" "replaceSearchExcludesUnder" @(@([pscustomobject]@{ Path = $folder; Subfolders = $true }), [string[]]@("C:\ws\営業", "C:\ws\総務"), $settingsPath) $settingsPath "失敗"
            }
            $errors = New-Object System.Collections.Generic.List[string]
            $limit = [DateTime]::Now.AddSeconds(60)
            while ($script:realQueue.Poll({ param ($record) $errors.Add("$record") }, { param ($record, $source) $errors.Add("$record") }) -gt 0 -and [DateTime]::Now -lt $limit) {
                Start-Sleep -Milliseconds 20
            }
            ($errors -join "|") | Should -Be ""
        } finally {
            $script:realQueue.Close()
        }
        (@(readSearchExcludes $settingsPath | ForEach-Object { $_.Path }) -join "|") | Should -Be "C:\ws\総務"
        $script:settingSavesPending.Count | Should -Be 0
    }
}
