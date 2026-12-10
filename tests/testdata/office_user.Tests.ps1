# make_testdata.ps1・make_xlsx_answers.ps1 が使う、Office のユーザー名を test にする・元に戻す関数（office_user.ps1）のテスト。
# Office は起動しない。本物の Office のキーには触れず、テスト用のキー（HKCU の下の一時のキー）で確かめる。
BeforeAll {
    . "$PSScriptRoot\office_user.ps1"
    $script:rootKey = "HKCU:\Software\tebunko-test-office-user-$([guid]::NewGuid().ToString('N'))"

    function readValues([string]$keyPath) {
        $props = Get-ItemProperty -LiteralPath $keyPath
        $result = @{}
        foreach ($name in @("UseLocal", "UserName", "UserInitials")) {
            $property = $props.PSObject.Properties[$name]
            $result[$name] = if ($null -ne $property) { $property.Value } else { "(無し)" }
        }
        return $result
    }
}

AfterAll {
    if (Test-Path -LiteralPath $script:rootKey) {
        Remove-Item -LiteralPath $script:rootKey -Recurse -Force
    }
}

Describe "office_user.ps1" -Tag Io {
    BeforeEach {
        $script:key = Join-Path $script:rootKey ([guid]::NewGuid().ToString("N"))
        $script:backup = Join-Path $TestDrive "office_user_$([guid]::NewGuid().ToString('N')).json"
    }

    It "test にしてから戻すと、元の値に戻り、控えのファイルが消える" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String
        Set-ItemProperty -LiteralPath $key -Name "UserInitials" -Value "YT" -Type String
        Set-ItemProperty -LiteralPath $key -Name "UseLocal" -Value 0 -Type DWord

        setTestOfficeUser $key $backup
        $during = readValues $key
        $during.UserName | Should -Be "test"
        $during.UserInitials | Should -Be "test"
        $during.UseLocal | Should -Be 1
        $backup | Should -Exist

        restoreOfficeUser $key $backup | Should -BeTrue
        $after = readValues $key
        $after.UserName | Should -Be "山田 太郎"
        $after.UserInitials | Should -Be "YT"
        $after.UseLocal | Should -Be 0
        (Get-ItemProperty -LiteralPath $key).PSObject.Properties["UseLocal"].TypeNameOfValue | Should -Be "System.Int32"
        $backup | Should -Not -Exist
    }

    It "元に無かった値は、戻すと消える" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String

        setTestOfficeUser $key $backup
        restoreOfficeUser $key $backup | Should -BeTrue

        $after = readValues $key
        $after.UserName | Should -Be "山田 太郎"
        $after.UserInitials | Should -Be "(無し)"
        $after.UseLocal | Should -Be "(無し)"
    }

    It "元にキーが無かったときは、戻すと作ったキーを消す" {
        setTestOfficeUser $key $backup
        Test-Path -LiteralPath $key | Should -BeTrue

        restoreOfficeUser $key $backup | Should -BeTrue
        Test-Path -LiteralPath $key | Should -BeFalse
    }

    It "途中で例外が起きても、finally で元の値に戻る" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String

        {
            try {
                setTestOfficeUser $key $backup
                throw "作成の途中の失敗"
            } finally {
                try {
                    throw "アプリを閉じるときの失敗"
                } finally {
                    [void](restoreOfficeUser $key $backup)
                }
            }
        } | Should -Throw

        (readValues $key).UserName | Should -Be "山田 太郎"
        (readValues $key).UseLocal | Should -Be "(無し)"
        $backup | Should -Not -Exist
    }

    It "前の実行が戻さずに終わっていたら、次の setTestOfficeUser が先に控えから戻し、最後に元の値へ戻る" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String

        # 強制終了をまねる（戻さずに終わる）
        setTestOfficeUser $key $backup
        (readValues $key).UserName | Should -Be "test"

        # 次の実行。控えから戻してから test にするので、控えには test ではなく元の値が入る
        setTestOfficeUser $key $backup 6>$null
        (readValues $key).UserName | Should -Be "test"
        restoreOfficeUser $key $backup | Should -BeTrue

        (readValues $key).UserName | Should -Be "山田 太郎"
        (readValues $key).UseLocal | Should -Be "(無し)"
    }

    It "控えのファイルが無ければ、何もせずに `$false を返す" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String

        restoreOfficeUser $key $backup | Should -BeFalse
        (readValues $key).UserName | Should -Be "山田 太郎"
    }

    It "控えのファイルが <name> なら、値を消さず控えも残し、控えのパスと README を添えて例外にする" -TestCases @(
        @{ name = "空（0 バイト）"; content = "" }
        @{ name = "空白だけ"; content = "  `r`n" }
        @{ name = "壊れた JSON"; content = '{"KeyExisted": tr' }
        @{ name = "空のオブジェクト"; content = "{}" }
        @{ name = "配列"; content = "[]" }
        @{ name = "文字列"; content = '"abc"' }
        @{ name = "Values が無い"; content = '{"KeyExisted": true}' }
        @{ name = "Values の値が足りない"; content = '{"KeyExisted": true, "Values": {"UseLocal": {"Exists": false, "Value": null}}}' }
        @{ name = "Exists が真偽でない"; content = '{"KeyExisted": true, "Values": {"UseLocal": {"Exists": "x"}, "UserName": {"Exists": false}, "UserInitials": {"Exists": false}}}' }
        @{ name = "Exists が真なのに Value が null"; content = '{"KeyExisted": true, "Values": {"UseLocal": {"Exists": false, "Value": null}, "UserName": {"Exists": true, "Value": null}, "UserInitials": {"Exists": false, "Value": null}}}' }
    ) {
        param ($name, $content)

        New-Item -Path $key -Force | Out-Null
        setTestOfficeUser $key $backup
        [System.IO.File]::WriteAllText($backup, $content, (New-Object System.Text.UTF8Encoding($false)))

        $message = $null
        try {
            [void](restoreOfficeUser $key $backup)
        } catch {
            $message = $_.Exception.Message
        }
        $message | Should -BeLike "*README*"
        $message.Contains($backup) | Should -BeTrue
        $after = readValues $key
        $after.UserName | Should -Be "test"
        $after.UserInitials | Should -Be "test"
        $after.UseLocal | Should -Be 1
        $backup | Should -Exist
        [System.IO.File]::ReadAllText($backup) | Should -Be $content

        # 次の実行の始めでも同じく止まり、控えを上書きしない
        { setTestOfficeUser $key $backup } | Should -Throw "*README*"
        [System.IO.File]::ReadAllText($backup) | Should -Be $content
    }

    It "<command> が失敗したら、呼び出し側の ErrorActionPreference が Continue でも、控えを消さずに例外にし、直ってから戻すと元の値に戻る" -TestCases @(
        @{ command = "Set-ItemProperty"; original = "山田 太郎"; expected = "山田 太郎" }
        @{ command = "Remove-ItemProperty"; original = $null; expected = "(無し)" }
    ) {
        param ($command, $original, $expected)

        New-Item -Path $key -Force | Out-Null
        if ($null -ne $original) {
            Set-ItemProperty -LiteralPath $key -Name "UserName" -Value $original -Type String
        }
        setTestOfficeUser $key $backup
        # $script:registryFails が真の間だけ失敗させ、偽なら本物のコマンドを呼ぶ
        # （Mock の後は名前で呼ぶと Mock に戻るため、本物のコマンドの情報を先に取っておく）
        $script:realCommand = Get-Command $command -CommandType Cmdlet
        $script:registryFails = $true
        Mock $command {
            if ($script:registryFails) {
                Write-Error "レジストリに書けない"
            } elseif ($script:realCommand.Name -eq "Set-ItemProperty") {
                & $script:realCommand -LiteralPath $LiteralPath -Name $Name -Value $Value -Type $Type -ErrorAction Stop
            } else {
                & $script:realCommand -LiteralPath $LiteralPath -Name $Name -ErrorAction Stop
            }
        }

        $ErrorActionPreference = "Continue"
        $message = $null
        try {
            [void](restoreOfficeUser $key $backup)
        } catch {
            $message = $_.Exception.Message
        }
        $message | Should -BeLike "*レジストリに書けない*"
        $message | Should -BeLike "*README*"
        $message.Contains($backup) | Should -BeTrue
        $backup | Should -Exist

        # 失敗が直ってから戻し直すと、元の値に戻り、控えが消える
        $script:registryFails = $false
        restoreOfficeUser $key $backup | Should -BeTrue
        $after = readValues $key
        $after.UserName | Should -Be $expected
        $after.UserInitials | Should -Be "(無し)"
        $after.UseLocal | Should -Be "(無し)"
        $backup | Should -Not -Exist
    }

    It "控えは一時ファイルを経て書き、一時ファイルを残さない。古い一時ファイルが残っていても次の実行は通る" {
        New-Item -Path $key -Force | Out-Null
        Set-ItemProperty -LiteralPath $key -Name "UserName" -Value "山田 太郎" -Type String
        $tempPath = "$backup.tmp"

        setTestOfficeUser $key $backup
        $backup | Should -Exist
        $tempPath | Should -Not -Exist
        restoreOfficeUser $key $backup | Should -BeTrue

        # 前の実行が一時ファイルを書く途中で止まった（控えの名前にはなっていない）
        [System.IO.File]::WriteAllText($tempPath, '{"KeyExisted": tr', (New-Object System.Text.UTF8Encoding($false)))
        setTestOfficeUser $key $backup
        $tempPath | Should -Not -Exist
        (readValues $key).UserName | Should -Be "test"
        restoreOfficeUser $key $backup | Should -BeTrue
        (readValues $key).UserName | Should -Be "山田 太郎"
    }
}

Describe "Office のユーザー名を変えるのは office_user.ps1 だけ" -Tag Unit {
    It "試験データを作るスクリプトが Application.UserName に直に代入しない（代入するとレジストリに残り、作った人の PC の Office のユーザー名が戻らない）" {
        $scripts = @(Get-ChildItem -LiteralPath $PSScriptRoot -Filter *.ps1 | Where-Object { $_.Name -notlike "*.Tests.ps1" -and $_.Name -ne "office_user.ps1" })
        $scripts.Count | Should -BeGreaterThan 0
        $found = @(foreach ($script in $scripts) {
                foreach ($match in @(Select-String -LiteralPath $script.FullName -Pattern '\.UserName\s*=' -Encoding UTF8)) {
                    "$($script.Name):$($match.LineNumber)"
                }
            })
        $found | Should -Be @()
    }
}
