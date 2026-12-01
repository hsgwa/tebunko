# make_testdata.ps1 が使う、Office のユーザー名を test にする・元に戻す関数（office_user.ps1）のテスト。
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
}
