# make_testdata.ps1 が使う、Office のユーザー名を test にする・元に戻す関数。
#
# Office の作成者名・最終更新者は、Office に Microsoft アカウントでサインインしているとその表示名になり、
# Application.UserName を変えても効かない。そこで作る間だけ、レジストリの UserInfo のキーに
# 「サインインに関係なく常にこの値を使う」（UseLocal）を入れ、ユーザー名・頭文字を test にする。
# 読み取りパスワード付きのファイルは暗号化されていて、後から scrub_personal.ps1 で取り除けないため。
#
# 元の値は書き換える前に控えのファイル（JSON）に書く。途中で強制終了しても、次の実行の始め
# （setTestOfficeUser）で控えから戻してから始める。控えから戻したら控えのファイルを消す。
# キーのパスと控えのファイルは引数で渡す（テストでは本物の HKCU のキーに触れないため）。

$officeUserValueNames = @("UseLocal", "UserName", "UserInitials")

function restoreOfficeUser {
    # 控えのファイルがあれば、その値でキーを元に戻して控えを消す。戻したら $true、控えが無ければ $false
    param (
        [string]$keyPath,
        [string]$backupPath
    )

    if (![System.IO.File]::Exists($backupPath)) {
        return $false
    }
    $backup = [System.IO.File]::ReadAllText($backupPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if (Test-Path -LiteralPath $keyPath) {
        foreach ($name in $officeUserValueNames) {
            $item = $backup.Values.$name
            if ($null -eq $item -or -not $item.Exists) {
                Remove-ItemProperty -LiteralPath $keyPath -Name $name -ErrorAction SilentlyContinue
            } elseif ($name -eq "UseLocal") {
                Set-ItemProperty -LiteralPath $keyPath -Name $name -Value ([int]$item.Value) -Type DWord
            } else {
                Set-ItemProperty -LiteralPath $keyPath -Name $name -Value ([string]$item.Value) -Type String
            }
        }
        # 元はキーが無かったときは、作ったキーを消す（ほかの値が足されていれば残す）
        if (-not $backup.KeyExisted) {
            $key = Get-Item -LiteralPath $keyPath
            if ($key.ValueCount -eq 0 -and $key.SubKeyCount -eq 0) {
                Remove-Item -LiteralPath $keyPath
            }
        }
    }
    [System.IO.File]::Delete($backupPath)
    return $true
}

function setTestOfficeUser {
    # 元の値を控えのファイルに書いてから、ユーザー名・頭文字を test にし、UseLocal を入れる
    param (
        [string]$keyPath,
        [string]$backupPath
    )

    # 前の実行が戻さずに終わっていたら（強制終了など）、先にその控えで戻す
    if (restoreOfficeUser $keyPath $backupPath) {
        Write-Host "前の実行で残った Office のユーザー名を、控えから元に戻しました。" -ForegroundColor Yellow
    }

    $keyExisted = Test-Path -LiteralPath $keyPath
    if (!$keyExisted) {
        New-Item -Path $keyPath -Force | Out-Null
    }
    $props = Get-ItemProperty -LiteralPath $keyPath
    $values = [ordered]@{}
    foreach ($name in $officeUserValueNames) {
        $property = $props.PSObject.Properties[$name]
        $values[$name] = [ordered]@{
            Exists = $null -ne $property
            Value  = if ($null -ne $property) { $property.Value } else { $null }
        }
    }
    $json = ([ordered]@{ KeyExisted = $keyExisted; Values = $values } | ConvertTo-Json -Depth 4)
    [System.IO.File]::WriteAllText($backupPath, $json, (New-Object System.Text.UTF8Encoding($false)))

    Set-ItemProperty -LiteralPath $keyPath -Name "UseLocal" -Value 1 -Type DWord
    Set-ItemProperty -LiteralPath $keyPath -Name "UserName" -Value "test" -Type String
    Set-ItemProperty -LiteralPath $keyPath -Name "UserInitials" -Value "test" -Type String
}
