# make_testdata.ps1・make_xlsx_answers.ps1 が使う、Office のユーザー名を test にする・元に戻す関数。
#
# Office の作成者名・最終更新者は、Office に Microsoft アカウントでサインインしているとその表示名になり、
# Application.UserName を変えても効かない。そこで作る間だけ、レジストリの UserInfo のキーに
# 「サインインに関係なく常にこの値を使う」（UseLocal）を入れ、ユーザー名・頭文字を test にする。
# 読み取りパスワード付きのファイルは暗号化されていて、後から scrub_personal.ps1 で取り除けないため。
#
# 元の値は書き換える前に控えのファイル（JSON）に書く。途中で強制終了しても、次の実行の始め
# （setTestOfficeUser）で控えから戻してから始める。控えから戻したら控えのファイルを消す。
# 控えが空・壊れている・形が違うときや、戻すのに失敗したときは、控えを消さずに例外にする。
# キーのパスと控えのファイルは引数で渡す（テストでは本物の HKCU のキーに触れないため）。

$officeUserValueNames = @("UseLocal", "UserName", "UserInitials")

function officeUserRestoreError {
    # 控えから戻せないときの例外の文言（控えのパスと、README の手で戻す手順への案内を添える）
    param (
        [string]$backupPath,
        [string]$reason
    )

    return "控えのファイル（$backupPath）から Office のユーザー名を戻せません。tests\testdata\README.md の「生成」にある手で戻す手順で戻し、控えのファイルを消してください。（$reason）"
}

function readOfficeUserBackup {
    # 控えのファイルを読み、setTestOfficeUser が書いた形か確かめて返す。
    # 読めない・空・形が違うときは、元の値を消してしまわないよう、控えを残したまま例外にする
    # （Windows PowerShell 5.1 の ConvertFrom-Json は、空の文字列に例外を出さず $null を返す）
    param (
        [string]$backupPath
    )

    try {
        $backup = [System.IO.File]::ReadAllText($backupPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json -ErrorAction Stop
    } catch {
        throw (officeUserRestoreError $backupPath "読めない: $($_.Exception.Message)")
    }
    $valid = ($backup -is [System.Management.Automation.PSCustomObject]) -and
        ($backup.KeyExisted -is [bool]) -and
        ($backup.Values -is [System.Management.Automation.PSCustomObject])
    if ($valid) {
        foreach ($name in $officeUserValueNames) {
            $item = $backup.Values.$name
            if (-not ($item -is [System.Management.Automation.PSCustomObject] -and $item.Exists -is [bool])) {
                $valid = $false
            } elseif ($item.Exists -and $null -eq $item.Value) {
                # 元にあった値なのに中身が無い（書き戻すと空の値になってしまう）
                $valid = $false
            }
        }
    }
    if (-not $valid) {
        throw (officeUserRestoreError $backupPath "中身が空か、形が違う")
    }
    return $backup
}

function restoreOfficeUser {
    # 控えのファイルがあれば、その値でキーを元に戻して控えを消す。戻したら $true、控えが無ければ $false。
    # 戻すのに失敗したら、控えを消さずに例外にする（呼び出し側の $ErrorActionPreference に頼らない）
    param (
        [string]$keyPath,
        [string]$backupPath
    )

    if (![System.IO.File]::Exists($backupPath)) {
        return $false
    }
    $backup = readOfficeUserBackup $backupPath
    if (Test-Path -LiteralPath $keyPath) {
        try {
            foreach ($name in $officeUserValueNames) {
                $item = $backup.Values.$name
                if (-not $item.Exists) {
                    $props = Get-ItemProperty -LiteralPath $keyPath -ErrorAction Stop
                    if ($null -ne $props.PSObject.Properties[$name]) {
                        Remove-ItemProperty -LiteralPath $keyPath -Name $name -ErrorAction Stop
                    }
                } elseif ($name -eq "UseLocal") {
                    Set-ItemProperty -LiteralPath $keyPath -Name $name -Value ([int]$item.Value) -Type DWord -ErrorAction Stop
                } else {
                    Set-ItemProperty -LiteralPath $keyPath -Name $name -Value ([string]$item.Value) -Type String -ErrorAction Stop
                }
            }
            # 元はキーが無かったときは、作ったキーを消す（ほかの値が足されていれば残す）
            if (-not $backup.KeyExisted) {
                $key = Get-Item -LiteralPath $keyPath -ErrorAction Stop
                if ($key.ValueCount -eq 0 -and $key.SubKeyCount -eq 0) {
                    Remove-Item -LiteralPath $keyPath -ErrorAction Stop
                }
            }
        } catch {
            throw (officeUserRestoreError $backupPath "レジストリに書き戻せない: $($_.Exception.Message)")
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
        New-Item -Path $keyPath -Force -ErrorAction Stop | Out-Null
    }
    $props = Get-ItemProperty -LiteralPath $keyPath -ErrorAction Stop
    $values = [ordered]@{}
    foreach ($name in $officeUserValueNames) {
        $property = $props.PSObject.Properties[$name]
        $values[$name] = [ordered]@{
            Exists = $null -ne $property
            Value  = if ($null -ne $property) { $property.Value } else { $null }
        }
    }
    $json = ([ordered]@{ KeyExisted = $keyExisted; Values = $values } | ConvertTo-Json -Depth 4)
    # 一時ファイルに書き終えてから控えの名前にする（書く途中で止まっても、空や途中までの控えを残さない）
    $tempPath = "$backupPath.tmp"
    [System.IO.File]::WriteAllText($tempPath, $json, (New-Object System.Text.UTF8Encoding($false)))
    [System.IO.File]::Move($tempPath, $backupPath)

    Set-ItemProperty -LiteralPath $keyPath -Name "UseLocal" -Value 1 -Type DWord -ErrorAction Stop
    Set-ItemProperty -LiteralPath $keyPath -Name "UserName" -Value "test" -Type String -ErrorAction Stop
    Set-ItemProperty -LiteralPath $keyPath -Name "UserInitials" -Value "test" -Type String -ErrorAction Stop
}
