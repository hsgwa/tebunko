# 制限のある環境（AppLocker・WDAC）で、C# の部品（DLL）の読み込みと倒れ方を確かめる（.github\workflows\restricted.yml の 1 場面）。
# GitHub Actions の Windows の実行機の上だけで動かす。PC の方針を書き換えて戻さない（実行機はジョブごとに使い捨てなので、後片付けはしない）。
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\tools\restricted_run.ps1 -Scenario dll-blocked -Out .\work\restricted
#
# 流れ:
#   1. リポジトリを <Base>\tool に写し（.git・work・.claude は除く）、DLL をビルドする（方針を入れる前）
#   2. 方針を入れる前に、確かめ（tools\restricted_probe.ps1）を 1 回流す（DLL が使えること）
#   3. 方針を入れる（AppLocker は tools\restricted_policy.ps1 の形。WDAC は AllowAll にパスの拒否の規則を 1 つ足す）
#   4. 方針が効いたかを見る（-Command の PowerShell が制限言語モードになるか・許可していない置き場の DLL を rundll32 が読めないか）
#   5. 確かめをもう 1 回流し、場面ごとの見込みと比べる。tebunko.bat の起動も試す
#   6. 結果を <Out>\result.md（ジョブの要約にも足す）と JSON・方針・イベントログに残す。見込みと違えば終了コード 1
# AppLocker の方針は、Set-AppLockerPolicy に加えて MDM の WMI ブリッジ（tools\restricted_mdm.ps1）からも入れる。
# Set-AppLockerPolicy だけでは、実行機で方針が強制されなかったため（変換された方針のファイルが System32\AppLocker にできない）。
# 方針を入れた後の確かめ（4・5）は、新しく作った利用者（restricteduser）が、タスク スケジューラのタスクとして新しいログオンで動かす
# （ふつうの PC の利用者と同じく、方針が入った後に始まったログオンで確かめるため）。
# その利用者の %TEMP% は C:\Users の下で、方針で許していないので、-Command で起動した PowerShell は制限言語モードになる。
# バッチのログオンの権利が要るので Administrators に入れるが、タスクは昇格しない（RunLevel Limited）。AppLocker の規則は Everyone に当てている。
param (
    [Parameter(Mandatory = $true)]
    [ValidateSet("dll-blocked", "script-constrained", "allowed-path", "allowed-hash", "wdac-dll", "wdac-allowed")]
    [string]$Scenario,
    [Parameter(Mandatory = $true)]
    [string]$Out,
    [string]$Base = "C:\restricted"
)

# 手元の PC で動かすと、作った利用者・AppLocker の強制・WDAC の方針が片付けられずに残るので、GitHub Actions の上でだけ動かす
if ($env:GITHUB_ACTIONS -ne "true") {
    throw "このスクリプトは PC の方針を書き換えて戻さないので、GitHub Actions の実行機の上でだけ動かします（.github\workflows\restricted.yml）。"
}

. "$PSScriptRoot\restricted_policy.ps1"

$repo = (Resolve-Path "$PSScriptRoot\..").ProviderPath
[void](New-Item -ItemType Directory -Force -Path $Out)
$Out = (Resolve-Path $Out).ProviderPath
$tool = Join-Path $Base "tool"
$batDir = Join-Path $Base "bat"
$userDir = Join-Path $Base "out"
$controlDir = Join-Path $Base "control"
$dllPath = "$tool\scripts\native\tebunko.core.dll"
$taskUser = "restricteduser"
$isWdac = $Scenario -like "wdac-*"
# WDAC の場面ごとに拒む置き場（AllowAll に足すパスの拒否の規則）
$wdacDeny = @{
    "wdac-dll" = "$tool\scripts\native\*"
    "wdac-allowed" = "$controlDir\*"
}
$taskPassword = ""
$baseLeaf = Split-Path $Base -Leaf
$dllDecision = ""
$lines = New-Object System.Collections.Generic.List[string]
$checks = New-Object System.Collections.Generic.List[object]

function writeLine {
    param ([string]$text)
    # 関数の戻り値に混ざらないよう、出力の流れでなく画面にだけ書く
    [Console]::Out.WriteLine($text)
    $lines.Add($text)
}

function addCheck {
    # 見込みと実際を 1 行に残す。ok が $false のものが 1 つでもあれば終了コード 1
    param ([string]$name, [string]$expected, [string]$actual, [bool]$ok)
    $checks.Add([pscustomobject]@{ Name = $name; Expected = $expected; Actual = $actual; Ok = $ok })
}

function copyTool {
    param ([string]$dest)
    & robocopy.exe $repo $dest /E /XD (Join-Path $repo ".git") (Join-Path $repo "work") (Join-Path $repo ".claude") /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) {
        throw "写せませんでした（robocopy $LASTEXITCODE）: $dest"
    }
    $global:LASTEXITCODE = 0
}

function newTaskUser {
    # 確かめを動かす利用者と、その利用者が結果を書く置き場を作る
    # net user は 15 文字以上の合言葉で確かめを求めて止まる（入力が無いと作らない）ので、14 文字にする
    $script:taskPassword = "Rs4!" + [guid]::NewGuid().ToString("N").Substring(0, 10)
    $created = & net.exe user $taskUser $script:taskPassword /add 2>&1 | Out-String
    if ($LASTEXITCODE -ne 0) {
        throw "確かめの利用者を作れませんでした: $created"
    }
    & net.exe localgroup Administrators $taskUser /add | Out-Null
    [void](New-Item -ItemType Directory -Force -Path $userDir)
    & icacls.exe $userDir /grant "*S-1-1-0:(OI)(CI)M" | Out-Null
}

function invokeAsUser {
    # 1 行のコマンドを、確かめの利用者のタスクとして cmd.exe で動かし、終わるまで（長くても seconds 秒）待って、出力を返す。
    # 終わらないもの（窓を出して待つ rundll32 など）は止める。コマンドの中のパスは、呼ぶ側が引用符で囲む
    param ([string]$name, [string]$commandLine, [int]$seconds = 120)
    $outFile = Join-Path $userDir "$name.txt"
    $taskName = "restricted-$name"
    # cmd /c "..." は最初と最後の引用符だけを外すので、中の引用符はそのまま残る
    $action = New-ScheduledTaskAction -Execute "$env:windir\System32\cmd.exe" -Argument "/c `"$commandLine > `"$outFile`" 2>&1`""
    Register-ScheduledTask -TaskName $taskName -Action $action -User $taskUser -Password $script:taskPassword -RunLevel Limited -Force -ErrorAction Stop | Out-Null
    Start-ScheduledTask -TaskName $taskName -ErrorAction Stop
    # 267009 は動いている・267011 はまだ動いていない（SCHED_S_TASK_RUNNING・SCHED_S_TASK_HAS_NOT_RUN）
    $result = 267011
    for ($i = 0; $i -lt $seconds; $i++) {
        Start-Sleep -Seconds 1
        $result = (Get-ScheduledTaskInfo -TaskName $taskName).LastTaskResult
        if ((Get-ScheduledTask -TaskName $taskName).State -ne "Running" -and $result -notin @(267009, 267011)) {
            break
        }
    }
    if ((Get-ScheduledTask -TaskName $taskName).State -eq "Running") {
        Stop-ScheduledTask -TaskName $taskName
        $result = "止めた（$seconds 秒）"
    }
    $text = ""
    if (Test-Path -LiteralPath $outFile) {
        $text = "$(Get-Content -LiteralPath $outFile -Raw)".Trim()
    }
    return [pscustomobject]@{ Result = "$result"; Output = $text }
}

function invokeProbe {
    # tebunko を置いたフォルダの中の確かめを、確かめの利用者の新しい PowerShell で 1 回流す。
    # -File では起動しない。-Command の PowerShell が制限言語モードのとき、-File は許可したスクリプトでも
    # 「別の言語モードで定義された」として止まるため（tebunko.bat と同じく -Command の & で呼ぶ）
    param ([string]$label)
    $json = Join-Path $Out "probe-$label.json"
    $userJson = Join-Path $userDir "probe-$label.json"
    $run = invokeAsUser "probe-$label" "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command `"& '$tool\tools\restricted_probe.ps1' -Out '$userJson'`""
    $code = $run.Result
    $output = $run.Output
    if (Test-Path -LiteralPath $userJson) {
        Copy-Item -LiteralPath $userJson -Destination $json -Force
    }
    $probe = $null
    if (Test-Path -LiteralPath $json) {
        $probe = Get-Content -LiteralPath $json -Raw -Encoding UTF8 | ConvertFrom-Json
    }
    writeLine "### 確かめ（$label）"
    writeLine ""
    writeLine "終了コード $code"
    writeLine ""
    writeLine '```'
    if ($probe) { writeLine ($probe | ConvertTo-Json) }
    if ($output.Trim()) { writeLine $output.Trim() }
    writeLine '```'
    writeLine ""
    return $probe
}

function getSessionLanguageMode {
    # -Command で起動した PowerShell の言語モード（%TEMP% のスクリプトを許していなければ ConstrainedLanguage）
    param ([string]$name)
    return (invokeAsUser $name 'powershell.exe -NoProfile -Command $ExecutionContext.SessionState.LanguageMode').Output
}

function getEvents {
    # 確かめに使う置き場に当たるイベントだけ（新しい順）
    param ([string]$logName)
    try {
        return @(Get-WinEvent -LogName $logName -MaxEvents 1000 -ErrorAction Stop | Where-Object { $_.Message -match [regex]::Escape($baseLeaf) } | ForEach-Object { "$($_.Id) $($_.Message -replace '\s+', ' ')" })
    } catch {
        return @("（読めません: $($_.Exception.Message)）")
    }
}

function invokeControl {
    # 許可していない置き場の DLL（Windows の DLL の写し）を rundll32 で読ませる。方針の DLL の規則が効いていれば、イベント 8004（AppLocker）か
    # 3077（WDAC）が残る。rundll32 は入口が無いと窓を出して待つので、少し待って止める
    [void](invokeAsUser "control" "rundll32.exe `"$controlDir\control.dll`",Nope" 10)
}

function invokeLauncher {
    # tebunko.bat を確かめの利用者で起動し、起動の失敗の記録（startup_error.txt）ができるかを待つ。
    # tebunko.bat は PowerShell を start で起動してすぐ終わるので、タスクは記録より先に終わる
    param ([string]$name, [string]$dir, [int]$seconds)
    $record = Join-Path $dir "startup_error.txt"
    $run = invokeAsUser $name "`"$dir\tebunko.bat`"" 30
    $code = $run.Result
    $output = $run.Output
    $text = ""
    for ($i = 0; $i -lt $seconds; $i++) {
        if (Test-Path -LiteralPath $record) {
            Start-Sleep -Seconds 2
            $text = Get-Content -LiteralPath $record -Raw -Encoding UTF8
            break
        }
        Start-Sleep -Seconds 1
    }
    return [pscustomobject]@{ ExitCode = $code; Output = $output; Record = $text }
}

function testLaunch {
    # tebunko.bat で起動でき、画面が開くか（起動の失敗の記録が無く、画面の PowerShell が 60 秒後も動いている）
    param ([string]$label)
    $bat = invokeLauncher "launch-bat" $tool 60
    $guiProcesses = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -match 'gui\.ps1|TEBUNKO_ROOT' })
    writeLine "### tebunko.bat で起動（$label）"
    writeLine ""
    writeLine '```'
    writeLine "タスクの結果 $($bat.ExitCode)・60 秒後の画面のプロセス $($guiProcesses.Count) 個"
    writeLine $bat.Output
    writeLine "記録:"
    writeLine $bat.Record
    writeLine '```'
    writeLine ""
    addCheck "tebunko.bat で起動できる（起動の失敗の記録が無く、画面のプロセスが動いている）" "記録なし・プロセスあり" "記録 $([bool]$bat.Record)・プロセス $($guiProcesses.Count)" (!$bat.Record -and $guiProcesses.Count -gt 0)
}

function enableAppLocker {
    $hashRule = ""
    if ($Scenario -eq "allowed-hash") {
        $hashRule = getAppLockerHashRule (Get-AppLockerFileInformation -Path $dllPath | New-AppLockerPolicy -RuleType Hash -User Everyone -Xml)
    }
    $policyFile = Join-Path $Out "applocker.xml"
    Set-Content -LiteralPath $policyFile -Value (newAppLockerPolicyXml $Scenario $Base $hashRule) -Encoding UTF8
    Set-AppLockerPolicy -XmlPolicy $policyFile -ErrorAction Stop
    # 方針を強制するのは Application Identity サービス（AppIDSvc）。既定では止まっている
    try {
        Start-Service -Name AppIDSvc -ErrorAction Stop
    } catch {
        writeLine "Start-Service AppIDSvc に失敗: $($_.Exception.Message)。sc.exe で試します"
        & sc.exe config AppIDSvc start= auto | Out-Null
        & sc.exe start AppIDSvc | Out-Null
    }
    # 実行ファイル・DLL の規則を強制するのは AppLocker のフィルタ（applockerfltr）。サービスを起こしただけでは止まったままのことがある。
    # 方針は、グループポリシーの反映でレジストリ（SrpV2）に書かれる
    $steps = @()
    $steps += (& appidtel.exe start 2>&1 | Out-String).Trim()
    $steps += (& sc.exe start applockerfltr 2>&1 | Out-String).Trim()
    $steps += (& gpupdate.exe /target:computer /force 2>&1 | Out-String).Trim()
    # サービスが方針の変わり目を取りこぼすことがあるので、反映の後に起こし直す
    Restart-Service -Name AppIDSvc -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 5
    # Set-AppLockerPolicy だけでは、実行機で方針が強制されなかった（変換された方針のファイルが System32\AppLocker にできない）。
    # 同じ方針を MDM の WMI ブリッジ（AppLocker CSP）からも入れる。書けるのは SYSTEM だけなので、SYSTEM のタスクで動かす
    $mdmOut = Join-Path $userDir "mdm.txt"
    $action = New-ScheduledTaskAction -Execute "$env:windir\System32\WindowsPowerShell\v1.0\powershell.exe" -Argument "-NoProfile -ExecutionPolicy Bypass -File `"$repo\tools\restricted_mdm.ps1`" -PolicyFile `"$policyFile`" -Out `"$mdmOut`" -GitHubActions $env:GITHUB_ACTIONS"
    Register-ScheduledTask -TaskName "restricted-mdm" -Action $action -User "NT AUTHORITY\SYSTEM" -RunLevel Highest -Force -ErrorAction Stop | Out-Null
    Start-ScheduledTask -TaskName "restricted-mdm" -ErrorAction Stop
    for ($i = 0; $i -lt 60 -and !(Test-Path -LiteralPath $mdmOut); $i++) {
        Start-Sleep -Seconds 1
    }
    Start-Sleep -Seconds 5
    if (Test-Path -LiteralPath $mdmOut) {
        $steps += "MDM: " + ((Get-Content -LiteralPath $mdmOut -Encoding UTF8) -join " / ")
    } else {
        $steps += "MDM: 結果がありません"
    }
    # 効いたかの調べ物: 方針を変換したファイル・規則の判定（DLL の判定は場面の見込みと比べる）
    $steps += "System32\AppLocker: " + (@(Get-ChildItem -LiteralPath "$env:windir\System32\AppLocker" -Recurse -File -ErrorAction SilentlyContinue | ForEach-Object { "$($_.FullName.Substring($env:windir.Length))($($_.Length))" }) -join ", ")
    $decisions = @(Get-AppLockerPolicy -Effective | Test-AppLockerPolicy -Path "$controlDir\control.dll", $dllPath, "$tool\tools\restricted_probe.ps1" -User Everyone -ErrorAction SilentlyContinue)
    $script:dllDecision = "$(@($decisions | Where-Object { $_.FilePath -eq $dllPath } | ForEach-Object { $_.PolicyDecision }) | Select-Object -First 1)"
    $steps += "Test-AppLockerPolicy: " + (($decisions | ForEach-Object { "$($_.FilePath)=$($_.PolicyDecision)" }) -join ", ")
    $srp = @(Get-ChildItem -Path "HKLM:\SOFTWARE\Policies\Microsoft\Windows\SrpV2" -Recurse -ErrorAction SilentlyContinue).Count
    writeLine "appidtel・applockerfltr の起動・gpupdate・MDM の出力（SrpV2 のキー $srp 個）:"
    writeLine ""
    writeLine '```'
    $steps | ForEach-Object { writeLine $_ }
    writeLine '```'
    writeLine ""
    Get-AppLockerPolicy -Effective -Xml | Set-Content -LiteralPath (Join-Path $Out "applocker-effective.xml") -Encoding UTF8
    writeLine "AppIDSvc: $((Get-Service -Name AppIDSvc).Status)"
    writeLine ""
    writeLine '```'
    $drivers = @(& sc.exe query appid) + @(& sc.exe query applockerfltr)
    writeLine ($drivers | Out-String).Trim()
    writeLine '```'
    writeLine ""
}

function enableWdac {
    # AllowAll（すべて許す見本の方針）に、パスの拒否の規則を 1 つ足して、再起動せずに入れる（CiTool --update-policy）
    $citool = Join-Path $env:windir "System32\CiTool.exe"
    writeLine "CiTool: $(Test-Path -LiteralPath $citool)・ConfigCI: $([bool](Get-Module -ListAvailable ConfigCI))"
    writeLine ""
    $policy = Join-Path $Out "wdac-base.xml"
    $merged = Join-Path $Out "wdac.xml"
    Copy-Item -LiteralPath "$env:windir\schemas\CodeIntegrity\ExamplePolicies\AllowAll.xml" -Destination $policy -Force
    # 0 ユーザーモードも対象（UMCI）・6 署名の無い方針・18 置き場の書き込みの権限を見ない（C:\ の下は利用者が書けるので、見ると規則が効かない）
    foreach ($option in @(0, 6, 18)) {
        Set-RuleOption -FilePath $policy -Option $option
    }
    # 3 監査だけ（強制しない）を外す
    Set-RuleOption -FilePath $policy -Option 3 -Delete
    # パスの規則と ID の振り直しは新しい Windows の ConfigCI にしかない（静的解析が古い版の Windows で調べて指摘するので、引数をまとめて渡す）
    $ruleArgs = @{ FilePathRule = $wdacDeny[$Scenario]; Deny = $true }
    $rules = New-CIPolicyRule @ruleArgs
    Merge-CIPolicy -PolicyPaths $policy -OutputFilePath $merged -Rules $rules | Out-Null
    $idArgs = @{ FilePath = $merged; ResetPolicyID = $true }
    Set-CIPolicyIdInfo @idArgs | Out-Null
    $id = ([xml](Get-Content -LiteralPath $merged -Raw)).SiPolicy.PolicyID
    $binary = Join-Path $Out "$id.cip"
    ConvertFrom-CIPolicy -XmlFilePath $merged -BinaryFilePath $binary | Out-Null
    $update = & $citool --update-policy $binary -json 2>&1 | Out-String
    $list = & $citool --list-policies -json 2>&1 | Out-String
    Set-Content -LiteralPath (Join-Path $Out "citool-list.json") -Value $list -Encoding UTF8
    writeLine "CiTool --update-policy（$id）:"
    writeLine ""
    writeLine '```'
    writeLine $update.Trim()
    writeLine '```'
    writeLine ""
    return $id
}

# 1. 写してビルドする
writeLine "## 場面 $Scenario"
writeLine ""
writeLine "OS: $((Get-CimInstance Win32_OperatingSystem).Caption) $([Environment]::OSVersion.Version)・PowerShell $($PSVersionTable.PSVersion)・CLR $($PSVersionTable.CLRVersion)"
writeLine ""
copyTool $tool
$build = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$tool\scripts\native\build.ps1" 2>&1 | Out-String
if ($LASTEXITCODE -ne 0) {
    throw "DLL をビルドできませんでした: $build"
}
if ($Scenario -eq "script-constrained") {
    copyTool $batDir
}
[void](New-Item -ItemType Directory -Force -Path $controlDir)
Copy-Item -LiteralPath "$env:windir\System32\msimg32.dll" -Destination "$controlDir\control.dll"
newTaskUser
writeLine "実行機の利用者: $(& whoami.exe)・確かめの利用者: $((invokeAsUser 'whoami' 'whoami.exe').Output)"
writeLine ""

# 2. 方針の前
$before = invokeProbe "before"
addCheck "方針の前は DLL を使う" "loaded" "$($before.Reason)" ($before.Reason -eq "loaded")

# 3. 方針を入れる
$wdacId = ""
if ($isWdac) {
    try {
        $wdacId = enableWdac
    } catch {
        writeLine "WDAC の方針を入れられませんでした: $($_.Exception.Message)"
    }
} else {
    enableAppLocker
}

# 4. 効いたか
$session = ""
for ($i = 0; $i -lt 10; $i++) {
    $session = getSessionLanguageMode "session-$i"
    if ($session -eq "ConstrainedLanguage") {
        break
    }
    Start-Sleep -Seconds 3
}
writeLine "-Command の PowerShell の言語モード: $session"
writeLine ""
if (!$isWdac) {
    addCheck "スクリプトの規則が効く（-Command は制限言語モード）" "ConstrainedLanguage" $session ($session -eq "ConstrainedLanguage")
    # AppLocker の規則の上の判定（強制とは別）。許可の規則を入れた場面だけ Allowed になる
    $expectedDecision = if ($Scenario -in @("allowed-path", "allowed-hash")) { "Allowed" } else { "DeniedByDefault" }
    addCheck "規則の上の DLL の判定（Test-AppLockerPolicy）" $expectedDecision $dllDecision ($dllDecision -eq $expectedDecision)
}
invokeControl
Start-Sleep -Seconds 2
if ($isWdac) {
    $controlEvents = @(getEvents "Microsoft-Windows-CodeIntegrity/Operational")
} else {
    $controlEvents = @(getEvents "Microsoft-Windows-AppLocker/EXE and DLL")
}
$controlBlocked = @($controlEvents | Where-Object { $_ -match '^(8004|3077|3033) ' -and $_ -match 'control\.dll' }).Count -gt 0
if (!$isWdac -or $Scenario -eq "wdac-allowed") {
    addCheck "DLL の規則が効く（許可していない置き場の DLL を rundll32 が読めない）" "8004（AppLocker）か 3077（WDAC）あり" "$controlBlocked" $controlBlocked
}

# 5. 方針の後
$after = invokeProbe "after"
$matcherReached = "$($after.Matcher)" -match '^System\.NotSupportedException: '
switch ($Scenario) {
    "dll-blocked" {
        # AppLocker の DLL の規則は、.NET が LoadFrom で読む DLL（IL だけのアセンブリ）を調べない（イベントも残らない）。
        # 規則の上では拒む DLL も読まれ、C# の道で動く（同じ置き場の Windows の DLL は rundll32 で止まる。上の確かめ）
        addCheck "DLL を許可していなくても、スクリプトは FullLanguage" "FullLanguage" "$($after.LanguageMode)" ($after.LanguageMode -eq "FullLanguage")
        addCheck "例外で落ちない" "" "$($after.Error)" (!$after.Error -and $null -ne $after)
        addCheck "AppLocker の DLL の規則では止まらず、DLL を使う" "loaded" "$($after.Reason)" ($after.Reason -eq "loaded")
        addCheck "照合の口（C# のメソッド）まで届く" "NotSupportedException（照合はまだ C# に無い）" "$($after.Matcher)" $matcherReached
        testLaunch "DLL を許可していない"
    }
    "wdac-dll" {
        addCheck "DLL を許可していなくても、スクリプトは FullLanguage" "FullLanguage" "$($after.LanguageMode)" ($after.LanguageMode -eq "FullLanguage")
        addCheck "例外で落ちない" "" "$($after.Error)" (!$after.Error -and $null -ne $after)
        addCheck "DLL を使わない（PowerShell の道）" "False" "$($after.Used)" ($after.Used -eq $false)
        # WDAC は 0x800711C7（アプリケーション制御の方針で止めた）で断る。製品は blocked（0x80131515）と分けて policy-blocked にする
        addCheck "理由は policy-blocked で、詳しくに 0x800711C7" "policy-blocked・0x800711C7" "$($after.Reason)・$($after.Detail)" ($after.Reason -eq "policy-blocked" -and "$($after.Detail)" -match '0x800711C7')
        addCheck "ステータスバーに知らせを出す" "True" "$($after.ViewShow)" ($after.ViewShow -eq $true)
        testLaunch "WDAC で DLL のフォルダを拒む"
    }
    "script-constrained" {
        addCheck "許可していないフォルダのスクリプトは制限言語モード" "ConstrainedLanguage" "$($after.LanguageMode)" ($after.LanguageMode -eq "ConstrainedLanguage")
        addCheck "例外で落ちない" "" "$($after.Error)" (!$after.Error -and $null -ne $after)
        addCheck "理由は language-mode" "language-mode" "$($after.Reason)" ($after.Reason -eq "language-mode")
        addCheck "ステータスバーに知らせを出さない" "False" "$($after.ViewShow)" ($after.ViewShow -eq $false)
        # フォルダごと許可していないとき（tebunko.bat もスクリプトの規則の対象）
        $denied = invokeLauncher "bat-denied" $tool 20
        writeLine "### tebunko.bat（フォルダを許可していない）"
        writeLine ""
        writeLine '```'
        writeLine "終了コード $($denied.ExitCode)"
        writeLine $denied.Output
        writeLine "記録: $($denied.Record)"
        writeLine '```'
        writeLine ""
        addCheck "tebunko.bat はスクリプトの規則で止まり、記録も残らない" "記録なし" $(if ($denied.Record) { "記録あり" } else { "記録なし" }) (!$denied.Record)
        # tebunko.bat だけを許可したとき（.ps1 は許可していない）
        $allowed = invokeLauncher "bat-allowed" $batDir 90
        writeLine "### tebunko.bat（tebunko.bat だけを許可）"
        writeLine ""
        writeLine '```'
        writeLine "終了コード $($allowed.ExitCode)"
        writeLine $allowed.Output
        writeLine "記録:"
        writeLine $allowed.Record
        writeLine '```'
        writeLine ""
        addCheck "起動の失敗の記録に、制限言語モードの理由が出る" "Constrained Language Mode・LanguageMode: ConstrainedLanguage" "$(($allowed.Record -split "`r?`n" | Select-Object -First 1))" ($allowed.Record -match 'Constrained Language Mode\.' -and $allowed.Record -match 'LanguageMode: ConstrainedLanguage')
    }
    { $_ -in @("allowed-path", "allowed-hash", "wdac-allowed") } {
        addCheck "許可したフォルダのスクリプトは FullLanguage" "FullLanguage" "$($after.LanguageMode)" ($after.LanguageMode -eq "FullLanguage")
        addCheck "DLL を使う" "loaded" "$($after.Reason)" ($after.Reason -eq "loaded")
        addCheck "照合の口（C# のメソッド）まで届く" "NotSupportedException（照合はまだ C# に無い）" "$($after.Matcher)" $matcherReached
        # -Command の PowerShell は %TEMP% を許していないので制限言語モードのまま、許可した gui.ps1 を & で呼ぶ（gui.ps1 は FullLanguage で動く）
        testLaunch "tebunko を許可"
    }
}

# 6. 記録
writeLine "### イベントログ（$baseLeaf に当たるもの）"
writeLine ""
writeLine '```'
if ($isWdac) {
    $events = @(getEvents "Microsoft-Windows-CodeIntegrity/Operational")
} else {
    $events = @(getEvents "Microsoft-Windows-AppLocker/EXE and DLL") + @(getEvents "Microsoft-Windows-AppLocker/MSI and Script")
    # AppLocker は DLL の規則で、.NET が読む tebunko.core.dll を調べない（許可の規則があっても、許すイベントも残らない）
    $dllEvents = @($events | Where-Object { $_ -match 'tebunko\.core\.dll' }).Count
    addCheck "AppLocker のイベントに tebunko.core.dll が出ない（調べられていない）" "0" "$dllEvents" ($dllEvents -eq 0)
}
$events | Select-Object -First 40 | ForEach-Object { writeLine $_ }
writeLine '```'
writeLine ""

$table = @("| 確かめ | 見込み | 実際 | 結果 |", "|---|---|---|---|")
foreach ($check in $checks) {
    $mark = if ($check.Ok) { "○" } else { "×" }
    $table += "| $($check.Name) | $($check.Expected) | $(($check.Actual -replace '\|', '/') -replace '\r?\n', ' ') | $mark |"
}
$text = (@($lines[0], "") + $table + @("") + @($lines | Select-Object -Skip 1)) -join "`r`n"
$utf8 = New-Object System.Text.UTF8Encoding $false
[System.IO.File]::WriteAllText((Join-Path $Out "result.md"), $text, $utf8)
if ($env:GITHUB_STEP_SUMMARY) {
    [System.IO.File]::AppendAllText($env:GITHUB_STEP_SUMMARY, $text + "`r`n", $utf8)
}
$failed = @($checks | Where-Object { !$_.Ok })
if ($failed.Count -gt 0) {
    [Console]::Out.WriteLine("見込みと違う確かめ: $($failed.Count) 件")
    exit 1
}
exit 0
