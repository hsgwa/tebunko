# 制限のある環境の確かめ（.github\workflows\restricted.yml）で入れる AppLocker の方針（XML）を組み立てる。判断だけで、PC には何も書かない
# （入れるのは tools\restricted_run.ps1。テストは tests\tools\restricted_policy.Tests.ps1）。
#
# 方針の形（どの場面も、確かめに使う置き場 <Base>（既定 C:\restricted）の外は、実行機を壊さないよう全部許す）:
#   スクリプト  すべて許す。ただし <Base>\* と C:\Users\*（%TEMP% を含む）は除く。
#               除いた %TEMP% に PowerShell が試しのスクリプトを書いて判定するので、-Command で起動した PowerShell は制限言語モードになる。
#               許したスクリプト（-Command の & で呼んだもの）は FullLanguage で動く（ふつうの会社の「許可したフォルダだけ」の形と同じ）
#   DLL         すべて許す。ただし <Base>\* は除く（許可していない置き場）
#   実行ファイル すべて許す（実行機を止めないため）
# 場面ごとに足す許可の規則:
#   dll-blocked         スクリプトは <Base>\tool\* を許す。DLL は許さない
#   script-constrained  スクリプトは <Base>\bat\tebunko.bat だけを許す（.ps1 は許さない）。DLL は許さない
#   allowed-path        スクリプトと DLL の両方で <Base>\tool\* を許す（パスの規則）
#   allowed-hash        スクリプトは <Base>\tool\* を許し、DLL はハッシュの規則で許す（DLL には署名が無いので発行元の規則は使えない）

$script:restrictedScenarios = @("dll-blocked", "script-constrained", "allowed-path", "allowed-hash")
# Everyone
$script:restrictedEveryone = "S-1-1-0"

function protectXmlValue {
    # XML の属性の値のエスケープ（& < > " '）
    param ([string]$value)
    return [System.Security.SecurityElement]::Escape($value)
}

function newAppLockerPathRule {
    # パスの規則（許可）の XML。exceptions はこの規則だけに効く除外（ほかの許可の規則が当たれば許される）
    param (
        [string]$id,
        [string]$name,
        [string]$path,
        [string[]]$exceptions = @()
    )

    # 値は XML の属性としてエスケープする（パスに & や " が入っても壊れないように）
    $text = "<FilePathRule Id=`"$(protectXmlValue $id)`" Name=`"$(protectXmlValue $name)`" Description=`"`" UserOrGroupSid=`"$script:restrictedEveryone`" Action=`"Allow`">"
    $text += "<Conditions><FilePathCondition Path=`"$(protectXmlValue $path)`" /></Conditions>"
    if ($exceptions.Count -gt 0) {
        $text += "<Exceptions>"
        foreach ($exception in $exceptions) {
            $text += "<FilePathCondition Path=`"$(protectXmlValue $exception)`" />"
        }
        $text += "</Exceptions>"
    }
    $text += "</FilePathRule>"
    return $text
}

function newAppLockerPolicyXml {
    # 場面の方針の XML（Set-AppLockerPolicy -XmlPolicy に渡すファイルの中身）。
    #   base: 確かめに使う置き場（許可していない場所）
    #   dllHashRule: allowed-hash のときの DLL のハッシュの規則（New-AppLockerPolicy -RuleType Hash が作る FileHashRule の要素）
    param (
        [string]$scenario,
        [string]$base = "C:\restricted",
        [string]$dllHashRule = ""
    )

    if ($script:restrictedScenarios -notcontains $scenario) {
        throw "知らない場面です: $scenario"
    }
    if ($scenario -eq "allowed-hash" -and !$dllHashRule) {
        throw "allowed-hash には DLL のハッシュの規則が要ります"
    }
    $base = $base.TrimEnd("\")
    $tool = "$base\tool\*"

    $scriptRules = @(newAppLockerPathRule "a0000000-0000-4000-8000-000000000001" "all scripts except the test area and user profiles" "*" @("$base\*", "C:\Users\*"))
    switch ($scenario) {
        "script-constrained" { $scriptRules += newAppLockerPathRule "a0000000-0000-4000-8000-000000000002" "launcher only" "$base\bat\tebunko.bat" }
        default { $scriptRules += newAppLockerPathRule "a0000000-0000-4000-8000-000000000002" "tool folder" $tool }
    }

    $dll = @(newAppLockerPathRule "b0000000-0000-4000-8000-000000000001" "all dlls except the test area" "*" @("$base\*"))
    switch ($scenario) {
        "allowed-path" { $dll += newAppLockerPathRule "b0000000-0000-4000-8000-000000000002" "tool folder" $tool }
        "allowed-hash" { $dll += $dllHashRule }
    }

    $exe = newAppLockerPathRule "c0000000-0000-4000-8000-000000000001" "all exes" "*"

    return @(
        '<AppLockerPolicy Version="1">'
        "<RuleCollection Type=`"Exe`" EnforcementMode=`"Enabled`">$exe</RuleCollection>"
        "<RuleCollection Type=`"Script`" EnforcementMode=`"Enabled`">$($scriptRules -join '')</RuleCollection>"
        "<RuleCollection Type=`"Dll`" EnforcementMode=`"Enabled`">$($dll -join '')</RuleCollection>"
        '</AppLockerPolicy>'
    ) -join "`r`n"
}

function getAppLockerHashRule {
    # New-AppLockerPolicy -RuleType Hash -Xml が出した方針から、DLL のハッシュの規則（FileHashRule の要素）を取り出す
    param (
        [string]$policyXml
    )

    $doc = [xml]$policyXml
    $rule = $doc.SelectSingleNode("//RuleCollection[@Type='Dll']/FileHashRule")
    if ($null -eq $rule) {
        throw "DLL のハッシュの規則がありません"
    }
    return $rule.OuterXml
}
