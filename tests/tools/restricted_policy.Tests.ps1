# 制限のある環境の確かめ（.github\workflows\restricted.yml）で入れる AppLocker の方針の組み立て（tools\restricted_policy.ps1）を確かめる。
# 方針を PC に入れはしない（入れるのは実行機の上の tools\restricted_run.ps1 だけ）。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\restricted_policy.ps1")
    $script:hashRule = '<FileHashRule Id="d0000000-0000-4000-8000-000000000001" Name="tebunko.core.dll" Description="" UserOrGroupSid="S-1-1-0" Action="Allow"><Conditions><FileHashCondition><FileHash Type="SHA256" Data="0x00" SourceFileName="tebunko.core.dll" SourceFileLength="1" /></FileHashCondition></Conditions></FileHashRule>'

    function script:getAllowedPaths([xml]$doc, [string]$type) {
        # その種類の規則のうち、除外の無い許可のパス（除外のある「すべて」の規則は除く）
        return , @($doc.SelectNodes("//RuleCollection[@Type='$type']/FilePathRule[not(Exceptions)]/Conditions/FilePathCondition") | ForEach-Object { $_.Path })
    }
}

Describe "restricted_policy.ps1" -Tag Unit {
    It "<scenario>: スクリプトで許すのは <scriptPath>、DLL で許すのは <dll>" -TestCases @(
        @{ scenario = "dll-blocked"; scriptPath = "C:\gate2\tool\*"; dll = "" }
        @{ scenario = "script-constrained"; scriptPath = "C:\gate2\bat\tebunko.bat"; dll = "" }
        @{ scenario = "allowed-path"; scriptPath = "C:\gate2\tool\*"; dll = "C:\gate2\tool\*" }
        @{ scenario = "allowed-hash"; scriptPath = "C:\gate2\tool\*"; dll = "" }
    ) {
        param ($scenario, $scriptPath, $dll)
        $doc = [xml](newAppLockerPolicyXml $scenario "C:\gate2\" $script:hashRule)
        (getAllowedPaths $doc "Script") -join "," | Should -BeExactly $scriptPath
        (getAllowedPaths $doc "Dll") -join "," | Should -BeExactly $dll
        @($doc.SelectNodes("//RuleCollection[@Type='Dll']/FileHashRule")).Count | Should -Be $(if ($scenario -eq "allowed-hash") { 1 } else { 0 })
    }

    It "どの場面も、3 つの種類を強制し、確かめの置き場の外はすべて許す（置き場と利用者のフォルダだけを除く）" {
        $doc = [xml](newAppLockerPolicyXml "dll-blocked" "C:\gate2")
        @($doc.AppLockerPolicy.RuleCollection | ForEach-Object { "$($_.Type)=$($_.EnforcementMode)" }) -join "," | Should -BeExactly "Exe=Enabled,Script=Enabled,Dll=Enabled"
        @($doc.SelectNodes("//RuleCollection[@Type='Script']/FilePathRule[Exceptions]/Exceptions/FilePathCondition") | ForEach-Object { $_.Path }) -join "," | Should -BeExactly "C:\gate2\*,C:\Users\*"
        @($doc.SelectNodes("//RuleCollection[@Type='Dll']/FilePathRule[Exceptions]/Exceptions/FilePathCondition") | ForEach-Object { $_.Path }) -join "," | Should -BeExactly "C:\gate2\*"
        @($doc.SelectNodes("//FilePathRule") | ForEach-Object { $_.UserOrGroupSid } | Sort-Object -Unique) -join "," | Should -BeExactly "S-1-1-0"
    }

    It "<name> は止める" -TestCases @(
        @{ name = "知らない場面"; scenario = "nope"; hash = "" }
        @{ name = "ハッシュの規則の無い allowed-hash"; scenario = "allowed-hash"; hash = "" }
    ) {
        param ($name, $scenario, $hash)
        { newAppLockerPolicyXml $scenario "C:\gate2" $hash } | Should -Throw
    }

    It "New-AppLockerPolicy の出力から DLL のハッシュの規則を取り出す" {
        $policy = "<AppLockerPolicy Version=`"1`"><RuleCollection Type=`"Dll`" EnforcementMode=`"NotConfigured`">$($script:hashRule)</RuleCollection></AppLockerPolicy>"
        ([xml](getAppLockerHashRule $policy)).FileHashRule.Name | Should -BeExactly "tebunko.core.dll"
        { getAppLockerHashRule '<AppLockerPolicy Version="1" />' } | Should -Throw
    }
}
