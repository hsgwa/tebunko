# 制限のある環境の確かめ（tools\restricted_run.ps1）で、AppLocker の方針を MDM の WMI ブリッジ（AppLocker CSP）から入れる。
# Set-AppLockerPolicy で入れた方針が、実行機では強制されなかったため（変換された方針のファイルが System32\AppLocker にできない）。
# WMI ブリッジは SYSTEM でしか書けないので、restricted_run.ps1 が SYSTEM のタスクとして起動する。結果は -Out に 1 行ずつ書く。
param (
    [Parameter(Mandatory = $true)]
    [string]$PolicyFile,
    [Parameter(Mandatory = $true)]
    [string]$Out
)

$namespace = "root\cimv2\mdm\dmmap"
$log = @("利用者: $(& whoami.exe)")
try {
    $doc = [xml](Get-Content -LiteralPath $PolicyFile -Raw -Encoding UTF8)
    $classes = @(Get-CimClass -Namespace $namespace -ClassName "MDM_AppLocker_*" -ErrorAction Stop | ForEach-Object { $_.CimClassName })
    $log += "クラス: $($classes -join ', ')"
    # 方針の種類 → WMI のクラスの名前の終わりと、CSP の項目の名前
    $map = @{
        Exe = @("ApplicationLaunchRestrictions01_EXE03", "EXE")
        Dll = @("DLL03", "DLL")
        Script = @("Script03", "Script")
    }
    foreach ($collection in $doc.AppLockerPolicy.RuleCollection) {
        $entry = $map[$collection.Type]
        $class = @($classes | Where-Object { $_ -like "*$($entry[0])" }) | Select-Object -First 1
        if (!$class) {
            $log += "$($collection.Type): クラスがありません"
            continue
        }
        try {
            $property = @{
                ParentID = "./Vendor/MSFT/AppLocker/ApplicationLaunchRestrictions/gate2"
                InstanceID = $entry[1]
                Policy = [System.Net.WebUtility]::HtmlEncode($collection.OuterXml)
            }
            New-CimInstance -Namespace $namespace -ClassName $class -Property $property -ErrorAction Stop | Out-Null
            $log += "$($collection.Type): 入れた（$class）"
        } catch {
            $log += "$($collection.Type): 失敗（$class）: $($_.Exception.Message)"
        }
    }
} catch {
    $log += "失敗: $($_.Exception.Message)"
}
$log | Set-Content -LiteralPath $Out -Encoding UTF8
