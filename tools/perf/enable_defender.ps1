# perf.yml の入力 defender が 1 のとき、計測の前に 1 回だけ呼ぶ。CI の実行機の上だけで、Defender のリアルタイム保護を有効にし、作業フォルダを含む除外を外す。
# 前後の状態を -Out の defender.json に、Summary に足す節を defender.md に書く（パスは書かない。除外の道はドライブの根（D:\ など）だけなので、そのまま書く）。
# 有効にできなかった（後の状態でリアルタイム保護が無効か、作業フォルダがまだ除外に入っている）ときは、Defender なしの数字を Defender ありとして残さないよう、失敗にする。
#
#   .\tools\perf\enable_defender.ps1 -Work <作業フォルダ> -Out <結果のフォルダ>
param (
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$WaitSeconds = 5
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
# 手元の PC の設定は変えない
if (!(isCiRunner)) { throw "Defender の設定を変えるのは、GitHub のホストのランナーの上だけです（手元の PC の設定は変えない）。" }

[void][System.IO.Directory]::CreateDirectory($Work)
[void][System.IO.Directory]::CreateDirectory($Out)
$result = enableDefenderRealtime $Work $WaitSeconds
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "defender.json"), ($result | ConvertTo-Json -Depth 4), $utf8)

function formatFlag($value) { if ($null -eq $value) { return "不明" }; return [string]$value }
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## Defender の条件")
$md.Add("")
$md.Add("計測の前に、Defender のリアルタイム保護を有効にし、作業フォルダを含む除外を外した（入力 defender = 1。実行機の上だけ）。")
$md.Add("")
$md.Add("| | リアルタイム保護 | 作業フォルダの除外 |")
$md.Add("|---|---|---|")
$md.Add("| 前 | $(formatFlag $result.Before.RealTimeProtectionEnabled) | $(formatFlag (testWorkExcluded $result.Before $Work)) |")
$md.Add("| 後 | $(formatFlag $result.After.RealTimeProtectionEnabled) | $(formatFlag $result.WorkFolderExcludedAfter) |")
$md.Add("")
if ($result.RemovedExclusions.Count -gt 0) { $md.Add("外した除外: $(@($result.RemovedExclusions) -join '・')") ; $md.Add("") }
if ($result.SetMessage) { $md.Add("有効にするときのメッセージ: $($result.SetMessage)"); $md.Add("") }
foreach ($m in $result.RemoveMessages) { $md.Add("除外を外せなかった: $m"); $md.Add("") }
[System.IO.File]::WriteAllText((Join-Path $Out "defender.md"), (($md -join "`n") + "`n"), $utf8)

if (!$result.Ok) { throw "Defender のリアルタイム保護を有効にできませんでした（後の状態: リアルタイム保護 $(formatFlag $result.After.RealTimeProtectionEnabled)・作業フォルダの除外 $(formatFlag $result.WorkFolderExcludedAfter)）。" }
Write-Information "Defender のリアルタイム保護を有効にしました（外した除外 $($result.RemovedExclusions.Count) 件）。" -InformationAction Continue
