# perf.yml の入力 defender が 1 のとき、計測の前に 1 回だけ呼ぶ。CI の実行機の上だけで、Defender を利用者の PC の既定に近づける
# （リアルタイム保護・ダウンロードしたファイルの検査（IOAV）・振る舞いの監視・スクリプトの検査をすべて有効にし、作業フォルダを含む除外を外す）。
# 有効にした後は、Defender の最初の走査などでボリュームの読みが続くので、読みが落ち着くまで待つ（上限 -MaxWaitSeconds）。
# 前後の状態を -Out の defender.json に、Summary に足す節を defender.md に書く（パスは書かない。除外の道はドライブの根（D:\ など）だけなので、そのまま書く）。
# 既定に近づけられなかった（後の状態でどれかが無効か、作業フォルダがまだ除外に入っている）ときは、Defender なしの数字を Defender ありとして残さないよう、失敗にする。
# 待ちの上限までに読みが落ち着かなかったときは、失敗にせず、Summary にそう書く。
#
#   .\tools\perf\enable_defender.ps1 -Work <作業フォルダ> -Out <結果のフォルダ>
param (
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$MaxWaitSeconds = 120
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\volume_io.ps1".Replace('`', '``')))
# 手元の PC の設定は変えない
if (!(isCiRunner)) { throw "Defender の設定を変えるのは、GitHub のホストのランナーの上だけです（手元の PC の設定は変えない）。" }

[void][System.IO.Directory]::CreateDirectory($Work)
[void][System.IO.Directory]::CreateDirectory($Out)
$volume = getVolumeName $Work
$result = enableDefenderRealtime $Work { waitVolumeQuiet $volume $MaxWaitSeconds }
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "defender.json"), ($result | ConvertTo-Json -Depth 4), $utf8)

function formatFlag($value) { if ($null -eq $value) { return "不明" }; return [string]$value }
function formatOn($disabled) { if ($null -eq $disabled) { return "不明" }; if ($disabled) { return "無効" }; return "有効" }
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## Defender の条件")
$md.Add("")
$md.Add("計測の前に、Defender を利用者の PC の既定に近づけた（リアルタイム保護・ダウンロードしたファイルの検査（IOAV）・振る舞いの監視・スクリプトの検査をすべて有効にし、作業フォルダを含む除外を外した。入力 defender = 1。実行機の上だけ）。")
$md.Add("")
$md.Add("| | リアルタイム保護 | IOAV | 振る舞いの監視 | スクリプトの検査 | 作業フォルダの除外 |")
$md.Add("|---|---|---|---|---|---|")
foreach ($pair in @(@("前", $result.Before, (testWorkExcluded $result.Before $Work)), @("後", $result.After, $result.WorkFolderExcludedAfter))) {
    $s = $pair[1]
    $md.Add("| $($pair[0]) | $(formatFlag $s.RealTimeProtectionEnabled) | $(formatOn $s.DisableIOAVProtection) | $(formatOn $s.DisableBehaviorMonitoring) | $(formatOn $s.DisableScriptScanning) | $(formatFlag $pair[2]) |")
}
$md.Add("")
$w = $result.Wait
if ($null -eq $w.Settled) { $md.Add("有効にした後の待ち: ボリュームの読みの数えが読めなかったので、待たなかった。") }
elseif ($w.Settled) { $md.Add(("有効にした後、ボリュームの読みが落ち着くまで {0:N0} 秒待った。" -f $w.Seconds)) }
else { $md.Add(("有効にした後、上限の {0:N0} 秒待っても、ボリュームの読みが落ち着かなかった（最後の 1 秒の読み {1:N1} MB）。計測の最初の方の数字に Defender の読みが混ざりうる。" -f $w.Seconds, ([double]$w.LastBytesPerSecond / 1MB))) }
$md.Add("")
if ($result.RemovedExclusions.Count -gt 0) { $md.Add("外した除外: $(@($result.RemovedExclusions) -join '・')") ; $md.Add("") }
if ($result.SetMessage) { $md.Add("有効にするときのメッセージ: $($result.SetMessage)"); $md.Add("") }
foreach ($m in $result.RemoveMessages) { $md.Add("除外を外せなかった: $m"); $md.Add("") }
[System.IO.File]::WriteAllText((Join-Path $Out "defender.md"), (($md -join "`n") + "`n"), $utf8)

if (!$result.Ok) { throw "Defender を利用者の PC の既定に近づけられませんでした（後の状態: リアルタイム保護 $(formatFlag $result.After.RealTimeProtectionEnabled)・IOAV $(formatOn $result.After.DisableIOAVProtection)・振る舞いの監視 $(formatOn $result.After.DisableBehaviorMonitoring)・スクリプトの検査 $(formatOn $result.After.DisableScriptScanning)・作業フォルダの除外 $(formatFlag $result.WorkFolderExcludedAfter)）。" }
Write-Information "Defender を利用者の PC の既定に近づけました（外した除外 $($result.RemovedExclusions.Count) 件）。" -InformationAction Continue
