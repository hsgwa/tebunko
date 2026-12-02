# PoC: build.json・load-*.json・clm.json から、Summary に出す native-load.md を作る（製品のコードではない）。
#   .\tools\poc\native-load\report.ps1 -Out <結果のフォルダ> [-RunId <run の番号>]
param (
    [Parameter(Mandatory = $true)][string]$Out,
    [string]$RunId = ""
)

$ErrorActionPreference = "Stop"

function readJson([string]$name) {
    $path = Join-Path $Out $name
    if (!(Test-Path -LiteralPath $path)) { return $null }
    return ([System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json)
}

function getMedian($values) {
    $v = @($values | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ } | Sort-Object)
    if ($v.Count -eq 0) { return $null }
    if ($v.Count % 2 -eq 1) { return $v[[int](($v.Count - 1) / 2)] }
    return ($v[$v.Count / 2 - 1] + $v[$v.Count / 2]) / 2
}

function formatSpread($values) {
    # 中央値（最小〜最大）
    $v = @($values | Where-Object { $null -ne $_ } | ForEach-Object { [double]$_ })
    if ($v.Count -eq 0) { return "–" }
    $m = $v | Measure-Object -Minimum -Maximum
    return ("{0:N1}（{1:N1}〜{2:N1}）" -f (getMedian $v), $m.Minimum, $m.Maximum)
}

$md = New-Object System.Collections.Generic.List[string]
$md.Add("## DLL のビルドと読み込み（PoC）")
$md.Add("")
$build = readJson "build.json"
if ($build) {
    $md.Add("実行機: $($build.Cpu)（論理 $($build.LogicalProcessors)・EPYC 7763 か: $($build.Is7763)）・$($build.Os)・$($build.Architecture)・PowerShell $($build.PowerShell)・.NET Framework の Release $($build.NetRelease)$(if ($RunId) { "・run $RunId" })")
    $md.Add("")
    $md.Add("### ビルド")
    $md.Add("")
    $md.Add("| 項目 | 結果 |")
    $md.Add("|---|---|")
    $md.Add("| 使った csc.exe | ``$($build.CscUsed)``（Framework: $($build.CscVersions.Framework)・Framework64: $($build.CscVersions.Framework64)・FrameworkArm64: $($build.CscVersions.FrameworkArm64)） |")
    $md.Add("| 引数 | ``-noconfig -target:library -optimize+ -warnaserror+ -codepage:65001 -langversion:5``・参照 5 つ |")
    $md.Add("| 終了コード・出力 | $($build.Build.ExitCode)・$(if ($build.Build.Output) { $build.Build.Output } else { '出力なし（警告なし）' }) |")
    $md.Add(("| かかった時間・大きさ | {0:N0} ms・{1:N0} バイト |" -f $build.Build.Ms, $build.Build.Bytes))
    $md.Add("| ProductVersion（読み込まずに読む）がソースの SHA-256 と同じ | $($build.Build.ProductVersion -eq $build.Build.Hash) |")
    $md.Add("| FileVersion | $($build.Build.FileVersion) |")
    $md.Add("| 警告の出るソースが -warnaserror+ で止まる | $($build.Warning.ExitCode -ne 0)（$($build.Warning.Output -replace '\r?\n', ' ')） |")
    $md.Add("")
}

$loads = @(@("load-initial.json", "load-defender.json") | ForEach-Object { readJson $_ } | Where-Object { $null -ne $_ })
if ($loads.Count -gt 0) {
    $md.Add("### 冷えた状態の LoadFrom（ms。中央値（最小〜最大））")
    $md.Add("")
    $md.Add("条件: initial = 実行機の初期設定（作業のドライブが Defender の除外）／ on = Defender を利用者の PC の既定に近づけた後（除外なし）／ excluded = その後で DLL のフォルダだけ除外に足した。on と excluded は同じ phase の中で回ごとに順を入れ替えて交互に測った。")
    $md.Add("DLL: new = その回の直前に csc.exe でビルドした DLL／ old = 測りの初めにビルドして使い回した DLL。冷えた = OS のファイルキャッシュを空にしてから新しい powershell.exe で LoadFrom。温まった = 続けてもう 1 つの新しい powershell.exe で LoadFrom。")
    $md.Add("")
    $md.Add("| 条件 | DLL | 回 | 冷えた LoadFrom | 冷えた LoadFrom＋1 回の呼び出し | 冷えた間のボリュームの読み（KB） | 温まった LoadFrom | 温まった LoadFrom＋呼び出し | ビルド | 冷えた子の起動から終わり |")
    $md.Add("|---|---|---|---|---|---|---|---|---|---|")
    foreach ($load in $loads) {
        $groups = @($load.Rows) | Group-Object { "$($_.Condition)/$($_.Kind)" }
        foreach ($g in $groups) {
            $r = @($g.Group)
            $md.Add(("| {0} | {1} | {2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} |" -f $r[0].Condition, $r[0].Kind, $r.Count, (formatSpread ($r | ForEach-Object { $_.ColdLoadMs })), (formatSpread ($r | ForEach-Object { $_.ColdCallMs })), (formatSpread ($r | ForEach-Object { if ($null -ne $_.ColdVolumeReadBytes) { [double]$_.ColdVolumeReadBytes / 1KB } })), (formatSpread ($r | ForEach-Object { $_.WarmLoadMs })), (formatSpread ($r | ForEach-Object { $_.WarmCallMs })), (formatSpread ($r | ForEach-Object { $_.BuildMs })), (formatSpread ($r | ForEach-Object { $_.ColdWallMs }))))
        }
    }
    $md.Add("")
    $md.Add("Defender の状態: " + (($loads | ForEach-Object { "$($_.Phase) = リアルタイム保護 $($_.RealTimeProtectionEnabled)・既定に近い $($_.LikeDefault)・除外 $(($_.ConditionExcluded.PSObject.Properties | ForEach-Object { "$($_.Name) $($_.Value)" }) -join ' / ')" }) -join "；"))
    $md.Add("")
    $bad = @($loads | ForEach-Object { @($_.Rows) } | Where-Object { !$_.VersionOk })
    if ($bad.Count -gt 0) { $md.Add("**版の印が読めなかった回が $($bad.Count) 回ある。**"); $md.Add("") }
}

$clm = readJson "clm.json"
if ($clm) {
    $md.Add("### 制限言語モード")
    $md.Add("")
    $md.Add("| 起こし方 | 言語モード | 言語モードを先に見る形 | 見ない形（try/catch の中で LoadFrom） | 外へ出た例外 | 最後まで動いた |")
    $md.Add("|---|---|---|---|---|---|")
    foreach ($k in @("full", "process", "machine")) {
        $r = $clm.$k
        if (!$r) { continue }
        $good = $(if ($r.Good) { "null: $($r.Good.ReturnedNull)・新しいエラー $($r.Good.NewErrors)" } else { "–" })
        $bad = $(if ($r.Bad) { "null: $($r.Bad.ReturnedNull)・新しいエラー $($r.Bad.NewErrors)" } else { "–" })
        $md.Add("| $k | $($r.Mode) | $good | $bad | $(if (@($r.Traps).Count) { (@($r.Traps) -join '<br>') } else { 'なし' }) | $($r.End) |")
    }
    $md.Add("")
    $md.Add("言語モードを先に見る形が、制限言語モードで例外を出さずに null を返した: $($clm.GoodShapeOk)（制限言語モードで動いた回 $($clm.ConstrainedRuns)）")
    $md.Add("")
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "native-load.md"), (($md -join "`n") + "`n"), $utf8)
