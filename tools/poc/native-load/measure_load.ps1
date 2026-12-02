# PoC: 冷えた状態と温まった状態の LoadFrom の時間を測り、load-<Phase>.json に書く（製品のコードではない。CI の実行機の上だけ）。
# 1 回の測り: (新しい DLL なら csc.exe でビルドする) → OS のファイルキャッシュを空にする → 新しい powershell.exe で LoadFrom（冷えた 1 回目）
#   → もう 1 つ新しい powershell.exe で LoadFrom（温まった 2 回目。キャッシュは空にしない）。
# DLL の種類: new … その回の直前にビルドした DLL（中身が回ごとに違う）／ old … 測りの初めに 1 回だけビルドした DLL を使い回す。
# Phase:
#   initial  … 実行機の初期設定のまま（Defender の除外に作業のドライブが入っている＝ DLL は検査されない）
#   defender … enable_defender.ps1 の後。条件 on（除外なし＝リアルタイム保護が DLL を検査する）と excluded（その下だけ除外を足す）を、
#              同じ phase の中で回ごとに順を入れ替えて交互に測る
#   .\tools\poc\native-load\measure_load.ps1 -Work <作業フォルダ> -Out <結果のフォルダ> -Phase initial|defender [-Rounds 7]
param (
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [Parameter(Mandatory = $true)][ValidateSet("initial", "defender")][string]$Phase,
    [int]$Rounds = 7,
    [int]$PadMethods = 800
)

$ErrorActionPreference = "Stop"
foreach ($part in @("$PSScriptRoot\build.ps1", "$PSScriptRoot\..\..\perf\defender.ps1", "$PSScriptRoot\..\..\perf\volume_io.ps1", "$PSScriptRoot\..\..\perf\cold_cache.ps1")) {
    . ([WildcardPattern]::Escape($part.Replace('`', '``')))
}
if (!(isCiRunner)) { throw "この計測は GitHub のホストのランナーの上だけで動かします（OS のファイルキャッシュを空にし、Defender の除外を変えるため）。" }
[void][System.IO.Directory]::CreateDirectory($Out)
$root = Join-Path $Work $Phase
[void][System.IO.Directory]::CreateDirectory($root)
$volume = getVolumeName $root
$child = Join-Path $PSScriptRoot "load_child.ps1"

$conditions = @()
if ($Phase -eq "initial") { $conditions += [ordered]@{ Name = "initial"; Dir = (Join-Path $root "initial") } }
else {
    $conditions += [ordered]@{ Name = "on"; Dir = (Join-Path $root "on") }
    $conditions += [ordered]@{ Name = "excluded"; Dir = (Join-Path $root "excluded") }
}
foreach ($c in $conditions) { [void][System.IO.Directory]::CreateDirectory($c.Dir) }
$addedExclusion = $null
if ($Phase -eq "defender") {
    $addedExclusion = ($conditions | Where-Object { $_.Name -eq "excluded" }).Dir
    Add-MpPreference -ExclusionPath $addedExclusion -ErrorAction Stop
    Start-Sleep -Seconds 5
}

function invokeLoadChild([string]$dll) {
    # 新しい powershell.exe で load_child.ps1 を動かし、その結果と、起動から終わりまでの ms を返す
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $lines = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $child -Dll $dll -Volume $volume
    $code = $LASTEXITCODE
    $wall = $watch.Elapsed.TotalMilliseconds
    if ($code -ne 0) { throw "load_child.ps1 が失敗しました（$code）: $($lines -join ' ')" }
    $json = @($lines | Where-Object { [string]$_ -like "{*" }) | Select-Object -Last 1
    $r = $json | ConvertFrom-Json
    return [ordered]@{ LoadMs = $r.LoadMs; CallMs = $r.CallMs; VolumeReadBytes = $r.VolumeReadBytes; Version = $r.Version; WallMs = [Math]::Round($wall, 1) }
}

function measureOnce($condition, [string]$kind, [int]$round, [string]$dll, $build) {
    # キャッシュを空にして冷えた 1 回目、続けて温まった 2 回目を測り、1 行を返す
    $clearSeconds = clearFileCache
    $cold = invokeLoadChild $dll
    $warm = invokeLoadChild $dll
    return [ordered]@{
        Phase = $Phase; Condition = $condition.Name; Kind = $kind; Round = $round
        BuildMs = $(if ($build) { $build.Ms } else { $null }); Bytes = (Get-Item -LiteralPath $dll).Length; ClearSeconds = $clearSeconds
        ColdLoadMs = $cold.LoadMs; ColdCallMs = $cold.CallMs; ColdVolumeReadBytes = $cold.VolumeReadBytes; ColdWallMs = $cold.WallMs
        WarmLoadMs = $warm.LoadMs; WarmCallMs = $warm.CallMs; WarmVolumeReadBytes = $warm.VolumeReadBytes; WarmWallMs = $warm.WallMs
        VersionOk = ($cold.Version -eq $warm.Version -and $cold.Version.Length -eq 64)
    }
}

$rows = New-Object System.Collections.Generic.List[object]
try {
    # 使い回す DLL（old）を条件ごとに 1 回ビルドし、Defender の検査が落ち着くまで待つ
    $old = @{}
    foreach ($c in $conditions) {
        $dll = Join-Path $c.Dir "old\core.dll"
        $b = buildNativeDll $dll ("old-" + $c.Name) $PadMethods
        if ($b.ExitCode -ne 0) { throw "ビルドに失敗しました: $($b.Output)" }
        $old[$c.Name] = $dll
    }
    [void](waitVolumeQuiet $volume 60)
    # 1 回空読みして、powershell.exe の最初の起動の重さを計測から外す
    [void](invokeLoadChild $old[$conditions[0].Name])

    for ($i = 1; $i -le $Rounds; $i++) {
        $order = $(if ($i % 2 -eq 1) { $conditions } else { @($conditions)[($conditions.Count - 1)..0] })
        $kinds = $(if ($i % 2 -eq 1) { @("new", "old") } else { @("old", "new") })
        foreach ($c in $order) {
            foreach ($kind in $kinds) {
                if ($kind -eq "new") {
                    $dll = Join-Path $c.Dir "new-$i\core.dll"
                    $b = buildNativeDll $dll ("{0}-{1}-{2}" -f $c.Name, $i, [guid]::NewGuid().ToString("N")) $PadMethods
                    if ($b.ExitCode -ne 0) { throw "ビルドに失敗しました: $($b.Output)" }
                    # ビルドの直後の検査（書き込みの後の走査）が終わるのを少し待つ
                    Start-Sleep -Seconds 2
                    $rows.Add((measureOnce $c "new" $i $dll $b))
                } else {
                    $rows.Add((measureOnce $c "old" $i $old[$c.Name] $null))
                }
                $last = $rows[$rows.Count - 1]
                Write-Information ("{0}/{1}/{2} r{3}: cold LoadFrom {4} ms (call {5} ms, volume read {6:N0} KB) / warm {7} ms / build {8} ms" -f $Phase, $c.Name, $kind, $i, $last.ColdLoadMs, $last.ColdCallMs, ([double]$last.ColdVolumeReadBytes / 1KB), $last.WarmLoadMs, $last.BuildMs) -InformationAction Continue
            }
        }
    }
} finally {
    $state = getDefenderState
    $excludedState = [ordered]@{}
    foreach ($c in $conditions) { $excludedState[$c.Name] = testWorkExcluded $state $c.Dir }
    if ($addedExclusion) { try { Remove-MpPreference -ExclusionPath $addedExclusion -ErrorAction Stop } catch { Write-Warning "除外を外せませんでした: $($_.Exception.Message)" } }
    $result = [ordered]@{
        Phase = $Phase; Rounds = $Rounds; Volume = $volume
        RealTimeProtectionEnabled = $state.RealTimeProtectionEnabled
        LikeDefault = (testDefenderLikeDefault $state)
        ConditionExcluded = $excludedState
        Rows = $rows.ToArray()
    }
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText((Join-Path $Out "load-$Phase.json"), ($result | ConvertTo-Json -Depth 5), $utf8)
}
# 最後に呼んだ子の終了コードを、この段の結果にしない
exit 0
