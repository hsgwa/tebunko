# Defender のリアルタイム保護を読む・有効にする部品。perf.yml の enable_defender.ps1・measure_perf.ps1 と、gram.yml の measure_gram.ps1 -Stage defenderon が読み込む。
# 設定を変えるのは CI の実行機（GitHub のホストのランナー）の上だけ。利用者の PC の既定に近づける方向（リアルタイム保護・ダウンロードしたファイルの検査（IOAV）・振る舞いの監視・
# スクリプトの検査をすべて有効にし、作業フォルダを含む除外を外す）にだけ変え、弱める方向の変更はしない。
# 手元の PC では設定を読みも書きもしない（呼ぶ側が isCiRunner で確かめる）。

function isCiRunner {
    # GitHub のホストのランナーの上か
    return ($env:GITHUB_ACTIONS -eq "true" -and $env:RUNNER_ENVIRONMENT -eq "github-hosted")
}

function getDefenderState {
    # 今の状態（読めなければ Error だけ）
    try {
        $computer = Get-MpComputerStatus
        $preference = Get-MpPreference
        return [ordered]@{
            RealTimeProtectionEnabled = $computer.RealTimeProtectionEnabled
            AMServiceEnabled          = $computer.AMServiceEnabled
            AntivirusEnabled          = $computer.AntivirusEnabled
            IoavProtectionEnabled     = $computer.IoavProtectionEnabled
            BehaviorMonitorEnabled    = $computer.BehaviorMonitorEnabled
            DisableRealtimeMonitoring = $preference.DisableRealtimeMonitoring
            DisableIOAVProtection     = $preference.DisableIOAVProtection
            DisableBehaviorMonitoring = $preference.DisableBehaviorMonitoring
            DisableScriptScanning     = $preference.DisableScriptScanning
            ExclusionPath             = @($preference.ExclusionPath | ForEach-Object { [string]$_ })
            ExclusionExtension        = @($preference.ExclusionExtension | ForEach-Object { [string]$_ })
            ExclusionProcess          = @($preference.ExclusionProcess | ForEach-Object { [string]$_ })
        }
    } catch { return [ordered]@{ Error = $_.Exception.Message } }
}

function testExclusionCovers {
    # 除外の道（D:\ や D:\a など）が、調べるフォルダを含むか
    param ([string]$exclusion, [string]$target)
    $trimmed = $exclusion.TrimEnd('\')
    if ($trimmed.Length -eq 0) { return $false }
    return ($target.Equals($trimmed, [System.StringComparison]::OrdinalIgnoreCase) -or $target.StartsWith($trimmed + "\", [System.StringComparison]::OrdinalIgnoreCase))
}

function testWorkExcluded {
    # 状態の除外の一覧が、作業フォルダを含むか（一覧が読めなければ $null）
    param ($state, [string]$work)
    if (!$state -or !$state.Contains("ExclusionPath")) { return $null }
    $target = [System.IO.Path]::GetFullPath($work).TrimEnd('\')
    foreach ($exclusion in @($state.ExclusionPath)) {
        # 管理者でないと一覧の代わりに「N/A: ...」が返る
        if ([string]$exclusion -like "N/A*") { return $null }
        if (testExclusionCovers $exclusion $target) { return $true }
    }
    return $false
}

function testDefenderLikeDefault {
    # 状態が「利用者の PC の既定」に近いか: リアルタイム保護が有効で、IOAV・振る舞いの監視・スクリプトの検査のどれも無効にしていない（設定）、
    # かつ、実際に IOAV と振る舞いの監視が動いている（Get-MpComputerStatus の IoavProtectionEnabled・BehaviorMonitorEnabled。読めなかった項目は見ない）
    param ($state)
    if (!$state -or !$state.Contains("RealTimeProtectionEnabled")) { return $false }
    $settings = ($state.RealTimeProtectionEnabled -eq $true -and $state.DisableIOAVProtection -eq $false -and $state.DisableBehaviorMonitoring -eq $false -and $state.DisableScriptScanning -eq $false)
    $running = $true
    foreach ($name in @("IoavProtectionEnabled", "BehaviorMonitorEnabled")) { if ($state.Contains($name) -and $null -ne $state[$name] -and $state[$name] -ne $true) { $running = $false } }
    return ($settings -and $running)
}

function enableDefenderRealtime {
    # リアルタイム保護・IOAV・振る舞いの監視・スクリプトの検査を有効にし、作業フォルダを含む除外（実行機の初期設定は D:\ と C:\ を除外している）を外す。
    # 変えた後に wait（既定は 5 秒待つ。perf.yml はボリュームの読みが落ち着くまで待つ）を呼び、その結果（Wait）と前後の状態を返す。
    # Ok は「後の状態が利用者の PC の既定に近く（testDefenderLikeDefault）、作業フォルダが除外に含まれない」こと
    param ([string]$work, [scriptblock]$wait = { Start-Sleep -Seconds 5 })
    $before = getDefenderState
    $messages = New-Object System.Collections.ArrayList
    # 1 つずつ変える（1 つが変えられなくても、ほかは有効にする）
    foreach ($name in @("DisableRealtimeMonitoring", "DisableIOAVProtection", "DisableBehaviorMonitoring", "DisableScriptScanning")) {
        $arguments = @{ $name = $false; ErrorAction = "Stop" }
        try { Set-MpPreference @arguments } catch { [void]$messages.Add(("{0}: {1}" -f $name, $_.Exception.Message)) }
    }
    $target = [System.IO.Path]::GetFullPath($work).TrimEnd('\')
    $removed = New-Object System.Collections.ArrayList
    $removeMessages = New-Object System.Collections.ArrayList
    if ($before.Contains("ExclusionPath")) {
        foreach ($exclusion in $before.ExclusionPath) {
            if (!(testExclusionCovers $exclusion $target)) { continue }
            try {
                Remove-MpPreference -ExclusionPath $exclusion -ErrorAction Stop
                [void]$removed.Add($exclusion)
            } catch { [void]$removeMessages.Add(("{0}: {1}" -f $exclusion, $_.Exception.Message)) }
        }
    }
    $waited = & $wait
    $after = getDefenderState
    $stillCovered = testWorkExcluded $after $work
    $ok = ((testDefenderLikeDefault $after) -and $stillCovered -eq $false)
    return [ordered]@{ Ok = $ok; WorkFolderExcludedAfter = $stillCovered; RemovedExclusions = $removed.ToArray(); RemoveMessages = $removeMessages.ToArray(); Before = $before; SetMessage = ($messages -join " / "); After = $after; Wait = $waited }
}

function formatDefenderCondition {
    # 結果の「環境」に出す 1 語（リアルタイム保護・利用者の PC の既定に近いか・作業フォルダが除外に入っているか）。likeDefault が $null なら既定かは書かない
    param ([string]$realtime, $workExcluded, $likeDefault = $null)
    if ($realtime -eq "True") {
        $parts = New-Object System.Collections.Generic.List[string]
        if ($likeDefault -eq $true) { $parts.Add("既定に近い") } elseif ($likeDefault -eq $false) { $parts.Add("IOAV などの一部が無効") }
        if ($workExcluded -eq $true) { $parts.Add("作業フォルダは除外") } elseif ($workExcluded -eq $false) { $parts.Add("作業フォルダの除外なし") } else { $parts.Add("除外は不明") }
        return "有効（$($parts -join '・')）"
    }
    if ($realtime -eq "False") { return "無効" }
    return "不明"
}
