# Defender のリアルタイム保護を読む・有効にする部品。perf.yml の enable_defender.ps1・measure_perf.ps1 と、gram.yml の measure_gram.ps1 -Stage defenderon が読み込む。
# 設定を変えるのは CI の実行機（GitHub のホストのランナー）の上だけ。保護を強める方向（リアルタイム保護を有効にする・作業フォルダを含む除外を外す）にだけ変え、弱める方向の変更はしない。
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
            DisableRealtimeMonitoring = $preference.DisableRealtimeMonitoring
            DisableIOAVProtection     = $preference.DisableIOAVProtection
            DisableBehaviorMonitoring = $preference.DisableBehaviorMonitoring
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

function enableDefenderRealtime {
    # リアルタイム保護を有効にし、作業フォルダを含む除外（実行機の初期設定は D:\ と C:\ を除外している）を外す。前後の状態を返す。
    # Ok は「後の状態でリアルタイム保護が有効で、作業フォルダが除外に含まれない」こと
    param ([string]$work, [int]$waitSeconds = 5)
    $before = getDefenderState
    $message = ""
    try {
        Set-MpPreference -DisableRealtimeMonitoring $false -ErrorAction Stop
    } catch { $message = $_.Exception.Message }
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
    if ($waitSeconds -gt 0) { Start-Sleep -Seconds $waitSeconds }
    $after = getDefenderState
    $stillCovered = testWorkExcluded $after $work
    $ok = ($after.Contains("RealTimeProtectionEnabled") -and $after.RealTimeProtectionEnabled -eq $true -and $stillCovered -eq $false)
    return [ordered]@{ Ok = $ok; WorkFolderExcludedAfter = $stillCovered; RemovedExclusions = $removed.ToArray(); RemoveMessages = $removeMessages.ToArray(); Before = $before; SetMessage = $message; After = $after }
}

function formatDefenderCondition {
    # 結果の「環境」に出す 1 語（リアルタイム保護と、作業フォルダが除外に入っているか）
    param ([string]$realtime, $workExcluded)
    if ($realtime -eq "True") {
        if ($workExcluded -eq $true) { return "有効（作業フォルダは除外）" }
        if ($workExcluded -eq $false) { return "有効（作業フォルダの除外なし）" }
        return "有効（除外は不明）"
    }
    if ($realtime -eq "False") { return "無効" }
    return "不明"
}
