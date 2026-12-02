# ボリュームが物理的に読んだ量を数える部品。Defender を有効にした後の待ち（enable_defender.ps1）と、冷えた 1 回目の指標（cold_cache.ps1）が使う。
# 共有の側の検索（perf.yml の入力 share）も、共有の元のフォルダのボリュームで数える。
# 数えは Win32_PerfRawData_PerfDisk_LogicalDisk の DiskReadBytesPersec（生の値は起動からの累計のバイト数）。OS のキャッシュから返した読みは入らない。

function getVolumeName([string]$path, [scriptblock]$sharePath = { param ($name) getLocalSharePath $name }) {
    # パスのボリュームの名前（Win32_PerfRawData_PerfDisk_LogicalDisk の Name。例 D:）。
    # この PC のホスト名の UNC（\\<ホスト名>\<共有>\…。perf.yml の入力 share）なら、共有の元のフォルダのボリューム（共有の側の検索でも、冷えた 1 回目の割合を数えるため）。
    # どちらでもなければ空
    $root = [System.IO.Path]::GetPathRoot([System.IO.Path]::GetFullPath($path))
    if ($root -match '^([A-Za-z]:)\\?$') { return $Matches[1].ToUpperInvariant() }
    if ($root -match '^\\\\([^\\]+)\\([^\\]+)$') {
        $server = $Matches[1]
        $share = $Matches[2]
        if ($env:COMPUTERNAME -and $server -ieq $env:COMPUTERNAME) {
            $local = & $sharePath $share
            if ($local -and $local -match '^[A-Za-z]:') { return getVolumeName $local }
        }
    }
    return ""
}

function getLocalSharePath([string]$name) {
    # この PC の共有の元のフォルダ。無い・読めなければ $null
    try {
        $s = @(Get-CimInstance Win32_Share -Filter ("Name='{0}'" -f $name.Replace("\", "\\").Replace("'", "\'")) -ErrorAction Stop) | Select-Object -First 1
        if ($s) { return [string]$s.Path }
    } catch { return $null }
    return $null
}

function getVolumeReadBytes([string]$volume) {
    # ボリュームが物理的に読んだ累計（バイト）。読めなければ $null
    if (!$volume) { return $null }
    try { return [double](Get-CimInstance Win32_PerfRawData_PerfDisk_LogicalDisk -Filter "Name='$volume'" -ErrorAction Stop).DiskReadBytesPersec } catch { return $null }
}

function waitVolumeQuiet {
    # ボリュームの読みが落ち着くまで待つ（1 秒ごとの読みが quietBytesPerSecond 未満の秒が quietSeconds 続いたら終わり。maxSeconds で打ち切る）。
    # 待った秒・落ち着いたか・最後の 1 秒の読みを返す。読みの数えが読めなければ、fallbackSeconds 秒だけ待って Settled = $null を返す
    param (
        [string]$volume,
        [int]$maxSeconds = 120,
        [double]$quietBytesPerSecond = 1MB,
        [int]$quietSeconds = 5,
        [scriptblock]$readBytes = { param ($v) getVolumeReadBytes $v },
        [scriptblock]$sleep = { Start-Sleep -Seconds 1 },
        [int]$fallbackSeconds = 5
    )
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $previous = & $readBytes $volume
    if ($null -eq $previous) {
        for ($i = 0; $i -lt $fallbackSeconds; $i++) { & $sleep }
        return [ordered]@{ Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 1); Settled = $null; LastBytesPerSecond = $null }
    }
    $quiet = 0
    $last = $null
    for ($i = 0; $i -lt $maxSeconds; $i++) {
        & $sleep
        $now = & $readBytes $volume
        # 途中で読めなくなったときは、それまで待った分で終える
        if ($null -eq $now) { return [ordered]@{ Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 1); Settled = $null; LastBytesPerSecond = $last } }
        $last = $now - $previous
        $previous = $now
        if ($last -lt $quietBytesPerSecond) { $quiet++ } else { $quiet = 0 }
        if ($quiet -ge $quietSeconds) { return [ordered]@{ Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 1); Settled = $true; LastBytesPerSecond = $last } }
    }
    return [ordered]@{ Seconds = [Math]::Round($watch.Elapsed.TotalSeconds, 1); Settled = $false; LastBytesPerSecond = $last }
}
