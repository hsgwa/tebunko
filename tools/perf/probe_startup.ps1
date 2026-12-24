# temporary probe: startup to first search, base and target alternated on one machine
param ([string]$Work, [string]$Out, [int]$Rows, [int]$Count = 5)
$ErrorActionPreference = "Stop"
$utf8 = New-Object System.Text.UTF8Encoding($true)
$name = "perfdata"
$status = Join-Path $Work "store\ingest_status.tsv"
# the header and the state words come from the product
. "$PWD\target\scripts\shared\core\paths.ps1"
. "$PWD\target\scripts\tebunko\core\paths.ps1"
$w = New-Object System.IO.StreamWriter($status, $false, $utf8)
$w.Write("${statusFolderKey}`tC:\data\perfdata`t$name`r`n")
$w.Write((${statusColumns} -join "`t") + "`r`n")
for ($i = 0; $i -lt $Rows; $i++) {
    $w.Write(("{0}\dept{1:000}\year{2:0000}\book{3:000000}.xlsx`t2026/10/01 10:00:00`t123456`t{4}`t3`t2026/11/01 12:00:00`t`t9`r`n" -f $name, ($i % 60), (2015 + $i % 10), $i, ${stateDone}))
}
$w.Dispose()
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("status rows: $Rows, bytes: $((Get-Item $status).Length), cpu: $((Get-CimInstance Win32_Processor | Select-Object -First 1).Name)")
$part = {
    param ($root, $work)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    . "$root\scripts\shared\shared.ps1"; . "$root\scripts\tebunko\core\settings.ps1"; . "$root\scripts\tebunko\lib.ps1"
    "lib load`t$($sw.ElapsedMilliseconds)"
    $ws = [Workspace]::new($work)
    foreach ($n in 1..2) {
        $sw.Restart(); $s = readStatusFile $ws.StatusFile; "readStatusFile #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void](getIndexStats $s.Rows); "getIndexStats #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void](getIndexingState -path $ws.StatusFile); "getIndexingState #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void]@(getWorkspaceIndexFolders $ws); "getWorkspaceIndexFolders #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void](getWorkspaceIndexFormat $ws); "getWorkspaceIndexFormat #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void](getIndexTreeData $ws.IndexDir $ws.StatusFile ${settingsFile} @()); "getIndexTreeData #$n`t$($sw.ElapsedMilliseconds)"
        $sw.Restart(); [void](getIndexSummary @($ws.IndexDir)); "getIndexSummary #$n`t$($sw.ElapsedMilliseconds)"
    }
}
foreach ($way in "now", "shared", "shared", "now", "now", "shared") {
    $lines.Add("## window: $way")
    foreach ($l in @(& powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File .\tool\tools\perf\probe_window.ps1 -Root "$PWD\target" -Way $way)) { $lines.Add("- $l") }
}
foreach ($side in "base", "target") {
    $lines.Add("## parts: $side")
    $f = Join-Path $env:RUNNER_TEMP "parts.ps1"
    [IO.File]::WriteAllText($f, $part.ToString(), $utf8)
    foreach ($l in @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $f "$PWD\$side" $Work)) { $lines.Add("- $l") }
}
foreach ($round in 1, 2) {
    foreach ($side in $(if ($round -eq 1) { "base", "target" } else { "target", "base" })) {
        $lines.Add("# $side round $round")
        $lines.Add([string](& powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "& '.\tool\tools\perf\measure_startup.ps1' -Tool '$PWD\$side' -Workspace '$Work' -Words 'zzqxzzqx' -Count $Count" | Out-String))
    }
}
[void][IO.Directory]::CreateDirectory($Out)
[IO.File]::WriteAllLines((Join-Path $Out "startup.md"), $lines, $utf8)
$lines.ToArray()
