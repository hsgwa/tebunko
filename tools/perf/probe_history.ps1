# temporary probe: startup marks for a series of commits on one machine, all commits alternated in each round
param ([string]$Work, [string]$Out, [int]$Rows = 5400, [int]$Count = 4, [int]$Step = 5)
$ErrorActionPreference = "Stop"
# dot-sourcing the script below resets $Out, $Count and other parameters of the same name
$resultDir = $Out; $rounds = $Count
. "$PSScriptRoot\measure_startup.ps1"
if (-not $resultDir) { throw "-Out is empty." }
[void][IO.Directory]::CreateDirectory($resultDir)
$utf8 = New-Object System.Text.UTF8Encoding($true)
$plain = New-Object System.Text.UTF8Encoding($false)
. "$PWD\target\scripts\shared\core\paths.ps1"
. "$PWD\target\scripts\tebunko\core\paths.ps1"
$w = New-Object System.IO.StreamWriter((Join-Path $Work "store\ingest_status.tsv"), $false, $utf8)
$w.Write("${statusFolderKey}`tC:\data\perfdata`tperfdata`r`n")
$w.Write((${statusColumns} -join "`t") + "`r`n")
for ($i = 0; $i -lt $Rows; $i++) {
    $w.Write(("perfdata\dept{0:000}\year{1:0000}\book{2:000000}.xlsx`t2026/10/01 10:00:00`t123456`t{3}`t3`t2026/11/01 12:00:00`t`t9`r`n" -f ($i % 60), (2015 + $i % 10), $i, ${stateDone}))
}
$w.Dispose()

$temp = Join-Path $env:RUNNER_TEMP "history"
[void][IO.Directory]::CreateDirectory("$temp\default_workspace")
$ErrorActionPreference = "Continue"
& git init -q "$temp\repo"
& git -C "$temp\repo" fetch -q "https://github.com/hsgwa/tebunko.git" main 2>$null
$first = "0bcfbf36"   # the trace marks exist from this commit on
$shas = @(& git -C "$temp\repo" log --reverse --format=%H "$first^..FETCH_HEAD" -- scripts)
$pick = @(for ($i = 0; $i -lt $shas.Count; $i += $Step) { $shas[$i] })
if ($pick[-1] -ne $shas[-1]) { $pick += $shas[-1] }
$points = New-Object System.Collections.Generic.List[object]
foreach ($sha in $pick) {
    $name = $sha.Substring(0, 8)
    & git -C "$temp\repo" worktree add -q --detach "$temp\$name" $sha 2>$null
    $points.Add(@{ Name = $name; Dir = "$temp\$name"; Runs = @(); Title = [string](& git -C "$temp\repo" log -1 --format=%ad --date=short $sha) })
}
# the last point again with the DLL (built by the workflow in target)
Copy-Item -LiteralPath $points[$points.Count - 1].Dir -Destination "$temp\withdll" -Recurse
Copy-Item -LiteralPath "$PWD\target\scripts\native\tebunko.core.dll" -Destination "$temp\withdll\scripts\native\"
$points.Add(@{ Name = "withdll"; Dir = "$temp\withdll"; Runs = @(); Title = "last + DLL" })
$ErrorActionPreference = "Stop"
foreach ($p in $points) {
    [IO.File]::WriteAllText("$($p.Dir)\setting.config", (ConvertTo-Json @{ workspaceFolder = $Work }), $plain)
    $files = @(Get-ChildItem -LiteralPath "$($p.Dir)\scripts" -Recurse -Filter *.ps1)
    $p.Kb = [int](($files | Measure-Object Length -Sum).Sum / 1KB)
}
for ($r = 0; $r -le $rounds; $r++) {
    $order = @($points.ToArray()); if ($r % 2) { [array]::Reverse($order) }
    foreach ($p in $order) {
        $run = invokeStartupMeasure $p.Dir "zzqxzzqx" (Join-Path $Work "trace") "$temp\default_workspace" 60
        if ($r -gt 0) { $p.Runs += $run }
    }
}
$keys = "01 PowerShell の起動", "stepSplash 5", "stepSplash 50", "stepSplash 55", "stepSplash 70", "stepSplash 80", "stepSplash 90", "stepSplash 95", "04 画面の組み立て（Loaded）", "05 窓が出る（ContentRendered）", "06 起動時の読み込み（画面のスレッドの分）", "07 インデックスのツリーが画面に入る"
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("cpu: $((Get-CimInstance Win32_Processor | Select-Object -First 1).Name)  (elapsed ms, median)")
$lines.Add("")
$lines.Add("| commit | date | ps1 KB | ps | wpf 5 | lib 50 | 55 | 70 | 80 | 90 | 95 | loaded | shown | work | tree | ok |")
$lines.Add("|---|---|" + ("---:|" * 14))
foreach ($p in $points) {
    $cells = foreach ($k in $keys) {
        $v = @($p.Runs | Where-Object { $_.Markers.ContainsKey($k) } | ForEach-Object { [double]$_.Markers[$k] } | Sort-Object)
        if ($v.Count) { "{0:0}" -f (($v[[int][Math]::Floor(($v.Count - 1) / 2)] + $v[[int][Math]::Floor($v.Count / 2)]) / 2) } else { "-" }
    }
    $lines.Add("| $($p.Name) | $($p.Title) | $($p.Kb) | $($cells -join ' | ') | $(@($p.Runs | Where-Object { -not $_.Failed }).Count) |")
}
[IO.File]::WriteAllLines((Join-Path $resultDir "startup.md"), $lines, $utf8)
$lines.ToArray()
