# temporary probe: startup marks broken down by file and by startup step, the first traced commit against the last one
param ([string]$Work, [string]$Out, [int]$Rows = 5400, [int]$Count = 7)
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

$temp = Join-Path $env:RUNNER_TEMP "detail"
[void][IO.Directory]::CreateDirectory("$temp\default_workspace")
$ErrorActionPreference = "Continue"
& git init -q "$temp\repo"
& git -C "$temp\repo" fetch -q "https://github.com/hsgwa/tebunko.git" main 2>$null
foreach ($s in @(@("old", "0bcfbf36"), @("head", "FETCH_HEAD"))) { & git -C "$temp\repo" worktree add -q --detach "$temp\src-$($s[0])" $s[1] 2>$null }
$ErrorActionPreference = "Stop"

function editFile ([string]$path, [string]$pattern, [string]$with, [int]$atLeast = 1) {
    $text = [IO.File]::ReadAllText($path)
    $hits = [regex]::Matches($text, $pattern).Count
    if ($hits -lt $atLeast) { throw "pattern not found ($hits): $path $pattern" }
    [IO.File]::WriteAllText($path, [regex]::Replace($text, $pattern, $with), $utf8)
}

$variants = @("old", "head", "old-quiet", "head-quiet", "head-noprewarm")
$runs = @{}
foreach ($v in $variants) {
    $dir = "$temp\$v"; $runs[$v] = @()
    Copy-Item -LiteralPath "$temp\src-$(($v -split '-')[0])\scripts" -Destination "$dir\scripts" -Recurse
    [IO.File]::WriteAllText("$dir\setting.config", (ConvertTo-Json @{ workspaceFolder = $Work }), $plain)
    $ui = "$dir\scripts\tebunko\ui"
    foreach ($f in "gui_main.ps1", "shell\screens.ps1") {
        editFile "$ui\$f" '(?m)^(\s*\. \(\[WildcardPattern\]::Escape\("\$TebunkoDir[^"\r\n]*?([^\\"\r\n]+\\[^\\"\r\n]+)\.ps1".*?)(\r?)$' '$1; markTrace "startup" "f $2"$3' 5
    }
    editFile "$ui\shell\regions.ps1" '(?m)^(\s*)(\$taskbar = )' '$1markTrace "startup" "x regions xaml"; $2'
    editFile "$ui\shell\startup.ps1" '(?m)^(\s{8,12}(resetFileWatches|loadTargets|refreshIndexingState|loadIndexTree|updateSearchButton|refreshIndexSummary|updateIndexLocationView|refreshLegacyIndexMessage|ensureNetworkDriveCache|startLeftoverCheck|startOldSystemIndexRemoval|startNativeStatusCheck))[ \t]*(\r?)$' '$1; markTrace "startup" "w $2"$3' 8
    editFile "$ui\shell\startup.ps1" '(?m)^(    function loadStartupData \{)(\r?)$' '$1 markTrace "startup" "w begin"$2'
    $service = "$dir\scripts\tebunko\search\search_service.ps1"
    # quiet: the search thread starts loading only after the window is up; noprewarm: it loads but does no empty search
    if ($v -like "*-quiet") { editFile $service 'joinWorkerScript \$this\.LibLoad\.Prelude' 'joinWorkerScript ("Start-Sleep 12; " + $$this.LibLoad.Prelude)' }
    if ($v -like "*-noprewarm") { editFile $service 'if \(\$null -ne \$prewarm\) \{' 'if ($$false) {' }
}
for ($r = 0; $r -le $rounds; $r++) {
    $order = @($variants); if ($r % 2) { [array]::Reverse($order) }
    foreach ($v in $order) {
        $run = invokeStartupMeasure "$temp\$v" "zzqxzzqx" (Join-Path $Work "trace") "$temp\default_workspace" 60
        if ($r -gt 0 -and $run.Markers.ContainsKey("06 起動時の読み込み（画面のスレッドの分）")) { $runs[$v] += $run }
    }
}

function median ([double[]]$v) { $s = @($v | Sort-Object); return ($s[[int][Math]::Floor(($s.Count - 1) / 2)] + $s[[int][Math]::Floor($s.Count / 2)]) / 2 }
$skip = "08 検索の司令の用意が済む", "窓の最長の止まり", "09 検索の送り", "10 表に最初の行が出る", "11 総数が決まる"
$parts = @{}; $names = New-Object System.Collections.Generic.List[string]
foreach ($v in @("head", "old", "old-quiet", "head-quiet", "head-noprewarm")) {
    $parts[$v] = @{}
    foreach ($run in $runs[$v]) {
        $before = 0.0
        foreach ($m in @($run.Markers.GetEnumerator() | Where-Object { $skip -notcontains $_.Key } | Sort-Object { [double]$_.Value })) {
            if (-not $parts[$v].ContainsKey($m.Key)) { $parts[$v][$m.Key] = New-Object System.Collections.Generic.List[double] }
            $parts[$v][$m.Key].Add([double]$m.Value - $before); $before = [double]$m.Value
            if (-not $names.Contains($m.Key)) { $names.Add($m.Key) }
        }
    }
}
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("cpu: $((Get-CimInstance Win32_Processor | Select-Object -First 1).Name), logical processors: $([Environment]::ProcessorCount), runs: $(@($variants | ForEach-Object { "$_=$($runs[$_].Count)" }) -join ' ')")
foreach ($table in "elapsed", "length") {
    $lines.Add(""); $lines.Add("## $table (ms, median)"); $lines.Add("| mark | $($variants -join ' | ') |"); $lines.Add("|---|" + ("---:|" * $variants.Count))
    foreach ($n in $(if ($table -eq "elapsed") { @("stepSplash 5", "stepSplash 50", "stepSplash 55", "stepSplash 80", "stepSplash 90", "stepSplash 95", "04 画面の組み立て（Loaded）", "05 窓が出る（ContentRendered）", "06 起動時の読み込み（画面のスレッドの分）", "07 インデックスのツリーが画面に入る") } else { $names })) {
        $cells = foreach ($v in $variants) {
            $x = if ($table -eq "elapsed") { @($runs[$v] | Where-Object { $_.Markers.ContainsKey($n) } | ForEach-Object { [double]$_.Markers[$n] }) } elseif ($parts[$v].ContainsKey($n)) { $parts[$v][$n].ToArray() } else { @() }
            if (@($x).Count) { "{0:0}" -f (median $x) } else { "-" }
        }
        $lines.Add("| $n | $($cells -join ' | ') |")
    }
}
[IO.File]::WriteAllLines((Join-Path $resultDir "startup.md"), $lines, $utf8)
$lines.ToArray()
