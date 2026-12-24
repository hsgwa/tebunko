# temporary probe: from the search screen being shown to the search button being enabled, measured from outside (no trace needed)
param ([string]$Work, [string]$Out, [int[]]$Rows = @(5400, 54000), [int]$Count = 5)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
$ae = [Windows.Automation.AutomationElement]
$utf8 = New-Object System.Text.UTF8Encoding($true)
$plain = New-Object System.Text.UTF8Encoding($false)
. "$PWD\target\scripts\shared\core\paths.ps1"
. "$PWD\target\scripts\tebunko\core\paths.ps1"
$statusKey = ${statusFolderKey}; $columns = ${statusColumns}; $done = ${stateDone}

function writeStatus ([int]$n) {
    $w = New-Object System.IO.StreamWriter((Join-Path $Work "store\ingest_status.tsv"), $false, $utf8)
    $w.Write("$statusKey`tC:\data\perfdata`tperfdata`r`n")
    $w.Write(($columns -join "`t") + "`r`n")
    for ($i = 0; $i -lt $n; $i++) {
        $w.Write(("perfdata\dept{0:000}\year{1:0000}\book{2:000000}.xlsx`t2026/10/01 10:00:00`t123456`t{3}`t3`t2026/11/01 12:00:00`t`t9`r`n" -f ($i % 60), (2015 + $i % 10), $i, $done))
    }
    $w.Dispose()
}

function byId ([string]$id) { return New-Object Windows.Automation.PropertyCondition($ae::AutomationIdProperty, $id) }

function measureOnce ([string]$dir) {
    $command = "& '$dir\scripts\tebunko\gui.ps1'"
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $p = Start-Process powershell.exe -ArgumentList @("-NoProfile", "-STA", "-ExecutionPolicy", "RemoteSigned", "-Command", $command) -PassThru -WindowStyle Hidden
    $null = $p.Handle
    $shown = $null; $ready = $null; $window = $null; $box = $null; $button = $null
    try {
        while ($watch.Elapsed.TotalSeconds -lt 90 -and -not $p.HasExited -and $null -eq $ready) {
            try {
                if ($null -eq $window) {
                    $mine = New-Object Windows.Automation.PropertyCondition($ae::ProcessIdProperty, $p.Id)
                    foreach ($top in @($ae::RootElement.FindAll("Children", $mine) | ForEach-Object { $_ })) {
                        if ($top.FindFirst("Descendants", (byId "NavList"))) { $window = $top }
                    }
                } elseif ($null -eq $button) {
                    $box = $window.FindFirst("Descendants", (byId "WordBox"))
                    if ($box) {
                        $shown = $watch.Elapsed.TotalMilliseconds
                        $box.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue("zzqxzzqx")
                        $button = $window.FindFirst("Descendants", (byId "SearchButton"))
                    }
                } elseif ($button.Current.IsEnabled) {
                    $ready = $watch.Elapsed.TotalMilliseconds
                }
            } catch { $null = $_ }
            Start-Sleep -Milliseconds 20
        }
    } finally {
        if (-not $p.HasExited) {
            [void]$p.CloseMainWindow()
            if (-not $p.WaitForExit(20000)) { $p.Kill(); [void]$p.WaitForExit(10000) }
        }
    }
    return @{ Shown = $shown; Ready = $ready }
}

function median ([double[]]$v) { $s = @($v | Sort-Object); return $s[[int][Math]::Floor($s.Count / 2)] }

$temp = Join-Path ([IO.Path]::GetTempPath()) ("ready-" + [guid]::NewGuid().ToString("N"))
$env:TEBUNKO_DEFAULT_WORKSPACE = Join-Path $temp "default_workspace"
[void][IO.Directory]::CreateDirectory($env:TEBUNKO_DEFAULT_WORKSPACE)
$sides = @(@("old", "base"), @("main", "tool"), @("new", "target"))
foreach ($s in $sides) {
    [void][IO.Directory]::CreateDirectory("$temp\$($s[0])")
    Copy-Item -LiteralPath "$PWD\$($s[1])\scripts" -Destination "$temp\$($s[0])\scripts" -Recurse
    [IO.File]::WriteAllText("$temp\$($s[0])\setting.config", (ConvertTo-Json @{ workspaceFolder = $Work }), $plain)
}
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("cpu: $((Get-CimInstance Win32_Processor | Select-Object -First 1).Name)")
$lines.Add("")
$lines.Add("| rows | side | shown (ms) | shown to ready (ms) | max | start to ready (ms) | ok | raw waits |")
$lines.Add("|---:|---|---:|---:|---:|---:|---:|---|")
foreach ($n in $Rows) {
    writeStatus $n
    $all = @{ old = @(); main = @(); new = @() }
    for ($i = 0; $i -le $Count; $i++) {
        $order = if ($i % 2) { $sides } else { @($sides[2], $sides[1], $sides[0]) }
        foreach ($s in $order) {
            $r = measureOnce "$temp\$($s[0])"
            if ($i -gt 0) { $all[$s[0]] += $r }   # round 0 warms up
        }
    }
    foreach ($s in $sides) {
        $ok = @($all[$s[0]] | Where-Object { $null -ne $_.Ready })
        if ($ok.Count -eq 0) { $lines.Add("| $n | $($s[0]) | - | - | - | - | 0 | |"); continue }
        $wait = @($ok | ForEach-Object { $_.Ready - $_.Shown })
        $lines.Add(("| {0} | {1} | {2:0} | {3:0} | {4:0} | {5:0} | {6} | {7} |" -f $n, $s[0], (median @($ok | ForEach-Object { $_.Shown })), (median $wait), ($wait | Measure-Object -Maximum).Maximum, (median @($ok | ForEach-Object { $_.Ready })), $ok.Count, (($wait | ForEach-Object { "{0:0}" -f $_ }) -join " ")))
    }
}
[void][IO.Directory]::CreateDirectory($Out)
[IO.File]::WriteAllLines((Join-Path $Out "startup.md"), $lines, $utf8)
$lines.ToArray()
