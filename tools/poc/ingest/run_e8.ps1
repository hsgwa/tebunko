# PoC: 取り込みは 1 時間に届くか。製品の取り込みの流れで、今の製品（.docx）と、C# の読み手をつないだ形（.xlsx）を、
# スレッドの数を変えて測り、1 件の内訳・CPU（コア秒）・司令の分・GC を出して 5.4 万件に伸ばす。測る 1 回ごとに新しいプロセス（measure_ingest_poc.ps1）。
#   1. 今の製品（-Docx の標本・形 -ProductVariants）を、-ProductThreads の各スレッド数で 1 回ずつ（形の順はスレッド数ごとに入れ替える）
#   2. PoC の形（-Variants。既定 xlsx-fix・xlsx-fix-publish）を、-Threads の各スレッド数で -Rounds 組。組ごとに形の順とスレッド数の順を入れ替える（奇数の組は 前 → 後、偶数の組は 後 → 前）
#   3. 参考: 最後の形で、標本のフォルダを -Split 個に分け、スレッド 1 本のプロセスを -Split 個同時に動かす（抽出を別のプロセスにしたときに GC が分かれて伸びるか）
#   4. -Full（measure_publish_full.ps1 の結果）があれば、5.4 万冊のまとめと gram 索引の時間を見積もりに使う
# 結果は <Out>\e8.json・<Out>\e8.md と、回ごとの <Out>\runs\*.json。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$Xlsx,
    [string]$Docx = "",
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Rounds = 5,
    [int[]]$Threads = @(1, 2, 3),
    [int[]]$ProductThreads = @(1, 2, 3),
    [int]$Split = 3,
    [string[]]$Variants = @("xlsx-fix-publish", "xlsx-lean", "xlsx-lean-publish"),
    [string[]]$ProductVariants = @("product", "product-lean"),
    [string]$Full = "",
    [string]$RunId = "",
    # 測り終えた <Out> の runs の JSON から、表だけを作り直す（測らない）。プロセスを分けた回の壁時計は、各プロセスの全体の時間の最大で代える
    [switch]$SummarizeOnly,
    # 表に書く CPU の型（空なら、この機械のもの。-SummarizeOnly で別の機械の結果をまとめるとき）
    [string]$Cpu = "",
    [switch]$Display
)

$ErrorActionPreference = "Stop"
$Tool = (Resolve-Path -LiteralPath $Tool).ProviderPath.TrimEnd("\")
$measure = Join-Path $PSScriptRoot "measure_ingest_poc.ps1"
$runsDir = Join-Path $Out "runs"
[void][System.IO.Directory]::CreateDirectory($runsDir)
$target = 54000
$budgetCoreSeconds = 4 * (3600 - 600) / $target   # コア秒の線（1 件あたり）
$budgetCommander = (3600 - 600) / $target         # 司令の線（1 件あたり。秒）
$runs = New-Object System.Collections.Generic.List[object]
$seq = 0

function invokeMeasure {
    param ([string]$name, [string[]]$targets, [string]$variant, [int]$threads, [int]$round)
    $script:seq++
    $json = Join-Path $runsDir ("{0:D3}-{1}.json" -f $script:seq, $name)
    $argList = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $measure, "-Tool", $Tool, "-Targets", ($targets -join ","), "-Work", (Join-Path $Work "m"), "-Out", $json, "-Dll", $Dll, "-Threads", $threads, "-Variant", $variant)
    if ($Display) { $argList += "-Display" }
    & powershell.exe @argList
    if ($LASTEXITCODE) { throw "計測が失敗しました（$name）。" }
    $r = Get-Content -LiteralPath $json -Raw -Encoding UTF8 | ConvertFrom-Json
    $r | Add-Member -NotePropertyName Round -NotePropertyValue $round
    $r | Add-Member -NotePropertyName Seq -NotePropertyValue $script:seq
    $script:runs.Add($r)
}

# 1. 今の製品
if ($Docx -and !$SummarizeOnly) {
    foreach ($t in $ProductThreads) {
        $order = if ($t % 2 -eq 1) { $ProductVariants } else { @($ProductVariants[($ProductVariants.Count - 1)..0]) }
        foreach ($v in $order) { invokeMeasure "$v-t$t" @($Docx) $v $t 0 }
    }
}

# 2. PoC の形を交互に
$variants = @($Variants)
for ($r = 1; $r -le $Rounds -and !$SummarizeOnly; $r++) {
    $order = if ($r % 2 -eq 1) { $variants } else { @($variants[($variants.Count - 1)..0]) }
    $threadOrder = if ($r % 2 -eq 1) { $Threads } else { @($Threads | Sort-Object -Descending) }
    foreach ($t in $threadOrder) {
        foreach ($v in $order) { invokeMeasure "$v-t$t-r$r" @($Xlsx) $v $t $r }
    }
}

# 3. 参考: プロセスを分ける
$splitRuns = New-Object System.Collections.Generic.List[object]
if ($Split -gt 1 -and !$SummarizeOnly) {
    $leafs = @([System.IO.Directory]::GetDirectories($Xlsx, "*", "AllDirectories") | Where-Object { @([System.IO.Directory]::GetFiles($_, "*.xlsx")).Count -gt 0 } | Sort-Object)
    foreach ($v in @($variants[-1])) {
        $groups = @(for ($k = 0; $k -lt $Split; $k++) { , @(for ($i = $k; $i -lt $leafs.Count; $i += $Split) { $leafs[$i] }) })
        $procs = @()
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        for ($k = 0; $k -lt $Split; $k++) {
            $json = Join-Path $runsDir ("split-{0}-p{1}.json" -f $v, $k)
            $a = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", "`"$measure`"", "-Tool", "`"$Tool`"", "-Targets", ("`"" + ($groups[$k] -join ",") + "`""), "-Work", "`"$(Join-Path $Work "s$k")`"", "-Out", "`"$json`"", "-Dll", "`"$Dll`"", "-Threads", "1", "-Variant", $v)
            if ($Display) { $a += "-Display" }
            $procs += Start-Process -FilePath powershell.exe -ArgumentList $a -PassThru -NoNewWindow
        }
        foreach ($p in $procs) { $p.WaitForExit() }
        $wall = $watch.Elapsed.TotalSeconds
        $parts = @(for ($k = 0; $k -lt $Split; $k++) { Get-Content -LiteralPath (Join-Path $runsDir ("split-{0}-p{1}.json" -f $v, $k)) -Raw -Encoding UTF8 | ConvertFrom-Json })
        $splitRuns.Add([ordered]@{
            Variant = $v; Processes = $Split; WallSeconds = [Math]::Round($wall, 2)
            Total = ($parts | Measure-Object -Property Total -Sum).Sum; Done = ($parts | Measure-Object -Property Done -Sum).Sum
            ProcessCpuSeconds = [Math]::Round(($parts | Measure-Object -Property ProcessCpuSeconds -Sum).Sum, 2)
            IngestSeconds = @($parts | ForEach-Object { $_.Stages.Ingest }); Gen2 = @($parts | ForEach-Object { $_.GcCounts.Gen2 })
            SystemBusyCores = @($parts | ForEach-Object { $_.SystemBusyCores })
        })
    }
}

if ($SummarizeOnly) {
    foreach ($f in @([System.IO.Directory]::GetFiles($runsDir, "*.json") | Sort-Object)) {
        $name = [System.IO.Path]::GetFileNameWithoutExtension($f)
        $r = Get-Content -LiteralPath $f -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($name -match '^(\d{3})-.*?(?:-r(\d+))?$') {
            $r | Add-Member -NotePropertyName Round -NotePropertyValue $(if ($Matches[2]) { [int]$Matches[2] } else { 0 })
            $r | Add-Member -NotePropertyName Seq -NotePropertyValue ([int]$Matches[1])
            $runs.Add($r)
        }
    }
    foreach ($group in @([System.IO.Directory]::GetFiles($runsDir, "split-*.json") | Group-Object { ([System.IO.Path]::GetFileNameWithoutExtension($_)) -replace '-p\d+$', '' })) {
        $parts = @($group.Group | Sort-Object | ForEach-Object { Get-Content -LiteralPath $_ -Raw -Encoding UTF8 | ConvertFrom-Json })
        $splitRuns.Add([ordered]@{
            Variant = $parts[0].Variant; Processes = $parts.Count; WallSeconds = ($parts | Measure-Object -Property Seconds -Maximum).Maximum
            Total = ($parts | Measure-Object -Property Total -Sum).Sum; Done = ($parts | Measure-Object -Property Done -Sum).Sum
            ProcessCpuSeconds = [Math]::Round(($parts | Measure-Object -Property ProcessCpuSeconds -Sum).Sum, 2)
            IngestSeconds = @($parts | ForEach-Object { $_.Stages.Ingest }); Gen2 = @($parts | ForEach-Object { $_.GcCounts.Gen2 })
            SystemBusyCores = @($parts | ForEach-Object { $_.SystemBusyCores })
        })
    }
}

# 4. まとめる
function median([double[]]$values) {
    $v = @($values | Where-Object { $null -ne $_ } | Sort-Object)
    if ($v.Count -eq 0) { return $null }
    if ($v.Count % 2 -eq 1) { return $v[[int][Math]::Floor($v.Count / 2)] }
    return ($v[$v.Count / 2 - 1] + $v[$v.Count / 2]) / 2
}
function kindOf($r) {
    $k = @($r.Kinds.PSObject.Properties | Where-Object { $_.Name -eq ".xlsx" -or $_.Name -eq ".docx" } | Select-Object -First 1)
    if ($k.Count) { return $k[0].Value } else { return $null }
}

$fullData = $null
if ($Full -and (Test-Path -LiteralPath $Full)) { $fullData = Get-Content -LiteralPath $Full -Raw -Encoding UTF8 | ConvertFrom-Json }
$gramSeconds = if ($fullData -and $fullData.Gram) { [double]$fullData.Gram.Seconds } else { 0.0 }

$rows = New-Object System.Collections.Generic.List[object]
foreach ($group in ($runs | Group-Object { "$($_.Variant)|$($_.Threads)" })) {
    $g = @($group.Group)
    $n = [double]$g[0].Total
    $row = [ordered]@{
        Variant = $g[0].Variant; Threads = [int]$g[0].Threads; Runs = $g.Count; Files = $n
        Failed = (($g | ForEach-Object { $_.Failed }) | Measure-Object -Maximum).Maximum
        IngestSeconds = median ($g | ForEach-Object { [double]$_.Stages.Ingest })
        IngestMsPerFile = median ($g | ForEach-Object { [double]$_.Stages.Ingest * 1000 / $n })
        CrawlMsPerFile = median ($g | ForEach-Object { [double]$_.Stages.Crawl * 1000 / $n })
        StartupSeconds = median ($g | ForEach-Object { [double]$_.Stages.Startup })
        CoreSecondsPerFile = median ($g | ForEach-Object { [double]$_.ProcessCpuSeconds / $n })
        DefenderCoreSecondsPerFile = median ($g | ForEach-Object { if ($null -ne $_.DefenderCpuSeconds) { [double]$_.DefenderCpuSeconds / $n } else { $null } })
        CommanderMsPerFile = median ($g | ForEach-Object { if ($_.Commander) { [double]$_.Commander.CompleteSeconds * 1000 / $n } else { $null } })
        CommanderCpuMsPerFile = median ($g | ForEach-Object { if ($_.Commander) { [double]$_.Commander.ThreadCpuSeconds * 1000 / $n } else { $null } })
        WorkerTaskMsPerFile = median ($g | ForEach-Object { if ($_.Commander -and $null -ne $_.Commander.WorkerTaskSeconds) { [double]$_.Commander.WorkerTaskSeconds * 1000 / $n } else { $null } })
        WorkerTaskCpuMsPerFile = median ($g | ForEach-Object { if ($_.Commander -and $null -ne $_.Commander.WorkerTaskCpuSeconds) { [double]$_.Commander.WorkerTaskCpuSeconds * 1000 / $n } else { $null } })
        WorkerClearMsPerFile = median ($g | ForEach-Object { if ($_.Commander -and $null -ne $_.Commander.WorkerClearSeconds) { [double]$_.Commander.WorkerClearSeconds * 1000 / $n } else { $null } })
        FlushMsPerFile = median ($g | ForEach-Object { [double]$_.Stages.IngestFlush * 1000 / $n })
        ExtractMsPerFile = median ($g | ForEach-Object { $k = kindOf $_; if ($k) { [double]$k.ExtractSeconds * 1000 / [Math]::Max(1, $k.Count) } else { $null } })
        PublishMsPerFile = median ($g | ForEach-Object { $k = kindOf $_; if ($k) { [double]$k.PublishSeconds * 1000 / [Math]::Max(1, $k.Count) } else { $null } })
        Gen2 = median ($g | ForEach-Object { [double]$_.GcCounts.Gen2 })
        Gen0 = median ($g | ForEach-Object { [double]$_.GcCounts.Gen0 })
        BusyCores = median ($g | ForEach-Object { [double]$_.SystemBusyCores })
        Fingerprints = @($g | ForEach-Object { $_.ContentIndex.Sha256 } | Sort-Object -Unique)
    }
    # 5.4 万件の見込み（時間）: 取り込みの段の 1 件 × 5.4 万 + クロールの 1 件 × 5.4 万 + 起動 + gram 索引（5.4 万冊で測ったもの）
    $row.HoursAt54k = [Math]::Round(($row.IngestMsPerFile * $target / 1000 + $row.CrawlMsPerFile * $target / 1000 + $row.StartupSeconds + $gramSeconds) / 3600, 2)
    $cs = $row.CoreSecondsPerFile + $(if ($null -ne $row.DefenderCoreSecondsPerFile) { $row.DefenderCoreSecondsPerFile } else { 0 })
    $row.CoreLine = $(if ($cs -le $budgetCoreSeconds) { "入る" } else { "超える" })
    $row.CommanderLine = $(if ($null -ne $row.CommanderCpuMsPerFile -and $row.CommanderCpuMsPerFile / 1000 -le $budgetCommander) { "入る" } else { "超える" })
    $rows.Add($row)
}
$rowsSorted = @($rows | Sort-Object @{ Expression = { @("product", "product-fix", "product-lean", "xlsx", "xlsx-publish", "xlsx-fix", "xlsx-fix-publish", "xlsx-lean", "xlsx-lean-publish").IndexOf($_.Variant) } }, Threads)

$machine = [ordered]@{
    Cpu = $(if ($Cpu) { $Cpu } else { (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim() }); Cores = [Environment]::ProcessorCount
    Defender = $(try { $s = Get-MpComputerStatus -ErrorAction Stop; "リアルタイム保護 $($s.RealTimeProtectionEnabled)" } catch { "不明" })
    RunId = $RunId
}
$summary = [ordered]@{ Machine = $machine; Budget = [ordered]@{ CoreSecondsPerFile = [Math]::Round($budgetCoreSeconds, 4); CommanderSecondsPerFile = [Math]::Round($budgetCommander, 4) }; Rows = $rowsSorted; Split = $splitRuns.ToArray(); Full = $fullData }
[System.IO.File]::WriteAllText((Join-Path $Out "e8.json"), ($summary | ConvertTo-Json -Depth 7), (New-Object System.Text.UTF8Encoding($false)))

$md = New-Object System.Collections.Generic.List[string]
function f1($v) { if ($null -eq $v) { "-" } else { ([double]$v).ToString("0.0", [Globalization.CultureInfo]::InvariantCulture) } }
function f3($v) { if ($null -eq $v) { "-" } else { ([double]$v).ToString("0.000", [Globalization.CultureInfo]::InvariantCulture) } }
$md.Add("## 取り込みの PoC（製品の流れに C# の読み手をつないだ形）")
$md.Add("")
$md.Add("CPU: $($machine.Cpu)（$($machine.Cores) 論理コア）・Defender: $($machine.Defender)・run: $RunId")
$md.Add("")
$md.Add("線（1 件あたり。固定の時間 10 分）: コア秒 $([Math]::Round($budgetCoreSeconds, 3))・司令 $([Math]::Round($budgetCommander * 1000, 1)) ms")
$md.Add("")
$md.Add("| 形 | スレッド | 回 | 件数 | 失敗 | 取り込みの段 1 件 (ms) | コア秒/件 | Defender コア秒/件 | 司令 1 件 (ms) | 司令の CPU 1 件 (ms) | うちまとめ 1 件 (ms) | ワーカー 1 件の全体 (ms) | ワーカーの CPU 1 件 (ms) | 作業フォルダの片付け 1 件 (ms) | 抽出 1 件 (ms) | 置き場へ移す 1 件 (ms) | 使ったコア | Gen2 | 5.4 万件の見込み (時間) | コア秒の線 | 司令の線 |")
$md.Add("|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|---|")
foreach ($r in $rowsSorted) {
    $md.Add("| $($r.Variant) | $($r.Threads) | $($r.Runs) | $($r.Files) | $($r.Failed) | $(f1 $r.IngestMsPerFile) | $(f3 $r.CoreSecondsPerFile) | $(f3 $r.DefenderCoreSecondsPerFile) | $(f1 $r.CommanderMsPerFile) | $(f1 $r.CommanderCpuMsPerFile) | $(f1 $r.FlushMsPerFile) | $(f1 $r.WorkerTaskMsPerFile) | $(f1 $r.WorkerTaskCpuMsPerFile) | $(f1 $r.WorkerClearMsPerFile) | $(f1 $r.ExtractMsPerFile) | $(f1 $r.PublishMsPerFile) | $(f1 $r.BusyCores) | $(f1 $r.Gen2) | $($r.HoursAt54k) | $($r.CoreLine) | $($r.CommanderLine) |")
}
$md.Add("")
$md.Add("値は中央値。「取り込みの段」は製品の StageTimings の Ingest ÷ 件数（並列の効きを含む 1 件あたりの壁時計）。「コア秒/件」は計測のプロセスの CPU 時間 ÷ 件数（取り込み全体・GC を含む）。「司令 1 件」は completeIngestJob（取り込み一覧・ジャーナル・ログ・まとめ）の壁時計、「司令の CPU」は司令のスレッドの CPU 時間（渡す側を含む。司令の線はこれで見る）。「抽出」「置き場へ移す」はワーカーの 1 件の時間（並列に重なる）。本文の指紋が形の間で同じかは e8.json の Fingerprints。")
if ($splitRuns.Count -gt 0) {
    $md.Add("")
    $md.Add("参考: プロセスを分けた（スレッド 1 本のプロセスを同時に動かす）")
    $md.Add("")
    $md.Add("| 形 | プロセス | 件数 | 壁時計 (秒) | CPU (秒) | 各プロセスの取り込みの段 (秒) | 各プロセスの Gen2 |")
    $md.Add("|---|---|---|---|---|---|---|")
    foreach ($s in $splitRuns) { $md.Add("| $($s.Variant) | $($s.Processes) | $($s.Total) | $($s.WallSeconds) | $($s.ProcessCpuSeconds) | $(($s.IngestSeconds | ForEach-Object { f1 $_ }) -join ' / ') | $($s.Gen2 -join ' / ') |") }
}
if ($fullData) {
    $fd = $fullData
    $md.Add("")
    $md.Add("5.4 万冊（perfdata scale 1）のまとめと gram 索引（司令と同じく 1 本）")
    $md.Add("")
    $md.Add("| | 秒 | CPU 秒 | 1 冊 (ms) | Gen2 |")
    $md.Add("|---|---|---|---|---|")
    $md.Add("| 製品のまとめ（$($fd.Books) 冊・$($fd.Folders) フォルダ） | $($fd.Product.Seconds) | $($fd.Product.CpuSeconds) | $(f1 ($fd.Product.Seconds * 1000 / $fd.Books)) | $($fd.Product.Gen2) |")
    $md.Add("| C# のまとめ | $($fd.CSharp.Seconds) | $($fd.CSharp.CpuSeconds) | $(f1 ($fd.CSharp.Seconds * 1000 / $fd.Books)) | $($fd.CSharp.Gen2) |")
    if ($fd.Gram) { $md.Add("| gram 索引 | $($fd.Gram.Seconds) | $($fd.Gram.CpuSeconds) | $(f1 ($fd.Gram.Seconds * 1000 / $fd.Books)) | $($fd.Gram.Gen2) |") }
    $md.Add("")
    $md.Add("本文インデックスのファイル: 同じ $($fd.Compare.Same)・違う $($fd.Compare.Different)・製品だけ $($fd.Compare.OnlyProduct)・C# だけ $($fd.Compare.OnlyCSharp)")
}
[System.IO.File]::WriteAllText((Join-Path $Out "e8.md"), ($md -join "`n") + "`n", (New-Object System.Text.UTF8Encoding($false)))
Write-Output ($md -join "`n")
