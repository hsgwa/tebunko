# PoC: 製品の取り込みの流れ（ワーカー・司令・置き場・まとめ）を 1 回動かし、1 件の内訳・CPU・GC を測る。run_e8.ps1 が別のプロセスで起動する。
# tools\perf\measure_ingest.ps1 と同じく、scripts\ を <Work>\tool\scripts に写して、写したツールの setting.config で取り込む（利用者の設定・ワークスペースには触らない）。
# 写した indexer_main.ps1 の最後に overlay.ps1 を足し、-Variant で差し替えを選ぶ:
#   product      … 今の製品のまま（司令の分を測る包みだけ足す）
#   xlsx         … .xlsx を C# の読み手で読む（Office を使わないワーカー）。司令・置き場・まとめは製品のまま
#   xlsx-publish … 上に加えて、司令のまとめ（updateFolderContentIndex）を C# にする
#   *-fix*       … 司令が結果を受けるたびのクラスの静的メソッドの呼び出しを、関数に置き換える（overlay.ps1 の POC_FIX_STATIC）
#   *-lean*      … fix に加えて、司令が渡す側の手数を減らす（overlay.ps1 の POC_LEAN）
#
#   .\measure_ingest_poc.ps1 -Tool <リポジトリ> -Targets <フォルダ>[,<フォルダ>…] -Work <作業> -Out <結果.json> -Threads 3 -Variant xlsx -Dll <PoC の DLL>
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string[]]$Targets,
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [Parameter(Mandatory = $true)][string]$Dll,
    [int]$Threads = 3,
    [ValidateSet("product", "product-fix", "xlsx", "xlsx-fix", "xlsx-fix-publish", "xlsx-publish", "product-lean", "xlsx-lean", "xlsx-lean-publish")][string]$Variant = "product",
    [switch]$Display
)

$ErrorActionPreference = "Stop"
$Tool = (Resolve-Path -LiteralPath $Tool).ProviderPath.TrimEnd("\")
. ([WildcardPattern]::Escape("$Tool\tools\isolation\isolation_common.ps1".Replace('`', '``')))
assertToolPathsNotRealWorkspace @{ Work = $Work; Out = $Out }
$workspaceGuard = startWorkspaceGuard -Prefix "tebunko-poc-ws"
try {
. ([WildcardPattern]::Escape("$Tool\tools\perf\ingest_common.ps1".Replace('`', '``')))

$env:POC_INGEST_DLL = (Resolve-Path -LiteralPath $Dll).ProviderPath
$env:POC_XLSX = $(if ($Variant -like "xlsx*") { "1" } else { "0" })
$env:POC_PUBLISH = $(if ($Variant -like "*publish") { "1" } else { "0" })
$env:POC_FIX_STATIC = $(if ($Variant -like "*fix*" -or $Variant -like "*lean*") { "1" } else { "0" })
$env:POC_LEAN = $(if ($Variant -like "*lean*") { "1" } else { "0" })
$env:POC_DISPLAY = $(if ($Display) { "1" } else { "0" })

# -File で呼ばれると配列を 1 つの文字列で受けるため、, で分ける
$Targets = @($Targets | ForEach-Object { $_.Split(",") } | Where-Object { $_ })
$total = 0
$counts = $null
foreach ($t in $Targets) {
    $c = getIngestKindCounts ((Resolve-Path -LiteralPath $t).ProviderPath)
    $total += $c.Total
    if ($null -eq $counts) { $counts = $c } else { foreach ($k in @("xlsx", "docx", "pptx", "doc", "ppt")) { $counts[$k] += $c[$k] } }
}
$counts.Total = $total
if ($total -eq 0) { throw "取り込むファイルがありません。" }

[void][System.IO.Directory]::CreateDirectory($Work)
$root = Join-Path (Resolve-Path -LiteralPath $Work).ProviderPath "ingest"
if ([System.IO.Directory]::Exists($root)) { [System.IO.Directory]::Delete($root, $true) }
$toolCopy = Join-Path $root "tool"
$workspaceDir = Join-Path $root "ws"
[void][System.IO.Directory]::CreateDirectory($toolCopy)
[void][System.IO.Directory]::CreateDirectory($workspaceDir)
Copy-Item -LiteralPath (Join-Path $Tool "scripts") -Destination (Join-Path $toolCopy "scripts") -Recurse
# 写した indexer_main.ps1 の最後に、差し替え（overlay.ps1）を足す。司令（indexer.ps1）とワーカー（getPartLoad indexerLib）の両方が読む
$main = Join-Path $toolCopy "scripts\tebunko\indexer\indexer_main.ps1"
$overlay = (Resolve-Path -LiteralPath "$PSScriptRoot\overlay.ps1").ProviderPath
[System.IO.File]::AppendAllText($main, "`r`n. '$($overlay.Replace("'", "''"))'`r`n", (New-Object System.Text.UTF8Encoding($true)))

$folders = @()
$i = 0
foreach ($t in $Targets) {
    $i++
    $folders += [ordered]@{ name = "計測$i"; path = (Resolve-Path -LiteralPath $t).ProviderPath.TrimEnd("\"); enabled = $true }
}
$settings = [ordered]@{ targetFolders = $folders; workspaceFolder = $workspaceDir; ingestThreads = $Threads }
[System.IO.File]::WriteAllText((Join-Path $toolCopy "setting.config"), ($settings | ConvertTo-Json -Depth 4), (New-Object System.Text.UTF8Encoding($false)))

. ([WildcardPattern]::Escape((Join-Path $toolCopy "scripts\tebunko\lib.ps1").Replace('`', '``')))
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[void][System.Reflection.Assembly]::LoadFrom($env:POC_INGEST_DLL)
$channel = newIndexerChannel -retryFailed $false -confirmTargets $false -workers -1

function getDefenderCpuMs {
    try { return [double](Get-Process -Name MsMpEng -ErrorAction Stop | Select-Object -First 1).TotalProcessorTime.TotalMilliseconds } catch { return $null }
}

Write-Output ("取り込みを測ります（{0} ファイル・形 {1}・スレッド {2}・対象フォルダ {3}）…" -f $total, $Variant, $Threads, $Targets.Count)
[AppDomain]::CurrentDomain.SetData("pocCommander", $null)
[AppDomain]::CurrentDomain.SetData("pocParts", [hashtable]::Synchronized(@{}))
$proc = [System.Diagnostics.Process]::GetCurrentProcess()
$gc0 = @(0, 1, 2 | ForEach-Object { [GC]::CollectionCount($_) })
$sys0 = [PocIngest.Clock]::SystemTimes()
$def0 = getDefenderCpuMs
$proc.Refresh(); $cpu0 = $proc.TotalProcessorTime.TotalMilliseconds
$exitCode = -1
$watch = [System.Diagnostics.Stopwatch]::StartNew()
$null = & ([WildcardPattern]::Escape((Join-Path $toolCopy "scripts\tebunko\indexer.ps1").Replace('`', '``'))) -Channel $channel
$exitCode = $LASTEXITCODE
$seconds = $watch.Elapsed.TotalSeconds
$proc.Refresh(); $cpu1 = $proc.TotalProcessorTime.TotalMilliseconds
$def1 = getDefenderCpuMs
$sys1 = [PocIngest.Clock]::SystemTimes()
$gc1 = @(0, 1, 2 | ForEach-Object { [GC]::CollectionCount($_) })
if ($exitCode -ne 0) { throw "取り込みが終了コード $exitCode で終わりました。$($channel.Error)" }

$ws = [Workspace]::new($workspaceDir)
$status = readIngestStatusCounts $ws.StatusFile
$stages = (getIngestStageTimings $channel)
# 本文インデックスのファイル（置き場の content_index.*.tsv）の数・大きさと、中身の指紋（相対パスの順に、名前と中身をつないだ SHA-256）。形どうしで同じ本文になったかを比べる
$indexRoot = $ws.IndexDir
$files = [string[]]@([System.IO.Directory]::GetFiles($indexRoot, "content_index.*.tsv", "AllDirectories") | ForEach-Object { $_.Substring($indexRoot.Length).TrimStart("\") })
[Array]::Sort($files, [System.StringComparer]::Ordinal)
$sha = [System.Security.Cryptography.SHA256CryptoServiceProvider]::new()
$bytes = 0L
foreach ($rel in $files) {
    $nameBytes = [System.Text.Encoding]::UTF8.GetBytes(($rel -replace '^計測\d+\\', '') + "`n")
    [void]$sha.TransformBlock($nameBytes, 0, $nameBytes.Length, $null, 0)
    $data = [System.IO.File]::ReadAllBytes((Join-Path $indexRoot $rel))
    $bytes += $data.Length
    [void]$sha.TransformBlock($data, 0, $data.Length, $null, 0)
}
[void]$sha.TransformFinalBlock([byte[]]@(), 0, 0)
$fingerprint = -join ($sha.Hash | ForEach-Object { $_.ToString("x2") })
$leftBookDirs = @(findIndexFoldersWithBooks $indexRoot).Count

$c = [AppDomain]::CurrentDomain.GetData("pocCommander")
$commander = $null
if ($null -ne $c) {
    $commander = [ordered]@{
        Calls = $c.Calls; CompleteSeconds = [Math]::Round($c.CompleteMs / 1000, 3)
        ThreadCpuSeconds = [Math]::Round(($c.LastCpuMs - $c.FirstCpuMs) / 1000, 3)
        ResultSpanSeconds = [Math]::Round(($c.LastWallMs - $c.FirstWallMs) / 1000, 3)
        PublishCSharp = $c.PublishCSharp; PublishFallback = $c.PublishFallback
        Parts = $(if ($null -ne ($pp = [AppDomain]::CurrentDomain.GetData("pocParts"))) { $o = [ordered]@{}; foreach ($k in @($pp.Keys | Sort-Object)) { $o[$k] = [ordered]@{ Seconds = [Math]::Round($pp[$k][0] / 1000, 3); Calls = $pp[$k][1] } }; $o } else { $null })
        WorkerTaskSeconds = [Math]::Round($c.TaskMs / 1000, 3); WorkerTaskCpuSeconds = [Math]::Round($c.TaskCpuMs / 1000, 3); WorkerClearSeconds = [Math]::Round($c.ClearMs / 1000, 3)
    }
}
$cores = [Environment]::ProcessorCount
$sysBusyMs = (($sys1[1] - $sys0[1]) + ($sys1[2] - $sys0[2])) - ($sys1[0] - $sys0[0])
$result = [ordered]@{
    Variant = $Variant; Threads = $Threads; Targets = $Targets.Count; Display = [bool]$Display
    Files = $counts; Total = $total; Done = $status.Done; Failed = $status.Failed
    Seconds = [Math]::Round($seconds, 2)
    ProcessCpuSeconds = [Math]::Round(($cpu1 - $cpu0) / 1000, 2)
    DefenderCpuSeconds = $(if ($null -ne $def0 -and $null -ne $def1) { [Math]::Round(($def1 - $def0) / 1000, 2) } else { $null })
    SystemBusyCores = [Math]::Round($sysBusyMs / 1000 / $seconds, 2); Cores = $cores
    GcCounts = [ordered]@{ Gen0 = $gc1[0] - $gc0[0]; Gen1 = $gc1[1] - $gc0[1]; Gen2 = $gc1[2] - $gc0[2] }
    GcServer = [System.Runtime.GCSettings]::IsServerGC; GcLatency = [string][System.Runtime.GCSettings]::LatencyMode
    Stages = $(if ($null -ne $stages) { $stages.Stages } else { $null })
    Kinds = $(if ($null -ne $stages) { $stages.Kinds } else { $null })
    Commander = $commander
    ContentIndex = [ordered]@{ Files = $files.Count; MB = [Math]::Round($bytes / 1MB, 2); Sha256 = $fingerprint; LeftBookFolders = $leftBookDirs }
    PeakWorkingSetMB = [Math]::Round($proc.PeakWorkingSet64 / 1MB, 1)
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
Write-Output ("  {0:N1} 秒（成功 {1}・失敗 {2}・CPU {3:N1} 秒・司令 {4} 秒）" -f $seconds, $status.Done, $status.Failed, $result.ProcessCpuSeconds, $(if ($commander) { $commander.CompleteSeconds } else { "-" }))
# 置き場は次の回の前に消す（ディスクを空ける）
[System.IO.Directory]::Delete($root, $true)
} finally {
    $guardReport = finishWorkspaceGuard $workspaceGuard
}
if ($guardReport.ExitCode -ne 0) {
    throw ($guardReport.Lines -join "`n")
}
