# PoC: 5.4 万冊（perfdata の scale 1）の置き場の TSV を、本文インデックスにまとめる時間（司令のまとめの全部）と、gram 索引を作る時間（固定の時間）を測る。
# 同じ TSV を 2 つ用意し、片方は製品の publishIndexFolders（司令と同じく 1 本で、フォルダごと）、もう片方は C# のまとめ（[PocXlsx.Ingest]::PublishFolder）でまとめ、
# できた本文インデックスのファイルをバイト単位で比べる。gram 索引は製品の updateGramIndexes で、製品がまとめた側に作る。
#   .\measure_publish_full.ps1 -Tool <リポジトリ> -Product <W1>\store\content\perfdata -CSharp <W2>\store\content\perfdata -Dll <PoC の DLL> -Out <結果.json>
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Product,
    [Parameter(Mandatory = $true)][string]$CSharp,
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$Out
)

$ErrorActionPreference = "Stop"
$Tool = (Resolve-Path -LiteralPath $Tool).ProviderPath.TrimEnd("\")
. ([WildcardPattern]::Escape("$Tool\tools\perf\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape((resolveTebunkoLib $Tool).Replace('`', '``')))
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
[void][System.Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $Dll).ProviderPath)
$Product = (Resolve-Path -LiteralPath $Product).ProviderPath.TrimEnd("\")
$CSharp = (Resolve-Path -LiteralPath $CSharp).ProviderPath.TrimEnd("\")
$proc = [System.Diagnostics.Process]::GetCurrentProcess()

function measureBlock {
    param ([scriptblock]$block)
    $gc0 = @(0, 1, 2 | ForEach-Object { [GC]::CollectionCount($_) })
    $proc.Refresh(); $cpu0 = $proc.TotalProcessorTime.TotalSeconds
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    & $block
    $seconds = $watch.Elapsed.TotalSeconds
    $proc.Refresh(); $cpu1 = $proc.TotalProcessorTime.TotalSeconds
    $gc1 = @(0, 1, 2 | ForEach-Object { [GC]::CollectionCount($_) })
    return [ordered]@{ Seconds = [Math]::Round($seconds, 2); CpuSeconds = [Math]::Round($cpu1 - $cpu0, 2); Gen0 = $gc1[0] - $gc0[0]; Gen1 = $gc1[1] - $gc0[1]; Gen2 = $gc1[2] - $gc0[2] }
}

$folders = [string[]](findIndexFoldersWithBooks $Product)
$books = 0
foreach ($f in $folders) { $books += @([System.IO.Directory]::GetDirectories($f) | Where-Object { testIndexBookDir $_ }).Count }
Write-Output ("まとめを測ります（フォルダ {0:N0}・元のファイル {1:N0}）…" -f $folders.Count, $books)

$pending = @{}
foreach ($f in $folders) { $pending[$f] = [string[]]@() }
$productResult = measureBlock { [void](publishIndexFolders $pending $Product) }
Write-Output ("  製品のまとめ: {0} 秒" -f $productResult.Seconds)

$csFolders = [string[]](findIndexFoldersWithBooks $CSharp)
$csResult = measureBlock { foreach ($f in $csFolders) { [void][PocXlsx.Ingest]::PublishFolder($f, [string[]]@()) } }
Write-Output ("  C# のまとめ: {0} 秒" -f $csResult.Seconds)

# 本文インデックスのファイルを比べる
$a = @{}
foreach ($p in [System.IO.Directory]::GetFiles($Product, "content_index.*.tsv", "AllDirectories")) { $a[$p.Substring($Product.Length)] = $p }
$same = 0; $different = New-Object System.Collections.Generic.List[string]; $onlyCs = 0
$sha = [System.Security.Cryptography.SHA256CryptoServiceProvider]::new()
foreach ($p in [System.IO.Directory]::GetFiles($CSharp, "content_index.*.tsv", "AllDirectories")) {
    $rel = $p.Substring($CSharp.Length)
    if (!$a.ContainsKey($rel)) { $onlyCs++; continue }
    $h1 = [Convert]::ToBase64String($sha.ComputeHash([System.IO.File]::ReadAllBytes($a[$rel])))
    $h2 = [Convert]::ToBase64String($sha.ComputeHash([System.IO.File]::ReadAllBytes($p)))
    if ($h1 -eq $h2) { $same++ } else { $different.Add($rel) }
    $a.Remove($rel)
}

# gram 索引（製品がまとめた側に作る）
$gram = $null
$gramWork = getPerfGramWorkDir $Product
if ($gramWork -and (Get-Command updateGramIndexes -CommandType Function -ErrorAction SilentlyContinue)) {
    $target = [Workspace]::new($gramWork)
    $gram = measureBlock { $script:gramOut = updateGramIndexes -indexRoot $target.IndexDir -gramRoot $target.GramDir }
    $gram.Files = [int]$script:gramOut.Files
    Write-Output ("  gram 索引: {0} 秒" -f $gram.Seconds)
}

$result = [ordered]@{
    Folders = $folders.Count; Books = $books
    Product = $productResult; CSharp = $csResult; Gram = $gram
    Compare = [ordered]@{ Same = $same; Different = $different.Count; DifferentFirst = @($different | Select-Object -First 5); OnlyProduct = $a.Count; OnlyCSharp = $onlyCs }
}
[System.IO.File]::WriteAllText($Out, ($result | ConvertTo-Json -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
Write-Output ("  本文インデックスのファイル: 同じ {0}・違う {1}・製品だけ {2}・C# だけ {3}" -f $same, $different.Count, $a.Count, $onlyCs)
