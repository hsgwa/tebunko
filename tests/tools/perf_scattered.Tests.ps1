# 場所ごとに 1 件ずつ散らばる語のデータ（tools\perf\new_scattered_data.ps1）、前と後の ref を交互に測る道具（tools\perf\measure_compare.ps1）、
# PSCustomObject 1 万件を作る時間の計測（tools\perf\measure_hit_objects.ps1）と、それらを流す perf.yml の入力と段を確かめる。
# スクリプトは同じプロセスで動かす（Windows PowerShell 5.1 は -File で起動すると、param の既定値の $PSScriptRoot が空になるため）
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    $script:newData = Join-Path $script:repo "tools\perf\new_scattered_data.ps1"
    $script:compare = Join-Path $script:repo "tools\perf\measure_compare.ps1"
    $script:hitObjects = Join-Path $script:repo "tools\perf\measure_hit_objects.ps1"
    $script:utf8 = New-Object System.Text.UTF8Encoding($false)

    function script:readJson([string]$path) { [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }

    function script:newScattered([string]$dest, [string]$words, [int]$files, [int]$places) {
        & $script:newData -Tool $script:repo -Dest $dest -Words $words -Files $files -Places $places | Out-Null
    }

    # ファイルの一覧（相対パス）と中身を 1 つの文字列にする
    function script:dumpTree([string]$root) {
        $lines = foreach ($f in @([System.IO.Directory]::GetFiles($root, "*", "AllDirectories") | Sort-Object)) {
            $f.Substring($root.Length) + "`n" + [System.IO.File]::ReadAllText($f, [System.Text.Encoding]::UTF8)
        }
        return ($lines -join "`n---`n")
    }
}

Describe "new_scattered_data.ps1" -Tag Io {
    BeforeAll {
        # 検索の It が使う newContentIndexFiles・searchContentIndex（利用者の既定のワークスペースは使わない）
        . "$PSScriptRoot\..\helpers\load.ps1"
        $script:dest = Join-Path $TestDrive "data\tsv"
        $script:words = Join-Path $TestDrive "data\words.tsv"
        newScattered $script:dest $script:words 2 3
    }

    It "new_scattered_data はファイル × 場所ぶんの TSV を作り、どの TSV も語を含む行がちょうど 1 つ" {
        $tsv = @([System.IO.Directory]::GetFiles($script:dest, "*.tsv", "AllDirectories"))
        $tsv.Count | Should -Be 6
        $word = ([System.IO.File]::ReadAllLines($script:words, [System.Text.Encoding]::UTF8)[1].Split("`t"))[1]
        foreach ($f in $tsv) {
            $lines = @([System.IO.File]::ReadAllLines($f, [System.Text.Encoding]::UTF8))
            $lines.Count | Should -Be 3
            @($lines | Where-Object { $_.Contains($word) }).Count | Should -Be 1
        }
        @($tsv | ForEach-Object { [System.IO.Path]::GetDirectoryName($_) } | Select-Object -Unique).Count | Should -Be 2
    }

    It "new_scattered_data は語の表を words.tsv と同じ列で書く" {
        $lines = @([System.IO.File]::ReadAllLines($script:words, [System.Text.Encoding]::UTF8))
        $lines.Count | Should -Be 2
        $lines[0] | Should -BeExactly "名前`t語`t正規表現`t件数"
        $f = $lines[1].Split("`t")
        $f.Count | Should -Be 4
        $f[0] | Should -Not -BeNullOrEmpty
        $f[1] | Should -Not -BeNullOrEmpty
        $f[2] | Should -BeExactly "false"
        $f[3] | Should -BeExactly "6"
    }

    It "new_scattered_data は同じ引数から同じ中身を作る" {
        $again = Join-Path $TestDrive "again\tsv"
        $againWords = Join-Path $TestDrive "again\words.tsv"
        newScattered $again $againWords 2 3
        dumpTree $again | Should -BeExactly (dumpTree $script:dest)
        [System.IO.File]::ReadAllText($againWords) | Should -BeExactly ([System.IO.File]::ReadAllText($script:words))
    }

    It "new_scattered_data の既定は 9,500 件で、検索の上限 1 万件を超えない" {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:newData, [ref]$null, [ref]$null)
        $defaults = @{}
        foreach ($p in $ast.ParamBlock.Parameters) { if ($p.DefaultValue) { $defaults[$p.Name.VariablePath.UserPath] = [int]$p.DefaultValue.SafeGetValue() } }
        $defaults.Files | Should -Be 19
        $defaults.Places | Should -Be 500
        $defaults.Lines | Should -Be 1
        $defaults.Files * $defaults.Places * $defaults.Lines | Should -Be 9500
        $defaults.Files * $defaults.Places * $defaults.Lines | Should -BeLessThan 10000
    }

    It "作ったデータを検索すると、場所ごとに 1 件ずつのヒットになる" {
        $root = Join-Path $TestDrive "search\tsv"
        $words = Join-Path $TestDrive "search\words.tsv"
        newScattered $root $words 2 3
        $word = ([System.IO.File]::ReadAllLines($words, [System.Text.Encoding]::UTF8)[1].Split("`t"))[1]
        $files = newContentIndexFiles $root (Join-Path $TestDrive "search\content")
        $hits = @((searchContentIndex $word $files $true).Hits)
        $hits.Count | Should -Be 6
        @($hits | ForEach-Object { "$($_.RelDir)|$($_.Book)|$($_.Location)" } | Select-Object -Unique).Count | Should -Be 6
    }
}

Describe "measure_compare.ps1" -Tag Io {
    BeforeAll {
        # measure_perf.ps1 の代わりの偽の道具。受けた引数を記録し、-Out の <組>\<base|target>\<データ> から決まった TotalMs を result.json に書く。
        # TSV を見つけたら pack に変えたことにして消す（measure_perf.ps1 と同じく、2 組目からは TSV が無い）
        $script:fake = Join-Path $TestDrive "fake_measure_perf.ps1"
        $fakeText = @'
param ([string]$Index, [string]$Work, [string]$Tool, [string]$Words, [int]$Count, [string]$Out, [string]$Label, [string]$RunId, [string]$Ref, [string]$Sha, [string]$Scale, [int]$SearchLimit, [string]$WordNamesFile, [switch]$PackReused, [switch]$ColdCache, [double]$MaxGramRatio = 1.0, [double]$MaxIndexPeakMB = 0, [double]$MaxSearchPeakMB = 0, [int]$FullExport = 0)
$ErrorActionPreference = "Stop"
$tsv = @([System.IO.Directory]::GetFiles($Index, "*.tsv", "AllDirectories"))
$hadPack = [System.IO.File]::Exists((Join-Path $Index "pack.bin"))
foreach ($f in $tsv) { [System.IO.File]::Delete($f) }
if ($tsv.Count -gt 0) { [System.IO.File]::WriteAllText((Join-Path $Index "pack.bin"), "pack") }
$names = $(if ($WordNamesFile) { [System.IO.File]::ReadAllText($WordNamesFile, [System.Text.Encoding]::UTF8) | ConvertFrom-Json })
$log = [ordered]@{ Index = $Index; Work = $Work; Tool = $Tool; Words = $Words; Out = $Out; Count = $Count; HadTsv = ($tsv.Count -gt 0); HadPack = $hadPack; PackReused = [bool]$PackReused; ColdCache = [bool]$ColdCache; WordNames = @($names); MaxGramRatio = $MaxGramRatio; MaxIndexPeakMB = $MaxIndexPeakMB; MaxSearchPeakMB = $MaxSearchPeakMB; FullExport = $FullExport }
[System.IO.File]::AppendAllText($env:PERF_FAKE_LOG, (($log | ConvertTo-Json -Compress) + "`n"), (New-Object System.Text.UTF8Encoding($false)))
$parts = $Out.TrimEnd("\").Split("\")
$data = $parts[-1]; $side = $parts[-2]; $round = [int]$parts[-3]
$table = [System.IO.File]::ReadAllText($env:PERF_FAKE_TABLE, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$ms = [double]$table."$side|$round"
# 1 回目の検索の間のボリュームの読み（表に vol|<side>|<組> があればその値、無ければ 2 MB）
$volume = $table."vol|$side|$round"
if ($null -eq $volume) { $volume = 2MB }
$failHere = [Environment]::GetEnvironmentVariable("PERF_FAKE_FAIL_$side")
# PERF_FAKE_COLD_FAIL_WARMUP があれば、捨ての起動（組 0）で冷えていなかったとして、結果を書いた後に失敗にする
$coldFail = ($round -eq 0 -and [Environment]::GetEnvironmentVariable("PERF_FAKE_COLD_FAIL_WARMUP"))
# 上限で打ち切った語の総数は PERF_FAKE_HITTOTAL_<side>（無ければ 25000）
$hitTotal = [Environment]::GetEnvironmentVariable("PERF_FAKE_HITTOTAL_$side")
if (!$hitTotal) { $hitTotal = 25000 }
$search = foreach ($line in @([System.IO.File]::ReadAllLines($Words, [System.Text.Encoding]::UTF8) | Select-Object -Skip 1)) {
    $f = $line.Split("`t")
    [ordered]@{ Name = $f[0]; Hits = 6; Truncated = $true; HitTotal = [int]$hitTotal; TotalMs = [ordered]@{ Min = $ms; Median = $ms; Mean = $ms; Max = $ms; Count = $Count }; Gc0 = 3; Gc1 = 2; Gc2 = 1; FirstVolumeReadBytes = [double]$volume; Cold = $(if ($ColdCache) { [ordered]@{ TotalMs = $ms * 10; Ok = $(if ($coldFail) { $false } else { $true }); ColdRatio = $(if ($coldFail) { 0.1 } else { 1.0 }); MinRatio = 0.5 } }); ExpectationProblems = @($(if ($failHere) { "検索 $($f[0]): 偽の外れ" })) }
}
[void][System.IO.Directory]::CreateDirectory($Out)
# CPU の型は、PERF_FAKE_CPU_<side>（無ければ同じ型）。Defender の状態は PERF_FAKE_DEFENDER_<side>（無ければ False）
$cpu = [Environment]::GetEnvironmentVariable("PERF_FAKE_CPU_$side")
if (!$cpu) { $cpu = "偽の CPU" }
$realtime = [Environment]::GetEnvironmentVariable("PERF_FAKE_DEFENDER_$side")
if (!$realtime) { $realtime = "False" }
$run = [ordered]@{ DefenderRealtime = $realtime; DefenderWorkExcluded = $null; Cpu = $cpu }
# 大きさとメモリのピーク。PERF_FAKE_LIMIT_<side> があれば、上限を指定された（-MaxGramRatio が 0 より大きい）起動だけ、上限を超えたことにする
$limitHere = ([Environment]::GetEnvironmentVariable("PERF_FAKE_LIMIT_$side") -and $MaxGramRatio -gt 0)
$limits = [ordered]@{ ContentMB = 100.0; GramMB = $(if ($side -eq "base") { 4.0 } else { 6.0 }); GramRatio = $(if ($side -eq "base") { 0.04 } else { 0.06 }); IndexPeakWorkingSetMB = 300.0; SearchPeakWorkingSetMB = 200.0; Problems = @($(if ($limitHere) { "索引の大きさ: 偽の超え" })) }
# 全件の出力（-FullExport のとき）。形式ごとの時間は、組の値の 10 倍（csv）・20 倍（xlsx）。書いた件数は PERF_FAKE_WRITTEN_<side>（無ければ 1000）
$exportResult = $null
if ($FullExport -gt 0) {
    $written = [Environment]::GetEnvironmentVariable("PERF_FAKE_WRITTEN_$side")
    if (!$written) { $written = 1000 }
    $exportResult = [ordered]@{ Name = "大量"; Formats = @(foreach ($pair in @(@("xlsx", 20), @("csv", 10))) { [ordered]@{ Format = $pair[0]; Ms = [ordered]@{ Median = $ms * $pair[1] }; Written = [int]$written; Failures = 0 } }) }
}
[System.IO.File]::WriteAllText((Join-Path $Out "result.json"), ([ordered]@{ Schema = 6; Run = $run; Search = @($search); Limits = $limits; FullExport = $exportResult } | ConvertTo-Json -Depth 6), (New-Object System.Text.UTF8Encoding($false)))
# PERF_FAKE_FAIL_<side> があれば、結果を書いた後に失敗にする（期待する値から外れたときの measure_perf.ps1 と同じ）
if ($failHere) { throw "期待する値から外れた検索があります: 偽" }
if ($coldFail) { throw "冷えていなかった計測があります: 偽" }
if ($limitHere) { throw "大きさかメモリのピークが上限を超えました: 偽" }
'@
        [System.IO.File]::WriteAllText($script:fake, $fakeText, (New-Object System.Text.UTF8Encoding($true)))
        $script:table = Join-Path $TestDrive "fake_table.json"
        # 組 0 は捨ての起動（値は使わない。使われたら比べがずれて分かるよう、大きな値にする）。前の組 3 は、ボリュームの読みが外れる
        $tableValues = [ordered]@{ "base|0" = 9999; "target|0" = 9999; "base|1" = 100; "base|2" = 110; "base|3" = 90; "base|4" = 100; "target|1" = 120; "target|2" = 130; "target|3" = 110; "target|4" = 120
            "vol|base|3" = 20MB }
        [System.IO.File]::WriteAllText($script:table, ($tableValues | ConvertTo-Json), $script:utf8)
        $env:PERF_FAKE_TABLE = $script:table

        # 元のデータ（perfdata の形の TSV と語の表、散らばる語の TSV と語の表）
        $script:src = Join-Path $TestDrive "src"
        foreach ($name in @("p1.xlsx", "p2.xlsx")) {
            $dir = Join-Path $script:src "perfdata\部署0\$name"
            [void][System.IO.Directory]::CreateDirectory($dir)
            [System.IO.File]::WriteAllText((Join-Path $dir "シート1.tsv"), "1`tの`r`n", $script:utf8)
        }
        $script:perfWords = Join-Path $script:src "perf_words.tsv"
        [System.IO.File]::WriteAllText($script:perfWords, "名前`t語`t正規表現`t件数`r`n大量`tの`tfalse`t10000+`r`n", $script:utf8)
        $script:scatWords = Join-Path $script:src "scattered_words.tsv"
        newScattered (Join-Path $script:src "scattered") $script:scatWords 2 3

        function script:runCompare([string]$name, [int]$rounds, [bool]$scattered, [hashtable]$extra = @{}) {
            $log = Join-Path $TestDrive "$name.log"
            $env:PERF_FAKE_LOG = $log
            $out = Join-Path $TestDrive "$name\result"
            $scat = @{}
            if ($scattered) { $scat = @{ ScatteredIndex = (Join-Path $script:src "scattered"); ScatteredWords = $script:scatWords } }
            & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords @scat @extra -Rounds $rounds -Count 2 -SettleMaxSeconds 0 `
                -Work (Join-Path $TestDrive "$name\work") -Out $out | Out-Null
            return @{
                Calls = @([System.IO.File]::ReadAllLines($log, [System.Text.Encoding]::UTF8) | ForEach-Object { $_ | ConvertFrom-Json })
                Json = readJson (Join-Path $out "compare.json")
                Md = [System.IO.File]::ReadAllText((Join-Path $out "compare.md"), [System.Text.Encoding]::UTF8)
            }
        }
        function script:sideOf($call) { $p = $call.Out.TrimEnd("\").Split("\"); return "$($p[-2]) $($p[-1])" }

        $script:plain = runCompare "plain" 4 $false
        $script:withScattered = runCompare "scattered" 2 $true
        $script:reused = runCompare "reused" 2 $true @{ ReusePack = $true; WordNames = "大量, まれ" }
        $script:cold = runCompare "cold" 2 $false @{ ColdCache = $true }
    }

    It "measure_compare は前と後を交互に（奇数の組は 前 → 後、偶数の組は 後 → 前）、組の数だけ測り、組ごとの中央値の中央値と揺れと比を出す" {
        # 最初の 2 つは捨ての起動（前 → 後）
        @($script:plain.Calls | ForEach-Object { sideOf $_ }) -join "," | Should -BeExactly "base perfdata,target perfdata,base perfdata,target perfdata,target perfdata,base perfdata,base perfdata,target perfdata,target perfdata,base perfdata"
        ($script:plain.Calls[0].Out -split "\\")[-3] | Should -BeExactly "0"
        $w = @($script:plain.Json.Words)
        $w.Count | Should -Be 1
        $w[0].Data | Should -BeExactly "perfdata"
        $w[0].Name | Should -BeExactly "大量"
        $w[0].BaseMs | Should -Be 100
        $w[0].TargetMs | Should -Be 120
        $w[0].Ratio | Should -Be 1.2
        $w[0].BaseSpread | Should -Be 0.2
        @($w[0].BaseRounds) -join "," | Should -BeExactly "100,110,90,100"
        @($w[0].TargetRounds) -join "," | Should -BeExactly "120,130,110,120"
        $w[0].HitsMatch | Should -BeTrue
        $script:plain.Json.Rounds | Should -Be 4
        # ボリュームの読みが、同じ ref のほかの組の中央値の 3 倍を超えた組は「外れ」
        @($w[0].BaseVolumeOutliers) -join "," | Should -BeExactly "3"
        @($w[0].TargetVolumeOutliers).Count | Should -Be 0
        # 「（外れ）」の印は冷えた 1 回目の表だけに付ける（冷えた 1 回目を測らないときは出さない）
        $script:plain.Md | Should -Match "100・110・90・100"
        $script:plain.Md | Should -Not -Match "（外れ）"
        $script:plain.Md | Should -Match "大量"
        $script:plain.Md | Should -Match "前"
        # 起動ごとの結果にある Defender の状態を、重ねずに書く
        @($script:plain.Json.Defender) -join "," | Should -BeExactly "無効"
        $script:plain.Md | Should -Match "(?m)^- Defender のリアルタイム保護: 無効$"
        $script:plain.Json.DefenderMatch | Should -BeTrue
    }

    It "measure_compare は -FullExport のとき、perfdata の組 1 から（捨ての起動では測らない）全件の出力も前と後で測り、形式ごとの中央値と比を出す" {
        $run = runCompare "fullexport" 2 $true @{ FullExport = 1 }
        foreach ($call in $run.Calls) {
            $round = [int]($call.Out -split "\\")[-3]
            $expected = $(if ($round -ne 0 -and (sideOf $call) -match "perfdata$") { 1 } else { 0 })
            $call.FullExport | Should -Be $expected -Because "$(sideOf $call) の組 $round"
        }
        $formats = @($run.Json.FullExport)
        @($formats | ForEach-Object { $_.Format }) -join "," | Should -BeExactly "xlsx,csv"
        $formats[0].BaseMs | Should -Be 2100
        $formats[0].TargetMs | Should -Be 2500
        $formats[0].Ratio | Should -Be 1.19
        @($formats[0].BaseRounds) -join "," | Should -BeExactly "2000,2200"
        $formats[1].BaseMs | Should -Be 1050
        $formats[1].WrittenMatch | Should -BeTrue
        $run.Md | Should -Match "(?m)^### 全件の出力$"
        $run.Md | Should -Match "(?m)^\| xlsx \| 2,100 ms \| 2,500 ms \| 1\.19 \|"
        # 測らなかったときは、節も値も出さない
        $script:plain.Json.FullExport | Should -BeNullOrEmpty
        $script:plain.Md | Should -Not -Match "全件の出力"
    }

    It "measure_compare は全件の出力の書いた件数が前と後で違えば、結果を書いた後に失敗にする" {
        $env:PERF_FAKE_WRITTEN_target = "999"
        try {
            { runCompare "fullexport-written" 2 $false @{ FullExport = 1 } } | Should -Throw "*書いた件数が前と後・組で違う*"
            $json = readJson (Join-Path $TestDrive "fullexport-written\result\compare.json")
            @($json.FullExport)[0].WrittenMatch | Should -BeFalse
        } finally {
            Remove-Item Env:\PERF_FAKE_WRITTEN_target
        }
    }

    It "measure_compare は前と後で Defender の状態が違えば、結果を書いた後に失敗にする" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "defender.log"
        $env:PERF_FAKE_DEFENDER_target = "True"
        $out = Join-Path $TestDrive "defender\result"
        try {
            { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords -Rounds 2 -Count 2 -SettleMaxSeconds 0 `
                -Work (Join-Path $TestDrive "defender\work") -Out $out 6>$null | Out-Null } | Should -Throw "*Defender の状態が違います*"
        } finally { Remove-Item Env:\PERF_FAKE_DEFENDER_target -ErrorAction SilentlyContinue }
        $json = readJson (Join-Path $out "compare.json")
        $json.DefenderMatch | Should -BeFalse
        @($json.DefenderBySide.base) -join "," | Should -BeExactly "無効"
        [System.IO.File]::ReadAllText((Join-Path $out "compare.md"), [System.Text.Encoding]::UTF8) | Should -Match "Defender の状態が違います（前: 無効・後: 有効（除外は不明））"
    }

    It "measure_compare は CPU の型を ref ごとに結果に書き、前と後で同じなら失敗にしない" {
        @($script:plain.Json.Cpu.base) -join "," | Should -BeExactly "偽の CPU"
        @($script:plain.Json.Cpu.target) -join "," | Should -BeExactly "偽の CPU"
        $script:plain.Json.CpuMatch | Should -BeTrue
        $script:plain.Md | Should -Match "(?m)^- CPU: 偽の CPU$"
    }

    It "measure_compare は前と後で CPU の型が違えば、結果を書いた後に失敗にする" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "cpu.log"
        $env:PERF_FAKE_CPU_base = "AMD EPYC 7763 64-Core Processor"
        $env:PERF_FAKE_CPU_target = "AMD EPYC 9V74 80-Core Processor"
        $out = Join-Path $TestDrive "cpu\result"
        try {
            { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords -Rounds 2 -Count 2 `
                -Work (Join-Path $TestDrive "cpu\work") -Out $out 6>$null | Out-Null } | Should -Throw "*CPU の型が違います*"
        } finally { Remove-Item Env:\PERF_FAKE_CPU_base, Env:\PERF_FAKE_CPU_target -ErrorAction SilentlyContinue }
        $json = readJson (Join-Path $out "compare.json")
        $json.CpuMatch | Should -BeFalse
        [System.IO.File]::ReadAllText((Join-Path $out "compare.md"), [System.Text.Encoding]::UTF8) | Should -Match "CPU の型が違います（前: AMD EPYC 7763 64-Core Processor・後: AMD EPYC 9V74 80-Core Processor）"
    }

    It "measure_compare は子が結果を書いた後に失敗にしても残りの組を測り、失敗を結果に書いてから失敗にする" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "childfail.log"
        $env:PERF_FAKE_FAIL_target = "1"
        $out = Join-Path $TestDrive "childfail\result"
        try {
            { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords -Rounds 2 -Count 2 `
                -Work (Join-Path $TestDrive "childfail\work") -Out $out 6>$null | Out-Null } | Should -Throw "*失敗した起動*"
        } finally { Remove-Item Env:\PERF_FAKE_FAIL_target -ErrorAction SilentlyContinue }
        @([System.IO.File]::ReadAllLines($env:PERF_FAKE_LOG)).Count | Should -Be 6 -Because "失敗しても、捨ての起動と 2 組とも前と後を測る"
        $json = readJson (Join-Path $out "compare.json")
        @($json.ChildFailures).Count | Should -Be 3 -Because "捨ての起動の失敗も書く"
        @($json.Words)[0].TargetMs | Should -Be 125
        [System.IO.File]::ReadAllText((Join-Path $out "compare.md"), [System.Text.Encoding]::UTF8) | Should -Match "失敗した起動: 組 1 の target の perfdata: 検索 大量: 偽の外れ"
    }

    It "measure_compare は大きさとメモリのピークの上限を後の捨ての起動だけで判定し、捨ての起動の値を compare.md と compare.json に出す" {
        foreach ($call in $script:plain.Calls) {
            $side = (sideOf $call).Split(" ")[0]
            $round = [int]$call.Out.TrimEnd("\").Split("\")[-3]
            if ($side -eq "base" -or $round -ne 0) { $call.MaxGramRatio | Should -Be 0; $call.MaxIndexPeakMB | Should -Be 0; $call.MaxSearchPeakMB | Should -Be 0 }
            else { $call.MaxGramRatio | Should -Be 1 }
        }
        @($script:plain.Json.WarmupLimits).Count | Should -Be 2
        @($script:plain.Json.WarmupLimits | ForEach-Object { $_.Side }) -join "," | Should -BeExactly "base,target"
        $script:plain.Md | Should -Match "### 大きさとメモリのピーク"
        $script:plain.Md | Should -Match "\| perfdata \| 前 \| 100\.0 MB \| 4\.0 MB \| 0\.040 \| 300 MB \| 200 MB \|"
        $script:plain.Md | Should -Match "\| perfdata \| 後 \| 100\.0 MB \| 6\.0 MB \| 0\.060 \| 300 MB \| 200 MB \|"
    }

    It "measure_compare は後の捨ての起動が上限を超えたら、理由を「失敗した起動」に 1 つだけ書いてから失敗にする（前が超えても失敗にしない）" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "limit.log"
        $env:PERF_FAKE_LIMIT_target = "1"
        $env:PERF_FAKE_LIMIT_base = "1"
        $out = Join-Path $TestDrive "limit\result"
        try {
            { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords -Rounds 2 -Count 2 -SettleMaxSeconds 0 `
                -Work (Join-Path $TestDrive "limit\work") -Out $out 6>$null | Out-Null } | Should -Throw "*失敗した起動*"
        } finally { Remove-Item Env:\PERF_FAKE_LIMIT_target, Env:\PERF_FAKE_LIMIT_base -ErrorAction SilentlyContinue }
        $json = readJson (Join-Path $out "compare.json")
        @($json.ChildFailures).Count | Should -Be 1 -Because "後の捨ての起動だけを判定する。前と、組 1 からは判定しない"
        @($json.ChildFailures)[0] | Should -BeLike "捨ての起動 の target の perfdata: 索引の大きさ: 偽の超え*"
    }

    It "measure_compare は上限で打ち切った語の総数が前と後で違えば、結果を書いた後に失敗にする" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "hittotal.log"
        $env:PERF_FAKE_HITTOTAL_target = "25001"
        $out = Join-Path $TestDrive "hittotal\result"
        try {
            { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -BaseRef "前" -TargetRef "後" `
                -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords -Rounds 2 -Count 2 `
                -Work (Join-Path $TestDrive "hittotal\work") -Out $out 6>$null | Out-Null } | Should -Throw "*総数（HitTotal）が前と後・組で違う*"
        } finally { Remove-Item Env:\PERF_FAKE_HITTOTAL_target -ErrorAction SilentlyContinue }
        $json = readJson (Join-Path $out "compare.json")
        @($json.Words)[0].HitTotalMatch | Should -BeFalse
        $script:plain.Json.Words[0].HitTotalMatch | Should -BeTrue
    }

    It "measure_compare は -ColdCache を子の起動のすべてに渡し、冷えた 1 回目も前と後で比べる" {
        @($script:cold.Calls | ForEach-Object { $_.ColdCache }) -join "," | Should -BeExactly "True,True,True,True,True,True"
        @($script:plain.Calls | ForEach-Object { $_.ColdCache } | Where-Object { $_ }).Count | Should -Be 0
        $w = @($script:cold.Json.Words)[0]
        # 組 1 は前 100・後 120、組 2 は前 110・後 130（冷えた 1 回目は偽の道具でその 10 倍）
        $w.BaseColdMs | Should -Be 1050
        $w.TargetColdMs | Should -Be 1250
        $w.ColdMsRatio | Should -Be 1.19
        @($w.BaseColdRounds) -join "," | Should -BeExactly "1000,1100"
        $script:cold.Json.ColdCache | Should -BeTrue
        $script:cold.Md | Should -Match "(?m)^### 冷えた 1 回目$"
        $script:plain.Md | Should -Not -Match "冷えた 1 回目"
        $script:plain.Json.Words[0].BaseColdMs | Should -BeNullOrEmpty
    }

    It "measure_compare は捨ての起動でだけインデックス作成を測り、ref ごとに別の置き場を使う" {
        $calls = $script:plain.Calls
        $base = @($calls | Where-Object { (sideOf $_) -eq "base perfdata" })
        $target = @($calls | Where-Object { (sideOf $_) -eq "target perfdata" })
        @($base | ForEach-Object { $_.HadTsv }) -join "," | Should -BeExactly "True,False,False,False,False"
        @($target | ForEach-Object { $_.HadTsv }) -join "," | Should -BeExactly "True,False,False,False,False"
        @($base.Index | Select-Object -Unique).Count | Should -Be 1
        @($base.Work | Select-Object -Unique).Count | Should -Be 1
        @($target.Index | Select-Object -Unique).Count | Should -Be 1
        $base[0].Index | Should -Not -Be $target[0].Index
        $base[0].Work | Should -Not -Be $target[0].Work
        # 元のデータは消さない（写しを測る）
        @([System.IO.Directory]::GetFiles((Join-Path $script:src "perfdata"), "*.tsv", "AllDirectories")).Count | Should -Be 2
    }

    It "measure_compare は scattered のとき、1 組で perfdata と散らばる語を置き場と語の表を分けて 4 回起動し、起動ごとに別の -Out に書く" {
        $calls = $script:withScattered.Calls
        $calls.Count | Should -Be 12
        $order = @("base perfdata", "base scattered", "target perfdata", "target scattered")
        $swapped = @("target perfdata", "target scattered", "base perfdata", "base scattered")
        @($calls | ForEach-Object { sideOf $_ }) -join "," | Should -BeExactly (($order + $order + $swapped) -join ",")
        $scatIndex = @($calls | Where-Object { (sideOf $_) -like "* scattered" } | ForEach-Object { $_.Index })
        foreach ($c in @($calls | Where-Object { (sideOf $_) -like "* perfdata" })) {
            $c.Words | Should -Be $script:perfWords
            $scatIndex | Should -Not -Contain $c.Index
        }
        $perfIndex = @($calls | Where-Object { (sideOf $_) -like "* perfdata" } | ForEach-Object { $_.Index })
        foreach ($c in @($calls | Where-Object { (sideOf $_) -like "* scattered" })) {
            $c.Words | Should -Be $script:scatWords
            $perfIndex | Should -Not -Contain $c.Index
        }
        @($calls.Out | Select-Object -Unique).Count | Should -Be 12
        $data = @($script:withScattered.Json.Words | ForEach-Object { $_.Data })
        $data | Should -Contain "perfdata"
        $data | Should -Contain "scattered"
    }

    It "measure_compare は -ReusePack のとき、後の置き場に TSV を写さず、前が作った pack を写して（copyPackToTarget）使い、使い回したことを結果（newCompareMarkdown の節・compare.json）に書く" {
        $calls = $script:reused.Calls
        $base = @($calls | Where-Object { (sideOf $_) -eq "base perfdata" })
        $target = @($calls | Where-Object { (sideOf $_) -eq "target perfdata" })
        @($base | ForEach-Object { $_.HadTsv }) -join "," | Should -BeExactly "True,False,False"
        @($target | ForEach-Object { $_.HadTsv }) -join "," | Should -BeExactly "False,False,False"
        @($target | ForEach-Object { $_.HadPack }) -join "," | Should -BeExactly "True,True,True"
        @($target | ForEach-Object { $_.PackReused }) -join "," | Should -BeExactly "True,True,True"
        @($base | ForEach-Object { $_.PackReused }) -join "," | Should -BeExactly "False,False,False"
        # 散らばる語も同じ（データごとに前の pack を後に写す）
        $scat = @($calls | Where-Object { (sideOf $_) -eq "target scattered" })
        @($scat | ForEach-Object { $_.HadTsv }) -join "," | Should -BeExactly "False,False,False"
        @($scat | ForEach-Object { $_.HadPack }) -join "," | Should -BeExactly "True,True,True"
        $script:reused.Json.ReusePack | Should -BeTrue
        $script:reused.Md | Should -Match "使い回した"
        $script:plain.Json.ReusePack | Should -BeFalse
        $script:plain.Md | Should -Not -Match "使い回した"
        @($script:plain.Calls | ForEach-Object { $_.PackReused } | Where-Object { $_ }).Count | Should -Be 0
    }

    It "measure_compare は -WordNames を perfdata の起動にだけ名前の JSON で渡し、散らばる語は絞らず、結果に書く" {
        $calls = $script:reused.Calls
        foreach ($c in @($calls | Where-Object { (sideOf $_) -like "* perfdata" })) { @($c.WordNames) -join "," | Should -BeExactly "大量,まれ" }
        foreach ($c in @($calls | Where-Object { (sideOf $_) -like "* scattered" })) { @($c.WordNames).Count | Should -Be 0 }
        @($script:reused.Json.WordNames) -join "," | Should -BeExactly "大量,まれ"
        $script:reused.Md | Should -Match "測る語を絞った"
        @($script:plain.Calls | ForEach-Object { $_.WordNames } | Where-Object { $_ }).Count | Should -Be 0
        $script:plain.Md | Should -Not -Match "測る語を絞った"
    }

    It "measure_compare は捨ての起動で冷えていなかった語があっても失敗にせず、警告にして組を測り続ける" {
        $env:PERF_FAKE_COLD_FAIL_WARMUP = "1"
        try { $r = runCompare "coldwarmup" 2 $false @{ ColdCache = $true } } finally { Remove-Item Env:\PERF_FAKE_COLD_FAIL_WARMUP -ErrorAction SilentlyContinue }
        $r.Calls.Count | Should -Be 6
        @($r.Json.WarmupWarnings).Count | Should -Be 2
        $r.Md | Should -Match "警告: 捨ての起動の base の perfdata で冷えていなかった語: 大量"
        @($script:cold.Json.WarmupWarnings).Count | Should -Be 0
    }

    It "measure_compare は前と後を比べるとき、組の数が奇数なら測る前に止める" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "odd.log"
        { & $script:compare -MeasureScript $script:fake -BaseTool $script:repo -TargetTool $script:repo -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords `
            -Rounds 3 -Count 2 -Work (Join-Path $TestDrive "odd\work") -Out (Join-Path $TestDrive "odd\result") | Out-Null } | Should -Throw -ExpectedMessage "*偶数*"
        [System.IO.File]::Exists($env:PERF_FAKE_LOG) | Should -BeFalse
    }

    It "measure_compare は -ReusePack を前の tebunko（-BaseTool）が無いと受け付けない" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "noreuse.log"
        { & $script:compare -MeasureScript $script:fake -TargetTool $script:repo -ScatteredIndex (Join-Path $script:src "scattered") -ScatteredWords $script:scatWords `
            -ReusePack -Rounds 1 -Count 2 -Work (Join-Path $TestDrive "noreuse\work") -Out (Join-Path $TestDrive "noreuse\result") | Out-Null } | Should -Throw -ExpectedMessage "*-ReusePack*"
    }

    It "measure_compare は -ReusePack のとき、前と後の本文インデックスの形の版が <name> なら、測る前に止める" -TestCases @(
        @{ name = "違う"; baseText = '${indexFormatVersion} = 2'; targetText = '${indexFormatVersion} = 3'; expected = "*前: 2・後: 3*" }
        @{ name = "読めない"; baseText = '${indexFormatVersion} = 2'; targetText = $null; expected = "*前: 2・後: 読めない*" }
    ) {
        $tools = @{}
        foreach ($side in @(@{ Key = "base"; Text = $baseText }, @{ Key = "target"; Text = $targetText })) {
            $tool = Join-Path $TestDrive "format-$name\$($side.Key)"
            $dir = Join-Path $tool "scripts\tebunko\index"
            [void][System.IO.Directory]::CreateDirectory($dir)
            if ($null -ne $side.Text) { [System.IO.File]::WriteAllText((Join-Path $dir "content_index_format.ps1"), "`r`n$($side.Text)`r`n", $script:utf8) }
            $tools[$side.Key] = $tool
        }
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "format-$name.log"
        { & $script:compare -MeasureScript $script:fake -BaseTool $tools.base -TargetTool $tools.target -PerfdataIndex (Join-Path $script:src "perfdata") -PerfdataWords $script:perfWords `
            -ReusePack -Rounds 2 -Count 2 -Work (Join-Path $TestDrive "format-$name\work") -Out (Join-Path $TestDrive "format-$name\result") | Out-Null } | Should -Throw -ExpectedMessage $expected
        [System.IO.File]::Exists($env:PERF_FAKE_LOG) | Should -BeFalse -Because "測る前に止める"
    }

    It "measure_compare は前の ref が無ければ、後だけを測り、比を出さない（perfdata のコミットは compare.json に書く）" {
        $env:PERF_FAKE_LOG = Join-Path $TestDrive "only.log"
        $out = Join-Path $TestDrive "only\result"
        & $script:compare -MeasureScript $script:fake -TargetTool $script:repo -TargetRef "後" -PerfdataSha "def5678" `
            -ScatteredIndex (Join-Path $script:src "scattered") -ScatteredWords $script:scatWords -Rounds 1 -Count 2 -SettleMaxSeconds 0 `
            -Work (Join-Path $TestDrive "only\work") -Out $out | Out-Null
        $calls = @([System.IO.File]::ReadAllLines($env:PERF_FAKE_LOG, [System.Text.Encoding]::UTF8) | ForEach-Object { $_ | ConvertFrom-Json })
        @($calls | ForEach-Object { sideOf $_ }) -join "," | Should -BeExactly "target scattered,target scattered" -Because "捨ての起動と組 1"
        $w = @((readJson (Join-Path $out "compare.json")).Words)
        $w[0].TargetMs | Should -Be 120
        $w[0].BaseMs | Should -BeNullOrEmpty
        $w[0].Ratio | Should -BeNullOrEmpty
        (readJson (Join-Path $out "compare.json")).PerfdataSha | Should -BeExactly "def5678"
        $script:plain.Json.PerfdataSha | Should -BeNullOrEmpty
    }

    AfterAll {
        Remove-Item Env:\PERF_FAKE_LOG, Env:\PERF_FAKE_TABLE -ErrorAction SilentlyContinue
    }
}

Describe "measure_hit_objects.ps1" -Tag Io {
    It "measure_hit_objects は 8 項目の PSCustomObject を件数ぶん作る時間を回数ぶん測る" {
        $out = Join-Path $TestDrive "hit"
        & $script:hitObjects -Hits 100 -Repeat 3 -Out $out | Out-Null
        $json = readJson (Join-Path $out "hit_objects.json")
        $json.Hits | Should -Be 100
        $json.Repeat | Should -Be 3
        @($json.Properties) -join "," | Should -BeExactly "Root,RelPath,RelDir,FileName,Book,Location,LineNumber,Line"
        $json.Created | Should -Be 100
        foreach ($k in @("Min", "Median", "Mean", "Max")) { $json.Ms.$k | Should -Not -BeNullOrEmpty }
        $json.Ms.Count | Should -Be 3
        $md = [System.IO.File]::ReadAllText((Join-Path $out "hit_objects.md"), [System.Text.Encoding]::UTF8)
        $md | Should -Match "(?m)^\| 100 \| 3 \|"
    }
}

Describe "getSelectedWordNames（測る語の名前の絞り込み）" -Tag Unit {
    BeforeAll {
        . ([WildcardPattern]::Escape("$script:repo\tools\perf\perf_common.ps1"))
    }

    It "<name>" -TestCases @(
        @{ name = "空なら空"; names = ""; json = $null; expected = "" }
        @{ name = ", で分け、前後の空白と空の名前を除く"; names = " 0 件 ,まれ,, "; json = $null; expected = "0 件|まれ" }
        @{ name = "ファイルの名前（JSON 配列）も足し、重なりは 1 つにする"; names = "まれ"; json = '["大量","まれ"]'; expected = "まれ|大量" }
        @{ name = "ファイルの名前が 1 つだけでも配列として読む"; names = ""; json = '"大量"'; expected = "大量" }
    ) {
        $file = ""
        if ($null -ne $json) {
            $file = Join-Path $TestDrive ("names-" + [guid]::NewGuid().ToString("N") + ".json")
            [System.IO.File]::WriteAllText($file, $json, (New-Object System.Text.UTF8Encoding($false)))
        }
        (@(getSelectedWordNames $names $file) -join "|") | Should -BeExactly $expected
    }
}

Describe "perf.yml の比べと散らばる語の入力" -Tag Unit {
    BeforeAll {
        $script:yml = [System.IO.File]::ReadAllText((Join-Path $script:repo ".github\workflows\perf.yml"), [System.Text.Encoding]::UTF8) -replace "`r`n", "`n"
        # 入力 1 つの定義（次の入力か permissions の手前まで）
        function script:inputBlock([string]$name) {
            $m = [regex]::Match($script:yml, "(?ms)^      ${name}:\n(.*?)(?=^      [a-z_]+:\n|^permissions:)")
            $m.Success | Should -BeTrue -Because "入力 $name がある"
            return $m.Groups[1].Value
        }
        # 段 1 つ（次の段の手前まで）
        function script:steps() {
            $jobs = $script:yml.Substring($script:yml.IndexOf("`njobs:"))
            return @([regex]::Split($jobs, "(?m)^(?=      - name: )") | Where-Object { $_ -match "^      - name: " })
        }
        function script:stepNamed([string]$name) {
            $found = @(steps | Where-Object { $_ -match "^      - name: $([regex]::Escape($name))\n" })
            $found.Count | Should -Be 1 -Because "段 $name がある"
            return $found[0]
        }
        $script:addedSteps = @("前の ref の計測対象のコードをチェックアウトする", "散らばる語のデータを生成する", "前と後を比べて測る", "PSCustomObject 1 万件を作る時間を測る")
    }

    It "perf.yml は base_ref が空なら今の計測だけを流し、足した段は base_ref か scattered があるときだけ流す" {
        $base = inputBlock "base_ref"
        $base | Should -Match "(?m)^        default: `"`"$"
        $base | Should -Match "(?m)^        required: false$"
        $rounds = inputBlock "rounds"
        $rounds | Should -Match '(?m)^        options: \["2", "4", "6"\]$' -Because "前 → 後 と 後 → 前 を同じ数にするため、偶数だけ"
        $rounds | Should -Match '(?m)^        default: "4"$'
        $scattered = inputBlock "scattered"
        $scattered | Should -Match '(?m)^        options: \["0", "1"\]$'
        $scattered | Should -Match '(?m)^        default: "0"$'

        (stepNamed "計測する") | Should -Match "(?m)^        if: \$\{\{ inputs\.base_ref == '' \}\}$"
        foreach ($name in $script:addedSteps) {
            $step = stepNamed $name
            $if = [regex]::Match($step, "(?m)^        if: (.*)$")
            $if.Success | Should -BeTrue -Because "$name に if がある"
            $if.Groups[1].Value | Should -Match "inputs\.(base_ref|scattered)"
            $if.Groups[1].Value | Should -Not -Match "[^\x00-\x7F]"
            $run = [regex]::Match($step, "(?ms)^        run: \|\n(.*)$")
            if ($run.Success) { $run.Groups[1].Value | Should -Not -Match "[^\x00-\x7F]" -Because "$name の run は ASCII だけ" }
        }
        $script:yml | Should -Match '(?m)^  group: perf-\$\{\{ inputs\.ref \}\}-\$\{\{ inputs\.base_ref \}\}-\$\{\{ inputs\.perfdata_ref \}\}-\$\{\{ inputs\.words \}\}-\$\{\{ inputs\.reuse_pack \}\}-\$\{\{ inputs\.native \}\}-\$\{\{ inputs\.threads \}\}-\$\{\{ inputs\.xlsx_books \}\}-\$\{\{ inputs\.xlsx_big \}\}$'
        # 結果の Summary には、比べと PSCustomObject の節があれば足す
        (stepNamed "結果を Summary に書き出す") | Should -Match "compare\.md"
        (stepNamed "結果を Summary に書き出す") | Should -Match "hit_objects\.md"
    }

    It "perf.yml は words（空なら全部）と reuse_pack（既定 0）の入力を持ち、比べの段と今の計測の段に渡す" {
        $words = inputBlock "words"
        $words | Should -Match "(?m)^        required: false$"
        $words | Should -Match "(?m)^        default: `"`"$"
        $reuse = inputBlock "reuse_pack"
        $reuse | Should -Match '(?m)^        options: \["0", "1"\]$'
        $reuse | Should -Match '(?m)^        default: "0"$'
        $compare = stepNamed "前と後を比べて測る"
        $compare | Should -Match '\$sides\.WordNames = \$env:WORDS'
        $compare | Should -Match '\$sides\.ReusePack = \$true'
        # 使い回しは base_ref があるときだけ（前の pack が要る）
        $compare | Should -Match '(?s)\$env:BASE_REF -ne "".*ReusePack = \$true.*elseif'
        (stepNamed "計測する") | Should -Match '@wordNames'
        # 既存の入力は変えない
        (inputBlock "scale") | Should -Match '(?m)^        options: \["0\.04", "0\.1", "0\.3", "1"\]$'
        (inputBlock "ingest") | Should -Match '(?m)^        options: \["0", "200", "1000"\]$'
    }

    It "perf.yml は base_ref があるとき、全件の出力を比べの段に渡し、native が both なら前の ref にも DLL を置く" {
        $compare = stepNamed "前と後を比べて測る"
        $compare | Should -Match '(?s)\$env:BASE_REF -ne "".*\$sides\.FullExport = \[int\]\$env:FULL_EXPORT.*elseif'
        $compare | Should -Not -Match '"FULL_EXPORT", "TYPING"' -Because "全件の出力は、比べの段で測るので、無視する入力の一覧に入れない"
        (inputBlock "native") | Should -Match '(?m)^        options: \["0", "1", "both", "compare"\]$'
        (inputBlock "native") | Should -Match '(?m)^        default: "0"$'
        $build = stepNamed "C# の部品（DLL）をビルドする（計測対象のコード。both なら前の ref にも）"
        $build | Should -Match "(?m)^        if: \$\{\{ inputs\.native == '1' \|\| inputs\.native == 'both' \}\}$"
        $build | Should -Match '\$env:NATIVE -eq "both"'
        $build | Should -Match '\$folders \+= "base"'
    }

    It "perf.yml は base_ref があるとき、取り込みのデータを作る段を飛ばす" {
        $if = [regex]::Match((stepNamed "取り込みのデータを生成する"), "(?m)^        if: (.*)$")
        $if.Success | Should -BeTrue
        $if.Groups[1].Value | Should -Match "inputs\.ingest != '0'"
        $if.Groups[1].Value | Should -Match "&& inputs\.base_ref == ''"
    }

    It "perf.yml の perfdata_ref は入力の末尾にあり、既定は空で、空なら PERFDATA_SHA のコミットを取る" {
        $perfdataRef = inputBlock "perfdata_ref"
        $perfdataRef | Should -Match "(?m)^        required: false$"
        $perfdataRef | Should -Match "(?m)^        default: `"`"$"
        $script:yml | Should -Match "(?m)^      scattered:\n(?:        .*\n)+      perfdata_ref:\n" -Because "足した入力は scattered の後ろに置き、ほかの入力の並びを変えない"
        $checkout = stepNamed "データ生成スクリプトをチェックアウトする"
        $checkout | Should -Match "(?m)^          ref: \$\{\{ inputs\.perfdata_ref != '' && inputs\.perfdata_ref \|\| env\.PERFDATA_SHA \}\}$"
        $script:yml | Should -Match "(?m)^  PERFDATA_SHA: [0-9a-f]{40}$"
        # 使ったコミットを Summary と結果（measure_perf.ps1・measure_compare.ps1 の -PerfdataSha）に残す
        (stepNamed "データを生成する") | Should -Match "git -C perfdata rev-parse HEAD"
        (stepNamed "データを生成する") | Should -Match "GITHUB_STEP_SUMMARY"
        (stepNamed "計測する") | Should -Match "-PerfdataSha "
        (stepNamed "前と後を比べて測る") | Should -Match "-PerfdataSha "
    }
}
