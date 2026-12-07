# perf.yml の計測で、インデックス作成を重ねたときの gram 索引の作成を測る道具（tools\perf\measure_gram_steps.ps1）と、その部品（perf_common.ps1）を確かめる。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\perf\perf_common.ps1")

    function script:newStepResult([string]$side, [string]$label, [int]$round, [double[]]$seconds, $recounted = 0) {
        $steps = for ($i = 0; $i -lt $seconds.Count; $i++) { [pscustomobject]@{ Step = $i; Seconds = $seconds[$i]; Files = $(if ($i -eq 0) { 100 } else { 5 }); Recounted = $(if ($i -eq 0) { 0 } else { $recounted }); Segments = $i + 1 } }
        return [pscustomobject]@{ Side = $side; Label = $label; Round = $round; Files = 100; Touch = 5; Steps = @($steps) }
    }
}

Describe "書き換えるファイルの選び方（getPerfGramStepItems）" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "回 1 は頭から touch 個"; count = 10; step = 1; touch = 3; expected = "0,1,2" }
        @{ name = "回ごとに前の回の続き"; count = 10; step = 2; touch = 3; expected = "3,4,5" }
        @{ name = "数を超えたら頭に戻る"; count = 10; step = 4; touch = 3; expected = "9,0,1" }
        @{ name = "touch が数より多ければ数だけ（重ならない）"; count = 2; step = 1; touch = 5; expected = "0,1" }
        @{ name = "回 0（初めの作成）は書き換えない"; count = 10; step = 0; touch = 3; expected = "" }
        @{ name = "ファイルが無い"; count = 0; step = 1; touch = 3; expected = "" }
    ) {
        (getPerfGramStepItems $count $step $touch) -join "," | Should -Be $expected
    }
}

Describe "結果の Markdown（getPerfGramStepsLines）" -Tag Unit {
    It "ref ごとに組の平均を出し、前と後があれば比を出し、組 1 の回ごとの表を出す" {
        $results = @(
            (newStepResult "base" "main" 1 @(10, 1, 9)),
            (newStepResult "target" "branch" 1 @(10, 1, 1) 2),
            (newStepResult "target" "branch" 2 @(12, 1, 3) 2),
            (newStepResult "base" "main" 2 @(12, 1, 11))
        )
        $text = (getPerfGramStepsLines $results) -join "`n"
        $text | Should -BeLike "*| main | 2 | 11.00 秒 | 11.00 秒 | 10.00 秒 | 10 | 0 | 3 |*"
        $text | Should -BeLike "*| branch | 2 | 11.00 秒 | 3.00 秒 | 2.00 秒 | 10 | 4 | 3 |*"
        $text | Should -BeLike "*重ねた回の合計の比（後 ÷ 前）: 0.27*"
        $text | Should -BeLike "*| 2 | 9.00 | 5 | 3 | 1.00 | 5 | 3 |*"
    }

    It "数え直しを出さない版は - にし、ref が 1 つなら比を出さない" {
        $only = newStepResult "target" "main" 1 @(10, 1) $null
        $text = (getPerfGramStepsLines @($only)) -join "`n"
        $text | Should -BeLike "*| main | 1 | 10.00 秒 | 1.00 秒 | 1.00 秒 | 5 | - | 2 |*"
        $text | Should -Not -BeLike "*比（後 ÷ 前）*"
        (getPerfGramStepsLines @()) -join "`n" | Should -BeLike "*結果が無い*"
    }
}

Describe "measure_gram_steps.ps1 を通しで動かす" -Tag Io {
    It "初めの作成と重ねた回を測って JSON に書き、更新日時を元に戻し、Markdown にまとめる" {
        . (Join-Path $script:repo "tests\helpers\load.ps1")
        $index = "$TestDrive\w\store\content\営業"
        foreach ($folder in @("a", "b", "c")) {
            $path = "$index\$folder\content_index.xlsx.001.tsv"
            [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = "$folder.xlsx"; Places = @(@{ Place = "S"; Text = "帳票 $folder の本文" }) }))
        }
        $before = @(Get-ChildItem -LiteralPath $index -Recurse -File | Sort-Object FullName | ForEach-Object { $_.LastWriteTimeUtc.Ticks }) -join ","
        $script = Join-Path $script:repo "tools\perf\measure_gram_steps.ps1"
        $out = "$TestDrive\target.json"
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -Tool $script:repo -Index $index -Gram "$TestDrive\w\gram-target" -Out $out -Label "ref" -Steps 2 -Touch 1 | Out-Null
        $LASTEXITCODE | Should -Be 0
        $result = [System.IO.File]::ReadAllText($out, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
        $result.Files | Should -Be 3
        @($result.Steps).Count | Should -Be 3
        @($result.Steps)[0].Files | Should -Be 3
        @($result.Steps)[1].Files | Should -BeGreaterOrEqual 1
        @($result.Steps)[2].Segments | Should -BeGreaterThan 0
        (@(Get-ChildItem -LiteralPath $index -Recurse -File | Sort-Object FullName | ForEach-Object { $_.LastWriteTimeUtc.Ticks }) -join ",") | Should -Be $before
        $md = "$TestDrive\gram_steps.md"
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -Report $out -Out $md | Out-Null
        $LASTEXITCODE | Should -Be 0
        [System.IO.File]::ReadAllText($md, [System.Text.Encoding]::UTF8) | Should -BeLike "*| ref | 1 |*"
    }
}
