# 合成の試験ブックを作る道具（make_xlsx_corpus.ps1）のテスト。Excel は使わない。
#   ZIP を直に書くブックを作り直すと、置いてあるブックとバイト単位で同じ（同じ仕様なら同じバイト列になる）。
#   どのブックも、仕様の印が manifest の spec と同じ（仕様の表を変えたのに作り直していないブックが無い）。
#   manifest の corpus/ の行が、仕様の表から作る行と同じ（期待・印・答え・例外・Range.Find の外れ・作り方・軸・説明）。
# 置いてあるブックは、合成の試験ブックの山（tebunko-perfdata の xlsx_answers/。tools\fetch_xlsx_corpus.ps1 で取ってくる。道具の -OutDir の既定）。
# 無い手元では確かめを飛ばし（知らせを 1 行出す）、CI では「山を取ってある」の It が失敗する（tests\helpers\xlsx_manifest.ps1 の assertXlsxCorpus）。
BeforeDiscovery {
    . "$PSScriptRoot\..\helpers\xlsx_manifest.ps1"
    $corpusPresent = (getXlsxCorpusState).Present
}

BeforeAll {
    . "$PSScriptRoot\..\helpers\xlsx_manifest.ps1"
}

Describe "make_xlsx_corpus.ps1 が読み書きする合成の試験ブックの山" -Tag Io {
    It "合成の試験ブックの山（tebunko-perfdata の xlsx_answers）を取ってある（無い手元では、下の確かめを飛ばす）" {
        assertXlsxCorpus
    }
}

Describe "make_xlsx_corpus.ps1 の仕様の表と、置いてある合成の試験ブック" -Tag Io -Skip:(-not $corpusPresent) {
    BeforeAll {
        # dot-source すると、関数と仕様の表だけを読み込む（ブックは作らない）。$OutDir は合成の山、$manifestPath は tebunko の manifest.tsv
        . "$PSScriptRoot\make_xlsx_corpus.ps1"
        $script:specs = @(getCorpusBookSpecs)
        $script:manifestRows = @{}
        $lines = [System.IO.File]::ReadAllLines($manifestPath, [System.Text.Encoding]::UTF8)
        $head = $lines[0] -split "`t"
        foreach ($line in @($lines | Select-Object -Skip 1)) {
            if (-not $line.StartsWith("corpus/")) { continue }
            $fields = $line -split "`t"
            $row = @{}
            for ($i = 0; $i -lt $head.Count; $i++) { $row[$head[$i]] = $(if ($i -lt $fields.Count) { $fields[$i] } else { "" }) }
            $manifestRows[$row.book] = $row
        }
        # 仕様の印（Excel で保存し直すブックは元のブックの印を使うので、仕様の表の順に数える）と、ZIP を直に書くブックのバイト列
        $script:results = New-Object System.Collections.Generic.List[object]
        $hashes = @{}
        foreach ($spec in $specs) {
            $relative = "corpus/$($spec.Name)$($spec.Ext)"
            $specHash = getCorpusSpecHash $spec (Join-Path $OutDir $relative.Replace("/", "\")) $hashes
            $hashes[$spec.Name] = $specHash.Hash
            $results.Add(@{ Spec = $spec; Relative = $relative; Hash = $specHash.Hash; Bytes = $specHash.Bytes })
        }
    }

    It "ZIP を直に書くブックは、作り直すと置いてあるブックとバイト単位で同じ" {
        $zip = @($results | Where-Object { $_.Spec.Maker -eq "zip" })
        $zip.Count | Should -BeGreaterThan 0
        $different = @(foreach ($result in $zip) {
                $path = Join-Path $OutDir $result.Relative.Replace("/", "\")
                if (-not (Test-Path -LiteralPath $path)) { "$($result.Relative)（無い）"; continue }
                $placed = [System.IO.File]::ReadAllBytes($path)
                if ($placed.Length -ne $result.Bytes.Length -or [Convert]::ToBase64String($placed) -ne [Convert]::ToBase64String($result.Bytes)) { $result.Relative }
            })
        ($different -join ", ") | Should -Be ""
    }

    It "どのブックも、仕様の印が manifest の spec と同じ（仕様を変えたら make_xlsx_corpus.ps1 で作り直す）" {
        $stale = @($results | Where-Object { -not $manifestRows.ContainsKey($_.Relative) -or $manifestRows[$_.Relative].spec -ne $_.Hash } | ForEach-Object { $_.Relative })
        ($stale -join ", ") | Should -Be ""
    }

    It "manifest の corpus/ の行は、仕様の表から作る行と同じで、仕様の表に無い行は無い" {
        $columns = @("book", "expect", "flags", "answers", "except", "findmiss", "maker", "spec", "dims", "note")
        $different = @(foreach ($result in $results) {
                if (-not $manifestRows.ContainsKey($result.Relative)) { continue }
                $expected = newManifestRow $result.Relative $result.Spec $result.Hash
                foreach ($column in $columns) {
                    if ([string]$expected.$column -cne [string]$manifestRows[$result.Relative][$column]) { "$($result.Relative) の $column" }
                }
            })
        ($different -join ", ") | Should -Be ""
        $extra = @($manifestRows.Keys | Where-Object { $key = $_; @($results | Where-Object { $_.Relative -eq $key }).Count -eq 0 })
        ($extra -join ", ") | Should -Be ""
    }
}
