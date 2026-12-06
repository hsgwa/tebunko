# gram 索引の 記録まで の区画を C# の部品（scripts\native\GramBuilder.cs）で作る道のテスト（docs/design/index-data/gram-index.md「区画の形」）。
# 同じ本文インデックスのファイルから、C# の道（getNativeCore）と PowerShell の道（setNativeCoreEnabled $false）で区画を作り、
#   ・見出しの数・文書の表（記録の数を除く）・辞書・文書の一覧がバイト単位で同じ
#   ・記録の一覧（RECL）を、ここに書いた PowerShell の読み手で戻すと、本文を 1 行ずつ数えた答えと同じ（よく出る 2-gram は塊が空）
# ことを表で確かめる。scripts\native\ に DLL を置いた run（CI の「DLL あり」）だけ流す。
BeforeDiscovery {
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:putRawContentIndex {
        # インデックス index の folder に、本文インデックスのファイルを 1 つ置く。中身は text の UTF-16 の単位をそのまま書く
        # （不正なサロゲートもそのまま）。bom が $false なら BOM を付けない。extra は後ろに足すバイト（奇数の長さを作る）
        param ([string]$root, [string]$folder, [string]$text, [bool]$bom = $true, [byte[]]$extra = @())
        $path = "$root\営業\$folder\content_index.xlsx.001.tsv"
        [void][System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path))
        $head = if ($bom) { 2 } else { 0 }
        $bytes = New-Object byte[] ($head + 2 * $text.Length + $extra.Length)
        if ($bom) { $bytes[0] = 0xFF; $bytes[1] = 0xFE }
        for ($i = 0; $i -lt $text.Length; $i++) {
            $code = [int]$text[$i]
            $bytes[$head + 2 * $i] = [byte]($code -band 0xFF)
            $bytes[$head + 2 * $i + 1] = [byte]($code -shr 8)
        }
        [System.Array]::Copy($extra, 0, $bytes, $head + 2 * $text.Length, $extra.Length)
        [System.IO.File]::WriteAllBytes($path, $bytes)
    }

    function script:buildBothWays {
        # 同じ本文インデックス（index の「営業」）から、C# の道（gram\cs）と PowerShell の道（gram\ps）で gram 索引を作り、2 つの置き場を返す
        param ([string]$base, [int]$workers = 0)
        $index = "$base\index"
        $cs = "$base\gram\cs"
        $ps = "$base\gram\ps"
        [void](updateGramIndexOf $index $cs "営業" $null $workers)
        setNativeCoreEnabled $false
        try {
            [void](updateGramIndexOf $index $ps "営業" $null $workers)
        } finally {
            setNativeCoreEnabled $true
        }
        return @{ Index = $index; Cs = "$cs\営業"; Ps = "$ps\営業" }
    }

    function script:readSegmentFile {
        # 区画のファイルを読み、見出しと部分ごとのバイト列を返す
        param ([string]$path)
        $bytes = [System.IO.File]::ReadAllBytes($path)
        $header = convertFromGramSegmentHeader $bytes
        $parts = @{}
        foreach ($tag in $header.Parts.Keys) {
            $part = $header.Parts[$tag]
            $parts[$tag] = New-Object byte[] $part.Length
            [System.Array]::Copy($bytes, $part.Offset, $parts[$tag], 0, $part.Length)
        }
        return @{ Header = $header; Parts = $parts; Bytes = $bytes }
    }

    function script:hexOf {
        param ([byte[]]$bytes)
        return [System.BitConverter]::ToString($bytes)
    }

    function script:documentsWithoutRecords {
        # 文書の表のうち、記録の数（int32 × 文書の数）を除いた部分（更新日時・大きさ・相対パス）
        param ($segment)
        $files = $segment.Header.FileCount
        $docs = $segment.Parts["DOCS"]
        $out = New-Object byte[] ($docs.Length - 4 * $files)
        [System.Array]::Copy($docs, 0, $out, 0, 16 * $files)
        [System.Array]::Copy($docs, 20 * $files, $out, 16 * $files, $docs.Length - 20 * $files)
        return , $out
    }

    function script:readVarint {
        param ([byte[]]$bytes, [ref]$position)
        $value = 0L
        $shift = 0
        while ($true) {
            $b = $bytes[$position.Value]
            $position.Value++
            $value = $value -bor ([long]($b -band 0x7F) -shl $shift)
            if (($b -band 0x80) -eq 0) { return $value }
            $shift += 7
        }
    }

    function script:expandBlock {
        # 記録の一覧の塊 1 つを戻した中身（縮め方の 1 バイトを見る）
        param ([byte[]]$block)
        if ($block[0] -eq 0) {
            $out = New-Object byte[] ($block.Length - 1)
            [System.Array]::Copy($block, 1, $out, 0, $out.Length)
            return , $out
        }
        $block[0] | Should -Be 1
        $script:deflatedBlocks++
        $position = 1
        $length = readVarint $block ([ref]$position)
        $source = [System.IO.MemoryStream]::new($block, $position, $block.Length - $position)
        $deflate = [System.IO.Compression.DeflateStream]::new($source, [System.IO.Compression.CompressionMode]::Decompress)
        $out = New-Object byte[] $length
        $done = 0
        while ($done -lt $length) {
            $read = $deflate.Read($out, $done, $length - $done)
            if ($read -le 0) { break }
            $done += $read
        }
        $deflate.Dispose()
        $done | Should -Be $length
        $length | Should -BeGreaterOrEqual 64
        return , $out
    }

    function script:readRecordList {
        # 記録の一覧を戻す。@{ Permille; Frequent（K）; Records（"2-gram の値:文書の番号" → 記録の番号の並び（, 区切り））; Empty（塊が空の 2-gram の値） }
        param ($segment)
        $recl = $segment.Parts["RECL"]
        $dict = $segment.Parts["DICT"]
        $docl = $segment.Parts["DOCL"]
        $g = $segment.Header.GramCount
        $grams = New-Object 'uint32[]' $g
        [System.Buffer]::BlockCopy($dict, 0, $grams, 0, 4 * $g)
        $offsets = New-Object 'int[]' ($g + 1)
        [System.Buffer]::BlockCopy($dict, 4 * $g, $offsets, 0, 4 * ($g + 1))
        $owners = New-Object 'int[]' $segment.Header.PostingCount
        [System.Buffer]::BlockCopy($docl, 0, $owners, 0, $docl.Length)
        $recl.Length | Should -Be (16 + 8 * $g + [System.BitConverter]::ToInt64($recl, 8 + 8 * $g))
        $result = @{ Permille = [System.BitConverter]::ToInt32($recl, 0); Frequent = [System.BitConverter]::ToInt32($recl, 4); Records = @{}; Empty = New-Object System.Collections.Generic.List[uint32] }
        $base = 16 + 8 * $g
        for ($t = 0; $t -lt $g; $t++) {
            $start = [System.BitConverter]::ToInt64($recl, 8 + 8 * $t)
            $end = [System.BitConverter]::ToInt64($recl, 16 + 8 * $t)
            $end | Should -BeGreaterOrEqual $start
            if ($end -eq $start) {
                $result.Empty.Add($grams[$t])
                continue
            }
            $block = New-Object byte[] ($end - $start)
            [System.Array]::Copy($recl, $base + $start, $block, 0, $block.Length)
            $body = expandBlock $block
            $position = 0
            for ($p = $offsets[$t]; $p -lt $offsets[$t + 1]; $p++) {
                $length = readVarint $body ([ref]$position)
                $stop = $position + $length
                $records = New-Object System.Collections.Generic.List[long]
                $previous = -1L
                while ($position -lt $stop) {
                    $previous = $previous + (readVarint $body ([ref]$position)) + 1
                    $records.Add($previous)
                }
                if ($records.Count -gt 0) {
                    $result.Records["$($grams[$t]):$($owners[$p])"] = ($records -join ",")
                }
            }
            $position | Should -Be $body.Length
        }
        return $result
    }

    function script:countTruth {
        # 区画の文書（名前の順）の本文を 1 行ずつ読んで数えた答え。
        # @{ Records（"2-gram の値:文書の番号" → 記録の番号の並び）; Counts（2-gram の値 → 含む記録の数の合計）; Lines（文書ごとの記録の数） }
        param ([string]$indexRoot, [string[]]$names)
        $truth = @{ Records = @{}; Counts = @{}; Lines = New-Object System.Collections.Generic.List[int] }
        for ($d = 0; $d -lt $names.Count; $d++) {
            $text = (readContentIndexText "$indexRoot\$($names[$d])").ToLowerInvariant()
            $lines = $text.Split([char]"`n")
            $count = $lines.Count
            if ($text.Length -eq 0 -or $text.EndsWith("`n")) { $count-- }
            $truth.Lines.Add($count)
            $found = @{}
            for ($r = 0; $r -lt $count; $r++) {
                $line = $lines[$r]
                if ($line.Length -gt 0 -and $line[0] -eq [char]0x1E) { continue }
                $seen = New-Object 'System.Collections.Generic.HashSet[uint32]'
                for ($p = 0; $p + 1 -lt $line.Length; $p++) {
                    [void]$seen.Add([uint32]([long][int]$line[$p] + 65536L * [long][int]$line[$p + 1]))
                }
                foreach ($gram in $seen) {
                    $key = "${gram}:$d"
                    if (!$found.ContainsKey($key)) { $found[$key] = New-Object System.Collections.Generic.List[long] }
                    $found[$key].Add($r)
                    $truth.Counts[$gram] = [long]$truth.Counts[$gram] + 1
                }
            }
            foreach ($key in $found.Keys) { $truth.Records[$key] = ($found[$key] -join ",") }
        }
        return $truth
    }

    function script:assertRecordList {
        # 区画 1 つの記録の一覧が、本文を数えた答えと同じか（よく出る 2-gram は塊が空で、数の大きい順・同じなら値の小さい順に K 個ちょうど）
        param ($segment, [string]$indexRoot, [string[]]$names)
        $truth = countTruth $indexRoot $names
        $records = New-Object 'int[]' $segment.Header.FileCount
        [System.Buffer]::BlockCopy($segment.Parts["DOCS"], 16 * $segment.Header.FileCount, $records, 0, 4 * $records.Length)
        ($records -join ",") | Should -Be ($truth.Lines -join ",")
        $read = readRecordList $segment
        $g = $segment.Header.GramCount
        $k = [int][Math]::Floor(($g * ${gramFrequentPermille} + 999) / 1000)
        $read.Permille | Should -Be ${gramFrequentPermille}
        $read.Frequent | Should -Be $k
        $read.Empty.Count | Should -Be $k
        # よく出る 2-gram: 辞書の 2-gram を、数（記録を持たない 2-gram は 0）の大きい順・同じなら値の小さい順に並べた頭から K 個
        $dict = New-Object 'uint32[]' $g
        [System.Buffer]::BlockCopy($segment.Parts["DICT"], 0, $dict, 0, 4 * $g)
        $ranked = @($dict | Sort-Object -Property @{ Expression = { [long]$truth.Counts[$_] }; Descending = $true }, @{ Expression = { $_ }; Ascending = $true })
        $expectedEmpty = @($ranked | Select-Object -First $k | Sort-Object)
        (@($read.Empty | Sort-Object) -join ",") | Should -Be ($expectedEmpty -join ",")
        $frequent = New-Object 'System.Collections.Generic.HashSet[uint32]'
        foreach ($gram in $read.Empty) { [void]$frequent.Add($gram) }
        $want = @($truth.Records.Keys | Where-Object { !$frequent.Contains([uint32]($_.Split(":")[0])) } | Sort-Object)
        $got = @($read.Records.Keys | Sort-Object)
        ($got -join "|") | Should -Be ($want -join "|")
        foreach ($key in $want) {
            $read.Records[$key] | Should -Be $truth.Records[$key] -Because $key
        }
    }

    function script:assertSameAsPowerShell {
        # 2 つの置き場（C# の道・PowerShell の道）の区画が、文書まで の部分で同じで、C# の区画の記録の一覧が答えと同じか
        param ($built)
        $csToc = readGramToc $built.Cs
        $psToc = readGramToc $built.Ps
        $csToc.Segments.Count | Should -Be $psToc.Segments.Count
        $csToc.Segments.Count | Should -BeGreaterThan 0
        for ($i = 0; $i -lt $csToc.Segments.Count; $i++) {
            $cs = readSegmentFile "$($built.Cs)\$($csToc.Segments[$i].Name)"
            $ps = readSegmentFile "$($built.Ps)\$($psToc.Segments[$i].Name)"
            $cs.Header.Granularity | Should -BeExactly "record"
            $ps.Header.Granularity | Should -BeExactly "document"
            $cs.Header.FileCount | Should -Be $ps.Header.FileCount
            $cs.Header.GramCount | Should -Be $ps.Header.GramCount
            $cs.Header.PostingCount | Should -Be $ps.Header.PostingCount
            (hexOf (documentsWithoutRecords $cs)) | Should -Be (hexOf (documentsWithoutRecords $ps))
            (hexOf $cs.Parts["DICT"]) | Should -Be (hexOf $ps.Parts["DICT"])
            (hexOf $cs.Parts["DOCL"]) | Should -Be (hexOf $ps.Parts["DOCL"])
            @($cs.Header.Parts.Keys | Sort-Object) -join "," | Should -Be "DICT,DOCL,DOCS,RECL"
            $segment = openGramSegment "$($built.Cs)\$($csToc.Segments[$i].Name)" $csToc.Segments[$i].Length
            $segment | Should -Not -BeNullOrEmpty
            try { $names = $segment.Names } finally { closeGramSegments @($segment) }
            assertRecordList $cs $built.Index $names
        }
        # 記録の番号の並びの一時ファイルは残らない
        @([System.IO.Directory]::GetFiles($built.Cs, "*.tmp")).Count | Should -Be 0
    }
}

Describe "C# の部品で作る 記録まで の区画" -Tag Io -Skip:(!$dllPlaced) {
    It "<name>: 文書まで の部分が PowerShell の区画とバイト単位で同じで、記録の一覧が本文を数えた答えと同じ" -TestCases @(
        @{ name = "文字のそろえ方（大文字・トルコ語の İ と ı・ß と ẞ・ケルビン・オーム・全角・Σ と ς・デザレット文字・ムタヴルリ・チェロキー）"; texts = @(
                "$([char]0x1E) 版=2`nABC Hello WORLD İstanbul ıi`nStraße ẞ $([char]0x212A) $([char]0x2126)`n",
                "$([char]0x1E) 版=2`n$([char]0x1E) ファイル=a.xlsx`nＡＢＣ ａｂｃ ΣΑΣ ς`n$([char]0xD801)$([char]0xDC00)$([char]0xD801)$([char]0xDC28) $([char]0x1C90)$([char]0x13A0)$([char]0xA7AE)`n") }
        @{ name = "区切り（タブ・空白・U+2028・U+3000・行頭でない RS・CR・空の行・最後に改行が無い）"; texts = @(
                "$([char]0x1E) 版=2`n見積`t書 契約$([char]0x2028)期間　要約`r`n`n`nA$([char]0x1E)B 該当`n$([char]0x1E) シート=S`n最後の行",
                "`n`n$([char]0x1E) 版=2",
                "か$([char]0x3099)が ｱア あア") }
        @{ name = "メタ情報の行だけ・1 文字だけ・空のファイル"; texts = @("$([char]0x1E) 版=2`n$([char]0x1E) ファイル=b.xlsx`n", "あ", "") }
        @{ name = "不正なサロゲート（上位だけ・下位だけ）"; texts = @("前$([char]0xD800)後 単独$([char]0xDC00)の下位`n$([char]0xD83D)$([char]0xDE00)絵文字") }
    ) {
        param ($name, $texts)
        $base = "$TestDrive\n$([guid]::NewGuid().ToString('N'))"
        for ($i = 0; $i -lt $texts.Count; $i++) { putRawContentIndex "$base\index" "f$i" $texts[$i] }
        assertSameAsPowerShell (buildBothWays $base)
    }

    It "同じ 2-gram を多くの文書が持つ（辞書の並べ替えで、同じ 2-gram の中の文書の順が入れ替わる）・スレッドに分けて数える" {
        $base = "$TestDrive\many"
        $random = [System.Random]::new(11)
        $words = @("見積書", "契約書", "請求書", "注文", "納品", "Hello", "World", "要約", "期間", "該当")
        for ($i = 0; $i -lt 60; $i++) {
            $lines = New-Object System.Collections.Generic.List[string]
            $lines.Add("$([char]0x1E) 版=2")
            for ($l = 0; $l -lt 30; $l++) {
                $line = (@(1..6 | ForEach-Object { $words[$random.Next($words.Count)] + [string]$random.Next(100) }) -join " ")
                $lines.Add($line)
            }
            putRawContentIndex "$base\index" ("d{0:D3}" -f $i) (($lines -join "`n") + "`n")
        }
        ${gramTaskFiles} = 7
        $script:deflatedBlocks = 0
        $built = buildBothWays $base 3
        # 並べ替えで、同じ 2-gram の中の文書の順が昇順でない行がある（C# も同じ並べ方をしないと文書の一覧が合わない場面）
        $ps = readSegmentFile "$($built.Ps)\$((readGramToc $built.Ps).Segments[0].Name)"
        $owners = New-Object 'int[]' $ps.Header.PostingCount
        [System.Buffer]::BlockCopy($ps.Parts["DOCL"], 0, $owners, 0, $ps.Parts["DOCL"].Length)
        $offsets = New-Object 'int[]' ($ps.Header.GramCount + 1)
        [System.Buffer]::BlockCopy($ps.Parts["DICT"], 4 * $ps.Header.GramCount, $offsets, 0, 4 * $offsets.Length)
        $scrambled = 0
        for ($t = 0; $t -lt $ps.Header.GramCount; $t++) {
            for ($p = $offsets[$t] + 1; $p -lt $offsets[$t + 1]; $p++) { if ($owners[$p] -lt $owners[$p - 1]) { $scrambled++; break } }
        }
        $scrambled | Should -BeGreaterThan 0
        assertSameAsPowerShell $built
        # 中身が 64 バイト以上の塊は Deflate で縮める（縮め方 01 の塊も戻せる）
        $script:deflatedBlocks | Should -BeGreaterThan 0
    }

    It "組の数の上限で区画が複数に分かれても、区画ごとに同じ" {
        $base = "$TestDrive\batches"
        for ($i = 0; $i -lt 8; $i++) { putRawContentIndex "$base\index" "b$i" "$([char]0x1E) 版=2`n帳票 $i の本文 見積書 第 $i 版`n別の行 $i" }
        ${gramBatchPostings} = 40
        $built = buildBothWays $base
        (readGramToc $built.Cs).Segments.Count | Should -BeGreaterThan 1
        assertSameAsPowerShell $built
    }

    It "インデックス作成を重ねて段階的にまとめ直しても、C# の道と PowerShell の道で同じ区画になる" {
        $base = "$TestDrive\steps"
        for ($i = 0; $i -lt 6; $i++) { putRawContentIndex "$base\index" "b$i" "$([char]0x1E) 版=2`n帳票 $i の本文 見積書`n別の行 $i" }
        ${gramMergeFloorBytes} = 0
        [void](buildBothWays $base)
        $merged = 0
        for ($run = 1; $run -le 5; $run++) {
            putRawContentIndex "$base\index" "n$run" "追加の帳票 $run`n請求書 $run"
            if ($run -eq 3) { putRawContentIndex "$base\index" "n1" "書き換えた帳票`n請求書" }
            $built = buildBothWays $base
            if ((readGramToc $built.Cs).Old.Count -gt 0) { $merged++ }
        }
        $merged | Should -BeGreaterThan 0
        assertSameAsPowerShell $built
    }

    It "BOM が無い・奇数の長さのファイルも、PowerShell と同じ読み方で同じ区画になる" {
        $base = "$TestDrive\nobom"
        putRawContentIndex "$base\index" "a" "BOM の無い 本文" $false
        putRawContentIndex "$base\index" "b" "奇数の 長さ" $true ([byte[]]@(0x41))
        putRawContentIndex "$base\index" "c" "ふつうの 本文"
        assertSameAsPowerShell (buildBothWays $base)
    }

    It "大きすぎるファイルと読めないファイルは、どちらの道でも区画に載らない" {
        $base = "$TestDrive\skip"
        putRawContentIndex "$base\index" "a" "ふつうの本文"
        putRawContentIndex "$base\index" "b" ("大きい本文" * 40)
        putRawContentIndex "$base\index" "c" "読めない本文"
        ${contentIndexSearchMaxBytes} = 300
        $lock = [System.IO.File]::Open("$base\index\営業\c\content_index.xlsx.001.tsv", [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
        try {
            $built = buildBothWays $base 1
        } finally {
            $lock.Dispose()
        }
        $segment = readSegmentFile "$($built.Cs)\$((readGramToc $built.Cs).Segments[0].Name)"
        $segment.Header.FileCount | Should -Be 1
        assertSameAsPowerShell $built
    }

    It "区画を書く途中で C# の部品が例外を出したら、書きかけの区画と記録の番号の並びの一時ファイルを消し、PowerShell の道で作る" {
        $base = "$TestDrive\writefail"
        putRawContentIndex "$base\index" "a" "見積書の本文"
        putRawContentIndex "$base\index" "b" "請求書の本文"
        Mock writeNativeGramParts { throw "C# の部品の例外" }
        $result = updateGramIndexOf "$base\index" "$base\gram" "営業" $null 1
        Should -Invoke writeNativeGramParts -Times 1 -Exactly
        $result.Files | Should -Be 2
        $dir = "$base\gram\営業"
        @([System.IO.Directory]::GetFiles($dir) | ForEach-Object { [System.IO.Path]::GetFileName($_) }) -join "," | Should -Be "c0000000001.seg,native_failed.txt,toc.tsv"
        $result.NativeFailed | Should -Match "C# の部品の例外"
        readGramNativeFailedMark $dir | Should -BeExactly (getNativeCoreStatus).Mark
        (readSegmentFile "$dir\c0000000001.seg").Header.Granularity | Should -BeExactly "document"
    }

    It "DLL なし（PowerShell の道）では今と同じ 文書まで の区画を作り、C# の道で作った 記録まで の区画は作り直さない" {
        $base = "$TestDrive\nodll"
        putRawContentIndex "$base\index" "a" "見積書の本文"
        [void](updateGramIndexOf "$base\index" "$base\gram" "営業")
        setNativeCoreEnabled $false
        try {
            $again = updateGramIndexOf "$base\index" "$base\gram" "営業"
            $again.Files | Should -Be 0
            (testGramIndexWanted "$base\gram\営業" (getGramBuildGranularity $false)) | Should -BeFalse
            putRawContentIndex "$base\index" "b" "請求書の本文"
            $added = updateGramIndexOf "$base\index" "$base\gram" "営業"
            $added.Files | Should -Be 1
            $added.Merged | Should -BeFalse
        } finally {
            setNativeCoreEnabled $true
        }
        $toc = readGramToc "$base\gram\営業"
        @($toc.Segments | ForEach-Object { (readSegmentFile "$base\gram\営業\$($_.Name)").Header.Granularity }) -join "," | Should -Be "record,document"
    }

    It "DLL を後から入れると、文書まで の区画を 記録まで に作り直す（インデックス作成の回・画面を開いたときの裏の仕事）" {
        $base = "$TestDrive\later"
        putRawContentIndex "$base\index" "a" "見積書の本文"
        putRawContentIndex "$base\index" "b" "請求書の本文"
        setNativeCoreEnabled $false
        try {
            [void](updateGramIndexOf "$base\index" "$base\gram" "営業")
        } finally {
            setNativeCoreEnabled $true
        }
        (testGramIndexWanted "$base\gram\営業" (getGramBuildGranularity $true)) | Should -BeTrue
        # 前の版の DLL で失敗した印があっても、版が違うので作り直しを試し、作れたら印を消す
        writeGramNativeFailedMark "$base\gram\営業" "前の版の印"
        $summary = updateGramIndexes "$base\index" "$base\gram" $null 1 $true
        readGramNativeFailedMark "$base\gram\営業" | Should -BeExactly ""
        $summary.Files | Should -Be 2
        $toc = readGramToc "$base\gram\営業"
        $toc.Old.Count | Should -Be 1
        @($toc.Segments | ForEach-Object { (readSegmentFile "$base\gram\営業\$($_.Name)").Header.Granularity }) -join "," | Should -Be "record"
        (testGramIndexWanted "$base\gram\営業" (getGramBuildGranularity $true)) | Should -BeFalse
        (updateGramIndexes "$base\index" "$base\gram" $null 1 $true).Files | Should -Be 0
    }
}

Describe "記録まで の区画の見本（tests\testdata\compat\gram\v2-record）" -Tag Io {
    It "PowerShell は文書までの部分を読んで絞れ、記録の一覧はこの形で戻せる（この見本は変えない・消さない。形を変えるなら新しい見本を足す）" {
        $dir = "${testDataDir}\compat\gram\v2-record"
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $path = "$dir\$($toc.Segments[0].Name)"
        $segment = openGramSegment $path $toc.Segments[0].Length
        $segment | Should -Not -BeNullOrEmpty
        try {
            $segment.Header.Granularity | Should -BeExactly "record"
            $candidates = getGramCandidates $segment (getSearchGramValues "モニター")
            (@($candidates | Sort-Object | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
            $names = $segment.Names
        } finally {
            closeGramSegments @($segment)
        }
        $read = readRecordList (readSegmentFile $path)
        $read.Permille | Should -Be 5
        $read.Frequent | Should -Be 1
        # 「モニ」は文書 0（営業\a）の記録 5（版・ファイル名・種類・シート・対象の 5 つのメタ情報の行の次の行）に出る
        $read.Records["$([uint32]([long][int][char]'モ' + 65536L * [int][char]'ニ')):0"] | Should -Be "5"
        # よく出る 2-gram（1 つ）は塊が空
        $read.Empty.Count | Should -Be 1
    }
}
