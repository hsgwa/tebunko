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

    function script:readRecordTable {
        # 記録の表（今は REC2。前の名前の見本は tag に RECT を渡す）を戻す。@{ Interval; Points（文書ごとの、点の文字の位置の配列） }
        param ($segment, [string]$tag = ${gramPartRecordTable})
        $rect = $segment.Parts[$tag]
        $f = $segment.Header.FileCount
        $starts = New-Object 'int[]' ($f + 1)
        [System.Buffer]::BlockCopy($rect, 4, $starts, 0, 4 * ($f + 1))
        $rect.Length | Should -Be (8 + 4 * $f + 4 * $starts[$f])
        $all = New-Object 'int[]' $starts[$f]
        [System.Buffer]::BlockCopy($rect, 8 + 4 * $f, $all, 0, 4 * $all.Length)
        $points = New-Object 'object[]' $f
        for ($d = 0; $d -lt $f; $d++) {
            $starts[$d + 1] | Should -BeGreaterOrEqual $starts[$d]
            $points[$d] = [int[]]@(if ($starts[$d + 1] -gt $starts[$d]) { $all[$starts[$d]..($starts[$d + 1] - 1)] })
        }
        return @{ Interval = [System.BitConverter]::ToInt32($rect, 0); Points = $points }
    }

    function script:readPlaceTable {
        # 場所の表（PLA2）を戻す。文書ごとの、場所（@{ Start（始まりの記録）; End（終わりの記録）; Text（場所の文字） }）の並び
        param ($segment, [string]$tag = ${gramPartPlaceTable})
        $plac = $segment.Parts[$tag]
        $f = $segment.Header.FileCount
        $starts = New-Object 'int[]' ($f + 1)
        [System.Buffer]::BlockCopy($plac, 0, $starts, 0, 4 * ($f + 1))
        $n = $starts[$f]
        $entries = New-Object 'int[]' (4 * $n)
        [System.Buffer]::BlockCopy($plac, 4 * ($f + 1), $entries, 0, 16 * $n)
        $textAt = 4 * ($f + 1) + 16 * $n
        $docs = New-Object 'object[]' $f
        $next = 0
        for ($d = 0; $d -lt $f; $d++) {
            $list = New-Object System.Collections.Generic.List[hashtable]
            for ($k = $starts[$d]; $k -lt $starts[$d + 1]; $k++) {
                $e = 4 * $k
                # 文字の並びは、場所の順に隙間なくつながる
                $entries[$e + 2] | Should -Be $next
                $next += $entries[$e + 3]
                $list.Add(@{ Start = $entries[$e]; End = $entries[$e + 1]; Text = [System.Text.Encoding]::UTF8.GetString($plac, $textAt + $entries[$e + 2], $entries[$e + 3]) })
            }
            $docs[$d] = $list
        }
        $plac.Length | Should -Be ($textAt + $next)
        return , $docs
    }

    function script:getPlaceRecords {
        # 今の照合の場所の文字の範囲 [start, end)（readContentIndexPlaces の Start・End）に文字か LF が 1 つでも入る記録（行）の番号の並びと、
        # そのうち行の中身（LF を除く）が範囲に収まりきらない記録があるか。heads・tails は記録ごとの行の頭と、行の中身の終わり（LF の位置かファイルの終わり）
        param ([int[]]$heads, [int[]]$tails, [int]$length, [int]$start, [int]$end, [string]$text = $null)
        $found = New-Object System.Collections.Generic.List[int]
        $partial = $false
        for ($r = 0; $r -lt $heads.Count; $r++) {
            $stop = if ($tails[$r] -lt $length) { $tails[$r] + 1 } else { $tails[$r] }
            if ($heads[$r] -ge $end -or $stop -le $start) { continue }
            $found.Add($r)
            if ($heads[$r] -lt $start -or $tails[$r] -gt $end) { $partial = $true }
        }
        # 場所の中身に頭が RS の行がある（表なしにする文書）
        $markLine = $false
        foreach ($r in $found) {
            if ($null -ne $text -and $heads[$r] -ge $start -and $heads[$r] -lt [Math]::Min($end, $text.Length) -and $text[$heads[$r]] -eq [char]0x1E) { $markLine = $true }
        }
        return @{ Records = $found; Partial = $partial; MarkLine = $markLine }
    }

    function script:testVersionElsewhere {
        # 版の行（readContentIndexPlaces が読む RS の後の「版=」）が、記録 0（最初の LF より前）でない所にあるか（表なしにする文書）
        param ([string]$text)
        $rs = [char]0x1E
        $pos = $text.IndexOf($rs)
        while ($pos -ge 0) {
            $lineEnd = $text.IndexOf([char]10, $pos)
            if ($lineEnd -lt 0) { $lineEnd = $text.Length }
            $line = if ($pos + 2 -le $lineEnd) { $text.Substring($pos + 2, $lineEnd - $pos - 2) } else { "" }
            $eq = $line.IndexOf("=", [System.StringComparison]::CurrentCulture)
            if ($eq -gt 0 -and $line.Substring(0, $eq) -eq "版" -and $pos -gt 0 -and $text.LastIndexOf([char]10, $pos - 1) -ge 0) { return $true }
            $pos = if ($lineEnd -lt $text.Length) { $text.IndexOf($rs, $lineEnd + 1) } else { -1 }
        }
        return $false
    }

    function script:assertTables {
        # 区画 1 つの記録の表と場所の表が、本文から求めた答えと同じか（gram-index.md「記録の表（REC2）」「場所の表（PLA2）」）。
        #   記録の表: 点の数は 切り上げ(R / S)（表なしの文書は 0）。点 k の文字の位置へ（ファイルの中のバイトの位置 2 + 2 × 値で）飛んで読んだ行が、
        #             本文を頭から LF で分けた記録 S × k の行と同じ
        #   場所の表: readContentIndexPlaces が開いた順の全部の場所（開いてよい名前でない元のファイルの場所も含む）と同じ並びで、場所ごとの記録の範囲が、
        #             今の照合の場所の文字の範囲に文字が入る記録の全部とちょうど同じ（記録の番号の丸めに頼らず、行ごとに文字の範囲で確かめる）。
        #             場所の文字だけから readContentIndexPlaces で求めた元のファイル名・場所の名前・セル番地の行か・開始行が、本文から求めたものと同じ
        #   表なし: 頭が UTF-16LE の BOM（FF FE）でない文書と、ある場所の範囲に行の一部だけが入る文書
        #           （記録の範囲で表せない）は、点も場所も 0
        param ($segment, [string]$indexRoot, [string[]]$names)
        $table = readRecordTable $segment
        $table.Interval | Should -Be ${gramRecordPointInterval}
        $s = ${gramRecordPointInterval}
        $places = readPlaceTable $segment
        for ($d = 0; $d -lt $names.Count; $d++) {
            $path = "$indexRoot\$($names[$d])"
            $bytes = [System.IO.File]::ReadAllBytes($path)
            $text = readContentIndexText $path
            $lines = $text.Split([char]10)
            $records = $lines.Count
            if ($text.Length -eq 0 -or $text.EndsWith("`n")) { $records-- }
            $bom = $bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE
            $heads = New-Object 'int[]' $records
            $tails = New-Object 'int[]' $records
            $at = 0
            for ($r = 0; $r -lt $records; $r++) {
                $heads[$r] = $at
                $tails[$r] = $at + $lines[$r].Length
                $at = $tails[$r] + 1
            }
            # 開いてよい名前でない元のファイルの場所も数えるため、名前の判定を外して頭から読む（版の行が無い文書は検索でも読めないので場所を比べない）
            Mock testSourceBookName { $true }
            try { $want = readContentIndexPlaces $text } catch { $want = $null }
            $spans = @(if ($null -ne $want) { foreach ($place in $want) { getPlaceRecords $heads $tails $text.Length $place.Start $place.End $text } })
            $tableless = !$bom -or @($spans | Where-Object { $_.Partial -or $_.MarkLine }).Count -gt 0 -or (testVersionElsewhere $text)
            $points = $table.Points[$d]
            $points.Count | Should -Be $(if ($tableless) { 0 } else { [int][Math]::Ceiling($records / $s) }) -Because $names[$d]
            for ($k = 0; $k -lt $points.Count; $k++) {
                $at = 2 + 2 * $points[$k]
                $rest = [System.Text.Encoding]::Unicode.GetString($bytes, $at, $bytes.Length - $at)
                $lf = $rest.IndexOf([char]10)
                $line = if ($lf -ge 0) { $rest.Substring(0, $lf) } else { $rest }
                $line | Should -BeExactly $lines[$s * $k] -Because "$($names[$d]) の点 $k"
            }
            $got = $places[$d]
            if ($tableless) {
                $got.Count | Should -Be 0 -Because "$($names[$d]) は表なし"
                continue
            }
            if ($null -eq $want) { continue }
            $got.Count | Should -Be $want.Count -Because $names[$d]
            for ($k = 0; $k -lt $want.Count; $k++) {
                $because = "$($names[$d]) の場所 $k"
                $got[$k].End | Should -BeGreaterOrEqual $got[$k].Start -Because $because
                $range = @(if ($got[$k].End -gt $got[$k].Start) { $got[$k].Start..($got[$k].End - 1) })
                ($range -join ",") | Should -Be (@($spans[$k].Records) -join ",") -Because $because
                $got[$k].Text | Should -Match "^ファイル名=" -Because $because
                $mini = "$([char]0x1E) 版=${contentIndexSplitVersion}`n" + ((@($got[$k].Text.Split([char]10)) | ForEach-Object { "$([char]0x1E) $_" }) -join "`n") + "`n"
                $again = readContentIndexPlaces $mini
                $again.Count | Should -Be 1 -Because $because
                foreach ($key in @("Book", "Location", "CellPrefixed", "FirstLine")) {
                    $again[0][$key] | Should -BeExactly $want[$k][$key] -Because "$because の $key"
                }
            }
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
            @($cs.Header.Parts.Keys | Sort-Object) -join "," | Should -Be "DICT,DOCL,DOCS,PLA2,REC2,RECL"
            $segment = openGramSegment "$($built.Cs)\$($csToc.Segments[$i].Name)" $csToc.Segments[$i].Length
            $segment | Should -Not -BeNullOrEmpty
            try { $names = $segment.Names } finally { closeGramSegments @($segment) }
            assertRecordList $cs $built.Index $names
            assertTables $cs $built.Index $names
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

    It "記録の表と場所の表（点の間隔 <interval>）: 点から飛んだ行が頭から数えた行と同じで、場所の並びと記録の範囲が readContentIndexPlaces と同じ" -TestCases @(
        @{ interval = 64 }
        @{ interval = 4 }
    ) {
        param ($interval)
        $rs = [char]0x1E
        $base = "$TestDrive\tables$interval"
        $body = { param ([string]$word, [int]$count) (@(1..$count | ForEach-Object { "$word $_`t見積書 $_" }) -join "`n") + "`n" }
        # 場所の境目が点と点の間にある・中身の無い場所（メタ情報の行が続く）・図形（セル番地の行）・開いてよい名前でない元のファイル（.hta）の場所・
        # 非表示のスライド・分けた塊の「開始行」・空の行・最後の行に改行が無い
        $mixed = "$rs 版=3`n$rs ファイル名=見積.xlsx`n$rs 種類=Excel`n$rs シート=一覧`n" + (& $body "一覧" 70) +
            "$rs シート=空`n$rs シート=図`n$rs 対象=図形`nA1`t四角の文字`n`n" +
            "$rs ファイル名=x.hta`n$rs 種類=`n$rs シート=隠し`n" + (& $body "隠し" 5) +
            "$rs ファイル名=説明.pptx`n$rs 種類=PowerPoint`n$rs スライド=2`n$rs 非表示=はい`n" + (& $body "スライド" 64) +
            "$rs ファイル名=見積.xlsx`n$rs 種類=Excel`n$rs シート=一覧`n$rs 開始行=71`n" + (& $body "続き" 9) + "最後の行"
        putRawContentIndex "$base\index" "a" $mixed
        # 64 行未満で空の行が続く・ちょうど 64 行・65 行・メタ情報の行だけ・BOM だけ（記録 0）・BOM が無い・奇数の長さ
        putRawContentIndex "$base\index" "b" ("$rs 版=2`n$rs ファイル名=a.docx`n$rs 部分=本文`n本文`n`n`n空の行の後`n`n")
        putRawContentIndex "$base\index" "c" ("$rs 版=2`n$rs ファイル名=b.txt`n$rs 部分=本文`n" + (& $body "行" 61))
        putRawContentIndex "$base\index" "d" ("$rs 版=2`n$rs ファイル名=b.txt`n$rs 部分=本文`n" + (& $body "行" 62))
        putRawContentIndex "$base\index" "e" "$rs 版=2`n$rs ファイル名=c.pdf`n$rs ページ=1`n$rs ページ=2`n"
        putRawContentIndex "$base\index" "f" ""
        putRawContentIndex "$base\index" "g" ("$rs 版=2`n$rs ファイル名=d.txt`n$rs 部分=本文`n" + (& $body "BOM なし" 70)) $false
        putRawContentIndex "$base\index" "h" ("$rs 版=2`n$rs ファイル名=e.txt`n$rs 部分=本文`n" + (& $body "奇数" 70)) $true ([byte[]]@(0x41))
        # 場所の中の行の途中の RS から次の場所が始まる（今の照合は abc を「部分=本文」の中身にするが、記録の範囲で表せないので表なし）
        putRawContentIndex "$base\index" "i" ("$rs 版=2`n$rs ファイル名=a.txt`n$rs 部分=本文`n行1`nabc$rs シート=X`n行2`n")
        # 2 つ目の点より前に不正なサロゲート（単独の上位・単独の下位・行の終わりの上位）がある（読むと U+FFFD 1 文字になり、文字の位置がずれない）
        putRawContentIndex "$base\index" "j" ("$rs 版=2`n$rs ファイル名=f.txt`n$rs 部分=本文`n前$([char]0xD800)後`n単独$([char]0xDC00)の下位`n末$([char]0xD83D)`n" + (& $body "サロゲート" 70))
        # 頭が FF FE 00 00（UTF-32LE の BOM と同じ並び）。読み方（readContentIndexText と同じ StreamReader）は渡した UTF-16LE の BOM を先に見るので、
        # UTF-16LE の頭の U+0000 として読み、表を作る（点の文字の位置からバイトの位置が決まる）
        putRawContentIndex "$base\index" "k" ("$([char]0)$rs 版=2`n$rs ファイル名=g.txt`n$rs 部分=本文`n" + (& $body "UTF-32" 70))
        ${gramRecordPointInterval} = $interval
        $built = buildBothWays $base
        assertSameAsPowerShell $built
        $toc = readGramToc $built.Cs
        $segment = readSegmentFile "$($built.Cs)\$($toc.Segments[0].Name)"
        $table = readRecordTable $segment
        $places = readPlaceTable $segment
        # 文書 a（名前の順で最初）: 開いてよい名前でない .hta の場所も番号を振って載る。場所の文字は、元のファイル名の行と、場所を開いた行と
        # その後ろのメタ情報の行（場所を開く前の「種類=」は入らない）
        @($places[0] | ForEach-Object { $_.Text.Split([char]10)[-1] }) -join "," | Should -Be "シート=一覧,シート=空,対象=図形,シート=隠し,非表示=はい,開始行=71"
        $places[0][3].Text | Should -BeExactly "ファイル名=x.hta`nシート=隠し"
        $places[0][2].Text | Should -BeExactly "ファイル名=見積.xlsx`nシート=図`n対象=図形"
        $places[0][1].Start | Should -Be $places[0][1].End
        # 64 行ちょうど（記録 0〜63 = 版の行・メタ情報 2 行・中身 61 行）は点 1 つ、65 行は点 2 つ。BOM だけ・BOM が無い文書は点が 0
        $table.Points[2].Count | Should -Be ([int][Math]::Ceiling(64 / $interval))
        $table.Points[3].Count | Should -Be ([int][Math]::Ceiling(65 / $interval))
        $table.Points[5].Count | Should -Be 0
        $table.Points[6].Count | Should -Be 0
        $places[6].Count | Should -Be 0
        # 行の途中の RS で場所が分かれる文書は表なし。不正なサロゲートの後ろの点もある。頭が FF FE 00 00 の文書は UTF-16LE として表を作る
        $table.Points[8].Count | Should -Be 0
        $places[8].Count | Should -Be 0
        $table.Points[9].Count | Should -Be ([int][Math]::Ceiling(76 / $interval))
        $table.Points[10].Count | Should -Be ([int][Math]::Ceiling(73 / $interval))
        $places[10].Count | Should -Be 1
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
        # 記録の表・場所の表を足す前の区画なので、2 つの部分を持たない（途中から読む変更は、この区画の文書を頭から全部読む）
        @((readSegmentFile $path).Header.Parts.Keys | Sort-Object) -join "," | Should -Be "DICT,DOCL,DOCS,RECL"
    }
}

Describe "記録の表・場所の表を持つ区画の見本（tests\testdata\compat\gram\<sample>）" -Tag Io -ForEach @(
    # 前の名前（RECT・PLAC）の表は、表なしの決まりを変える前に作ったもの。照合は読まず、その区画の文書を頭から全部読む
    @{ sample = "v2-record-table"; recordTag = "RECT"; placeTag = "PLAC"; read = $false }
    # 今の名前（REC2・PLA2）の表。照合は候補の行だけを途中から読む
    @{ sample = "v2-record-table2"; recordTag = "REC2"; placeTag = "PLA2"; read = $true }
) {
    It "PowerShell は文書までの部分を読んで絞れ、記録の表と場所の表はこの形で戻せる（この見本は変えない・消さない。形を変えるなら新しい見本を足す）" {
        $dir = "${testDataDir}\compat\gram\$sample"
        $toc = readGramToc $dir
        $toc.Segments.Count | Should -Be 1
        $path = "$dir\$($toc.Segments[0].Name)"
        $segment = openGramSegment $path $toc.Segments[0].Length
        $segment | Should -Not -BeNullOrEmpty
        try {
            $segment.Header.Granularity | Should -BeExactly "record"
            $candidates = getGramCandidates $segment (getSearchGramValues "モニター")
            (@($candidates | ForEach-Object { $segment.Names[$_] }) -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv"
            ($segment.Names -join ";") | Should -Be "営業\a\content_index.xlsx.001.tsv;営業\b\content_index.docx.001.tsv"
            # 行まで引け、表の場所を返すのは今の名前の表だけ（前の名前の表は読まない）
            $layout = getGramRecordQueryLayout $segment.Header
            $layout | Should -Not -BeNullOrEmpty
            ($layout.RecordTablePos -ge 0) | Should -Be $read
            ($layout.PlaceTablePos -ge 0) | Should -Be $read
        } finally {
            closeGramSegments @($segment)
        }
        $file = readSegmentFile $path
        @($file.Header.Parts.Keys | Sort-Object) -join "," | Should -Be ((@("DICT", "DOCL", "DOCS", $placeTag, "RECL", $recordTag) | Sort-Object) -join ",")
        # 文書 0（営業\a）: 記録 82 個で点 2 つ（記録 0 と 64）。記録 64 は「品目 61」の行（版・ファイル名・種類・シートの 4 行の後ろが品目 1）
        $table = readRecordTable $file $recordTag
        $table.Interval | Should -Be 64
        $table.Points[0].Count | Should -Be 2
        $table.Points[0][0] | Should -Be 0
        $text = "$([char]0x1E) 版=2`n$([char]0x1E) ファイル名=見積.xlsx`n$([char]0x1E) 種類=Excel`n$([char]0x1E) シート=一覧`n" + ((@(1..60 | ForEach-Object { "品目 $_`tモニター" }) -join "`n") + "`n")
        $table.Points[0][1] | Should -Be $text.Length
        # 文書 1（営業\b）: BOM が無いので表なし（点も場所も 0）
        $table.Points[1].Count | Should -Be 0
        $places = readPlaceTable $file $placeTag
        $places[1].Count | Should -Be 0
        # 場所は開いた順に 3 つ。開いてよい名前でない .hta の場所も載る。文字は %XX のまま・書かれた順
        @($places[0] | ForEach-Object { "$($_.Start)-$($_.End)" }) -join "," | Should -Be "4-74,76-77,80-82"
        $places[0][0].Text | Should -BeExactly "ファイル名=見積.xlsx`nシート=一覧"
        $places[0][1].Text | Should -BeExactly "ファイル名=x.hta`nシート=隠し"
        $places[0][2].Text | Should -BeExactly "ファイル名=説明.pptx`nスライド=1`n非表示=はい"
    }
}
