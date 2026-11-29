# gram 索引の位置の並び・組の表（tebunko\index\gram_position_store.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function script:newKey {
        param ([uint32]$gram, [int]$position)
        return ([uint64]$gram -shl 32) -bor [uint64]$position
    }

    function script:sortedKeys {
        # (組, 位置) の一覧から、昇順の uint64 のキーを作る
        param ($pairs)
        $keys = New-Object 'uint64[]' @($pairs).Count
        for ($i = 0; $i -lt $keys.Length; $i++) {
            $keys[$i] = newKey $pairs[$i].Gram $pairs[$i].Pos
        }
        [Array]::Sort($keys)
        return , $keys
    }

    function script:newBigPairs {
        # 100 個の組 × 120 個の偶数位置（12,000 件 = 3 ブロック）と、U+8000 以上の文字が後ろに来る組
        $pairs = New-Object System.Collections.Generic.List[object]
        for ($g = 0; $g -lt 100; $g++) {
            for ($p = 0; $p -lt 120; $p++) {
                $pairs.Add(@{ Gram = [uint32](0x1000 + $g); Pos = 2 * $p + 2 * $g })
            }
        }
        return , $pairs.ToArray()
    }

    function script:writeSegmentFile {
        # 先頭に 16 バイトの余白を置き、writer（stream を受けとる）で続きを書いたファイルを作って、共有モードで開いて返す
        param ([string]$name, [scriptblock]$writer)
        $path = "$TestDrive\$name.seg"
        $out = [System.IO.File]::Create($path)
        try {
            $out.Write((New-Object 'byte[]' 16), 0, 16)
            & $writer $out
        } finally {
            $out.Dispose()
        }
        return (openGramShared $path)
    }
}

Describe "gram 索引の位置の並び（塊）" -Tag Io {
    It "位置を持たない塊（件数 -1）は読むと `$null になる" {
        $blob = newGramPositionBlobNone
        $blob.Length | Should -Be 8
        $stream = writeSegmentFile "none" { param ($s) $s.Write($blob, 0, $blob.Length) }
        try {
            readGramPositionFile $stream 16 | Should -BeNullOrEmpty
        } finally {
            $stream.Dispose()
        }
    }

    It "偶数位置・U+8000 以上の後の文字の組は uint64 の昇順で並び、二分探索で引ける" {
        # 2-gram の値は 前の文字 | (後の文字 << 16)。後の文字が U+8000 以上だと値は 2^31 以上になる
        $hi = [uint32](0x41 + (0x8000 * 65536L))
        $top = [uint32](0x42 + (0xFFFF * 65536L))
        $mid = [uint32](0x43 + (0x0041 * 65536L))
        $pairs = @(
            @{ Gram = $top; Pos = 8 }, @{ Gram = $hi; Pos = 4 }, @{ Gram = $hi; Pos = 0 }, @{ Gram = $mid; Pos = 2 },
            @{ Gram = $top; Pos = 10 }, @{ Gram = $hi; Pos = 30 }, @{ Gram = $mid; Pos = 100000 }
        )
        $keys = sortedKeys $pairs
        $stream = writeSegmentFile "hi" { param ($s) $b = newGramPositionBlob $keys; $s.Write($b, 0, $b.Length) }
        try {
            $file = readGramPositionFile $stream 16
            $file.Entries | Should -Be 7
            $file.First.Length | Should -Be 1
            $file.First[0] | Should -Be $keys[0]
            ($file.First[0] -is [uint64]) | Should -BeTrue
            (getGramPositionList $stream $file $hi) -join "," | Should -Be "0,4,30"
            (getGramPositionList $stream $file $mid) -join "," | Should -Be "2,100000"
            (getGramPositionList $stream $file $top) -join "," | Should -Be "8,10"
            $none = getGramPositionList $stream $file ([uint32]2576980377)
            $none.Count | Should -Be 0
            $none = getGramPositionList $stream $file ([uint32]1)
            $none.Count | Should -Be 0
        } finally {
            $stream.Dispose()
        }
    }

    It "3 ブロック以上の並びで、先頭・境目・末尾の組を引いても展開するブロックは 2 個以下" {
        $pairs = newBigPairs
        $keys = sortedKeys $pairs
        $per = ${gramPositionBlockEntries}
        $stream = writeSegmentFile "big" { param ($s) $b = newGramPositionBlob $keys; $s.Write($b, 0, $b.Length) }
        try {
            $probe = readGramPositionFile $stream 16
            $probe.Entries | Should -Be 12000
            $probe.First.Length | Should -BeGreaterThan 2
            $probe.First.Length | Should -Be 3
            $targets = @(
                [uint32]($keys[0] -shr 32), [uint32]($keys[$per - 1] -shr 32), [uint32]($keys[$per] -shr 32),
                [uint32]($keys[2 * $per] -shr 32), [uint32]($keys[$keys.Length - 1] -shr 32)
            )
            foreach ($gram in $targets) {
                $file = readGramPositionFile $stream 16
                $expected = @($pairs | Where-Object { $_.Gram -eq $gram } | ForEach-Object { $_.Pos } | Sort-Object)
                $actual = getGramPositionList $stream $file $gram
                $actual -join "," | Should -Be ($expected -join ",")
                $file.Expanded | Should -BeLessOrEqual 2
                $file.Expanded | Should -BeGreaterThan 0
            }
            # 範囲外の組は 1 ブロックだけ展開して空
            $file = readGramPositionFile $stream 16
            $none = getGramPositionList $stream $file ([uint32]0x5000)
            $none.Count | Should -Be 0
            $file.Expanded | Should -BeLessOrEqual 1
        } finally {
            $stream.Dispose()
        }
    }

    It "中止の合図が立っていれば、展開せずにそこまでで返す" {
        $keys = sortedKeys (newBigPairs)
        $stream = writeSegmentFile "stop" { param ($s) $b = newGramPositionBlob $keys; $s.Write($b, 0, $b.Length) }
        try {
            $file = readGramPositionFile $stream 16
            $gram = [uint32]($keys[0] -shr 32)
            $stopped = getGramPositionList $stream $file $gram @{ Stop = $true }
            $stopped.Count | Should -Be 0
            $file.Expanded | Should -Be 0
            $running = getGramPositionList $stream $file $gram @{ Stop = $false }
            $running.Count | Should -BeGreaterThan 0
        } finally {
            $stream.Dispose()
        }
    }

    It "testGramPositionKey は有無を答え、同じブロックを cache で繰り返し展開しない" {
        $pairs = newBigPairs
        $keys = sortedKeys $pairs
        $stream = writeSegmentFile "test" { param ($s) $b = newGramPositionBlob $keys; $s.Write($b, 0, $b.Length) }
        try {
            $file = readGramPositionFile $stream 16
            $cache = @{}
            $first = $pairs[0]
            testGramPositionKey $stream $file $first.Gram $first.Pos $cache | Should -BeTrue
            testGramPositionKey $stream $file $first.Gram ($first.Pos + 1) $cache | Should -BeFalse
            testGramPositionKey $stream $file $first.Gram ($first.Pos + 2) $cache | Should -BeTrue
            testGramPositionKey $stream $file ([uint32]0x10) 0 $cache | Should -BeFalse
            $last = $pairs[$pairs.Length - 1]
            testGramPositionKey $stream $file $last.Gram $last.Pos $cache | Should -BeTrue
            testGramPositionKey $stream $file ([uint32]4294967295) 0 $cache | Should -BeFalse
            $before = $file.Expanded
            $before | Should -BeLessOrEqual 3
            testGramPositionKey $stream $file $first.Gram $first.Pos $cache | Should -BeTrue
            testGramPositionKey $stream $file $last.Gram $last.Pos $cache | Should -BeTrue
            $file.Expanded | Should -Be $before
            # cache が無くても動く
            testGramPositionKey $stream $file $first.Gram $first.Pos | Should -BeTrue
        } finally {
            $stream.Dispose()
        }
    }

    It "壊れた塊（途中で切れている・順序が崩れている・件数とブロック数が合わない）は `$null になる" {
        $keys = sortedKeys (newBigPairs)
        $blob = newGramPositionBlob $keys
        $cases = @{}
        $cases["cut"] = $blob[0..($blob.Length - 5000)]
        $cases["head"] = $blob[0..6]
        $bad = [byte[]]$blob.Clone()
        [System.Buffer]::BlockCopy([System.BitConverter]::GetBytes([int]5), 0, $bad, 4, 4)
        $cases["blocks"] = $bad
        $bad2 = [byte[]]$blob.Clone()
        $offsetsPos = 8 + 8 * 3
        [System.Buffer]::BlockCopy([System.BitConverter]::GetBytes([int]7), 0, $bad2, $offsetsPos, 4)
        $cases["offset0"] = $bad2
        foreach ($name in $cases.Keys) {
            $bytes = [byte[]]$cases[$name]
            $stream = writeSegmentFile "bad_$name" { param ($s) $s.Write($bytes, 0, $bytes.Length) }
            try {
                readGramPositionFile $stream 16 | Should -BeNullOrEmpty
            } finally {
                $stream.Dispose()
            }
        }
    }
}

Describe "gram 索引の節 6（ファイルごとの塊の表）" -Tag Io {
    It "書いて読み戻せる（位置を持たない塊・0 件の塊・位置のある塊）" {
        $keys = sortedKeys (newBigPairs)
        $blobs = @((newGramPositionBlobNone), (newGramPositionBlob $keys), (newGramPositionBlob (New-Object 'uint64[]' 0)))
        $script:sectionLength = 0
        $stream = writeSegmentFile "dir" {
            param ($s)
            $state = beginGramPositionsSection $s 3
            foreach ($b in $blobs) { addGramPositionBlob $state $b }
            $script:sectionLength = endGramPositionsSection $state
            $s.Position | Should -Be (16 + $script:sectionLength)
        }
        try {
            $section = @{ Pos = 16; Length = $script:sectionLength }
            $layout = getGramPositionsSectionLayout 16 3
            $dir = readGramPositionDir $stream $section 3
            $dir.Length | Should -Be 4
            $dir[0] | Should -Be $layout.DataPos
            $dir[1] | Should -Be ($layout.DataPos + $blobs[0].Length)
            $dir[2] | Should -Be ($layout.DataPos + $blobs[0].Length + $blobs[1].Length)
            $dir[3] | Should -Be (16 + $script:sectionLength)
            readGramPositionFile $stream $dir[0] | Should -BeNullOrEmpty
            $file = readGramPositionFile $stream $dir[1]
            $file.Entries | Should -Be 12000
            $gram = [uint32]($keys[5000] -shr 32)
            $list = getGramPositionList $stream $file $gram
            $list.Count | Should -Be 120
            (readGramPositionFile $stream $dir[2]).Entries | Should -Be 0
        } finally {
            $stream.Dispose()
        }
    }

    It "ファイル数が合わない・長さが足りない節は `$null" {
        $script:sectionLength = 0
        $stream = writeSegmentFile "dirbad" {
            param ($s)
            $state = beginGramPositionsSection $s 2
            addGramPositionBlob $state (newGramPositionBlobNone)
            addGramPositionBlob $state (newGramPositionBlobNone)
            $script:sectionLength = endGramPositionsSection $state
        }
        try {
            readGramPositionDir $stream @{ Pos = 16; Length = $script:sectionLength } 2 | Should -Not -BeNullOrEmpty
            readGramPositionDir $stream @{ Pos = 16; Length = $script:sectionLength } 3 | Should -BeNullOrEmpty
            readGramPositionDir $stream @{ Pos = 16; Length = 10 } 2 | Should -BeNullOrEmpty
            readGramPositionDir $stream @{ Pos = 16; Length = $script:sectionLength - 4 } 2 | Should -BeNullOrEmpty
        } finally {
            $stream.Dispose()
        }
    }

    It "塊の数がファイル数と合わないまま閉じる・多く渡すと例外になる" {
        $stream = [System.IO.MemoryStream]::new()
        $state = beginGramPositionsSection $stream 1
        { endGramPositionsSection $state } | Should -Throw
        addGramPositionBlob $state (newGramPositionBlobNone)
        { addGramPositionBlob $state (newGramPositionBlobNone) } | Should -Throw
        $stream.Dispose()
    }
}

Describe "gram 索引の節 5（組の表）" -Tag Io {
    It "書いた組を二分探索で引ける（U+8000 以上の後の文字の組・無い組・位置を持つか）" {
        $grams = [uint32[]]@(5, 100, 70000, ([uint32](0x41 + (0x8000 * 65536L))), ([uint32]4294967294))
        $counts = [int[]]@(10, 20, 30, 40, 50)
        $flags = [byte[]]@(1, 0, 1, 1, 0)
        $script:tableLength = 0
        $stream = writeSegmentFile "table" {
            param ($s)
            writeGramTableSection $s $grams $counts $flags
            $script:tableLength = $s.Position - 16
        }
        try {
            $layout = getGramTableSectionLayout 16 5
            $script:tableLength | Should -Be $layout.Length
            $section = @{ Pos = 16; Length = $script:tableLength }
            for ($i = 0; $i -lt 5; $i++) {
                $entry = findGramTableEntry $stream $section $grams[$i]
                $entry.Count | Should -Be $counts[$i]
                $entry.HasPos | Should -Be ($flags[$i] -eq 1)
            }
            findGramTableEntry $stream $section ([uint32]6) | Should -BeNullOrEmpty
            findGramTableEntry $stream $section ([uint32]0) | Should -BeNullOrEmpty
            findGramTableEntry $stream $section ([uint32]4294967295) | Should -BeNullOrEmpty
            # 長さが足りない節は $null
            findGramTableEntry $stream @{ Pos = 16; Length = $script:tableLength - 1 } $grams[0] | Should -BeNullOrEmpty
        } finally {
            $stream.Dispose()
        }
    }

    It "組が 0 個の表は、何を引いても `$null" {
        $script:tableLength = 0
        $stream = writeSegmentFile "tableempty" {
            param ($s)
            writeGramTableSection $s (New-Object 'uint32[]' 0) (New-Object 'int[]' 0) (New-Object 'byte[]' 0)
            $script:tableLength = $s.Position - 16
        }
        try {
            $script:tableLength | Should -Be 8
            findGramTableEntry $stream @{ Pos = 16; Length = 8 } ([uint32]1) | Should -BeNullOrEmpty
        } finally {
            $stream.Dispose()
        }
    }
}
