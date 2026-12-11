# 試験ブックの期待の表（tests\testdata\xlsx_answers\manifest.tsv）を読む。ブックの数・理由・印をテストに書き写さず、ここから取る。
# 列（タブ区切り。値の無い欄は -。並びは , 区切り）: book（xlsx_answers からの相対パス）・expect（read か reroute: <理由>。理由の末尾の * は前方一致）・
#   flags（読み手の印: foreign・volatile・cf-numfmt・objects。pclocale は PC の地域の設定で結果が変わるブック）・answers（ある答え: save・local・display）・
#   except（字が違ってよいセル <シート>!<セル>）・findmiss（local の字で Range.Find が当たらないセル <シート>!<セル>。* は確かめない）・
#   maker（作り方）・spec（仕様の印）・dims（確かめる軸の値の ID）・note（説明）
#   readXlsxManifest <xlsx_answers のフォルダ>
#     … 行ごとに @{ Book（xlsx_answers からの相対パス）; Name（拡張子を除いたファイル名。答えのフォルダの名前）; Expect（read か reroute）;
#       Reason（reroute のときの理由。末尾の * は前方一致）; Flags; Answers; Except; FindMiss（どれも並び）; Maker; Dims; Note }。
#       同じ book の行が 2 つある・expect が read でも reroute: <理由> でもないときは、行の番号と値を添えて例外にする
#   testXlsxReason <理由> <期待の理由> … 期待の理由（末尾が * なら前方一致）に合うか
#   hideXlsxExceptCells <シート名 → 読んだ字> <シート名 → 答え> <except の並び>
#     … except のセルを、両方で同じ印に置き換える。@{ Texts; Answers（置き換えた写し）; Same（答えと同じだった except のセル。表が古くならないように数える） }。
#       セルの分け方は製品の splitTsvCells（scripts\shared\core\text.ps1。呼ぶ側が読み込んでおく）
#   getXlsxFirstDifference <答え> <読んだ字> … 行で比べ、最初に違う行を「<行>行目: 答え「…」／C#「…」」で返す。同じなら空文字

function readXlsxManifest {
    param ([string]$answersDir)
    $path = Join-Path $answersDir "manifest.tsv"
    $lines = [System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8)
    $head = $lines[0] -split "`t"
    $split = { param ([string]$value) if ($value -eq "-" -or $value -eq "") { , @() } else { , @($value -split ",") } }
    $seen = @{}
    $rows = for ($n = 1; $n -lt $lines.Count; $n++) {
        $line = $lines[$n]
        if ($line -eq "") { continue }
        $fields = $line -split "`t"
        $row = @{}
        for ($i = 0; $i -lt $head.Count; $i++) { $row[$head[$i]] = $(if ($i -lt $fields.Count) { $fields[$i] } else { "" }) }
        # 行の番号は 1 行目（列の名前）から数える
        if ($seen.ContainsKey($row.book)) { throw "manifest.tsv の $($n + 1) 行目: book「$($row.book)」は $($seen[$row.book]) 行目と同じです" }
        $seen[$row.book] = $n + 1
        $reason = ""
        if ($row.expect -clike "reroute: ?*") { $reason = $row.expect.Substring("reroute: ".Length) }
        elseif ($row.expect -cne "read") { throw "manifest.tsv の $($n + 1) 行目: expect「$($row.expect)」は read でも reroute: <理由> でもありません" }
        @{
            Book = $row.book
            Name = [System.IO.Path]::GetFileNameWithoutExtension($row.book)
            Expect = $(if ($reason) { "reroute" } else { $row.expect })
            Reason = $reason
            Flags = (& $split $row.flags)
            Answers = (& $split $row.answers)
            Except = (& $split $row.except)
            FindMiss = (& $split $row.findmiss)
            Maker = $row.maker
            Dims = (& $split $row.dims)
            Note = $row.note
        }
    }
    return , @($rows)
}

function testXlsxReason {
    param ([string]$actual, [string]$expected)
    if ($expected.EndsWith("*")) { return $actual.StartsWith($expected.Substring(0, $expected.Length - 1), [System.StringComparison]::Ordinal) }
    return $actual -ceq $expected
}

function hideXlsxExceptCells {
    param ([hashtable]$texts, [hashtable]$answers, [string[]]$except)
    $texts = $texts.Clone()
    $answers = $answers.Clone()
    $same = New-Object System.Collections.Generic.List[string]
    foreach ($cell in $except) {
        $at = $cell.LastIndexOf("!")
        $sheetName = $cell.Substring(0, $at)
        if ($cell.Substring($at + 1) -notmatch '^([A-Z]+)(\d+)$') { throw "except のセルの位置が読めない: $cell" }
        $col = 0
        foreach ($ch in $Matches[1].ToCharArray()) { $col = $col * 26 + ([int]$ch - 64) }
        $row = [int]$Matches[2]
        $pair = @(foreach ($text in @($answers[$sheetName], $texts[$sheetName])) {
                $lines = @(([string]$text) -split "`r`n")
                while ($lines.Count -lt $row) { $lines += "" }
                # splitTsvCells は配列を 1 つの値で返すので、@() で包まずに受け取る
                $cells = New-Object System.Collections.Generic.List[string] (, [string[]](splitTsvCells $lines[$row - 1]))
                while ($cells.Count -lt $col) { $cells.Add("") }
                , @($lines, $cells)
            })
        if ($pair[0][1][$col - 1] -ceq $pair[1][1][$col - 1]) { $same.Add($cell) }
        foreach ($side in $pair) {
            $side[1][$col - 1] = "（例外）"
            $side[0][$row - 1] = $side[1] -join "`t"
        }
        $answers[$sheetName] = $pair[0][0] -join "`r`n"
        $texts[$sheetName] = $pair[1][0] -join "`r`n"
    }
    return @{ Answers = $answers; Texts = $texts; Same = $same.ToArray() }
}

function getXlsxFirstDifference {
    param ([string]$expected, [string]$actual)
    if ($expected -ceq $actual) { return "" }
    $e = $expected -split "`r`n"
    $a = $actual -split "`r`n"
    for ($i = 0; $i -lt [math]::Max($e.Count, $a.Count); $i++) {
        if ($e[$i] -cne $a[$i]) { return "$($i + 1) 行目: 答え「$($e[$i])」／C#「$($a[$i])」" }
    }
    return "行の区切りが違う"
}
