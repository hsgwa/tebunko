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
