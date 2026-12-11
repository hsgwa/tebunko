# 試験ブックの期待の表（tests\testdata\xlsx_answers\manifest.tsv）を読む。ブックの数・理由・印をテストに書き写さず、ここから取る。
# 列（タブ区切り。値の無い欄は -。並びは , 区切り）: book（xlsx_answers からの相対パス）・expect（read か reroute: <理由>。理由の末尾の * は前方一致）・
#   flags（読み手の印: foreign・volatile・cf-numfmt・objects。pclocale は PC の地域の設定で結果が変わるブック）・answers（ある答え: save・local・display）・
#   except（字が違ってよいセル <シート>!<セル>）・findmiss（local の字で Range.Find が当たらないセル <シート>!<セル>。* は確かめない）・
#   maker（作り方）・spec（仕様の印）・dims（確かめる軸の値の ID）・note（説明）
#   readXlsxManifest <xlsx_answers のフォルダ>
#     … 行ごとに @{ Book（xlsx_answers からの相対パス）; Name（拡張子を除いたファイル名。答えのフォルダの名前）; Expect（read か reroute）;
#       Reason（reroute のときの理由。末尾の * は前方一致）; Flags; Answers; Except; FindMiss（どれも並び）; Maker; Dims; Note }
#   testXlsxReason <理由> <期待の理由> … 期待の理由（末尾が * なら前方一致）に合うか

function readXlsxManifest {
    param ([string]$answersDir)
    $path = Join-Path $answersDir "manifest.tsv"
    $lines = [System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8)
    $head = $lines[0] -split "`t"
    $split = { param ([string]$value) if ($value -eq "-" -or $value -eq "") { , @() } else { , @($value -split ",") } }
    $rows = foreach ($line in @($lines | Select-Object -Skip 1)) {
        if ($line -eq "") { continue }
        $fields = $line -split "`t"
        $row = @{}
        for ($i = 0; $i -lt $head.Count; $i++) { $row[$head[$i]] = $(if ($i -lt $fields.Count) { $fields[$i] } else { "" }) }
        $reason = ""
        if ($row.expect -like "reroute: *") { $reason = $row.expect.Substring("reroute: ".Length) }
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
