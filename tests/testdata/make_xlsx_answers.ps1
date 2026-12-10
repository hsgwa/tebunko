# .xlsx の試験ブックと、Excel が出した答え（tests\testdata\xlsx_answers\）を作り直す。Excel（COM）の入った PC で動かす。
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests\testdata\make_xlsx_answers.ps1
#   -AnswersOnly … 試験ブックは作り直さず、今あるブックから答えだけを作り直す
#   -ZipBooksOnly … ZIP を直に書くブック（books\ の objects.xlsx のほかと reroute\）だけを作り直す。Excel を使わず、答えは作らない
#
# 作るもの（詳しくは tests\testdata\README.md の「Excel の答え」）:
#   books\   … 試験ブック。objects.xlsx（図形など）だけ Excel で作り（作成者名・保存先のパス・プリンターの設定は scrub_personal.ps1 が取り除く）、ほかは Excel を使わずに ZIP を直に書く（書式・値・シートの形を思いどおりに置くため）
#   reroute\ … Excel なしの読み手（scripts\native\XlsxReader.cs）が読まずに Excel に回すブック。回す理由ごとに 1 冊（ZIP を直に書く。答えは作らない）
#   save\    … 今の製品の経路の字。Excel のテキスト保存（SaveAs の 42 = xlUnicodeText）を formatTsv で整えたもの（ブックごとのフォルダに <シート名>.tsv）
#   local\   … 画面の表示に切り替えた後の字（索引の正）。テキスト保存に Local:=True を付けたもの（地域の設定の規則で書かれる）を formatTsv で整えたもの
#   display\ … 画面の表示の字（local\ と差が出たときに理由を確かめる資料）。Range.Text（列は表示してから自動調整）を、テキスト保存と同じ囲みの規則で TSV にし、formatTsv で整えたもの
# 答えのファイルは、製品が書く TSV と同じ形（BOM 付き UTF-8、行末 CRLF）。空のシート・表示していないシートは書かない。
# Excel はこのスクリプトが起動したものだけを使い、終わりにその Process を止める（名前では止めない）。
param (
    [string]$OutDir = "$PSScriptRoot\xlsx_answers",
    [switch]$AnswersOnly,
    [switch]$ZipBooksOnly
)

$ErrorActionPreference = "Stop"
Set-StrictMode -Version 2
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$repo = (Resolve-Path "$PSScriptRoot\..\..").Path
. "$repo\scripts\shared\core\text.ps1"
. "$repo\tests\helpers\process.ps1"
# Excel で作る間だけ Office のユーザー名を test にする（office_user.ps1）。Application.UserName に代入するとレジストリに残り、
# この PC の Office のユーザー名が test のままになるため。元の値は控えのファイルに書き、Excel を閉じたら戻す。
# 強制終了して戻らなかったときは、次の実行の始めに控えから戻す
. "$PSScriptRoot\office_user.ps1"
$officeUserKey = "HKCU:\Software\Microsoft\Office\Common\UserInfo"
$officeUserBackup = Join-Path ([System.IO.Path]::GetTempPath()) "tebunko_xlsx_answers_office_user.json"
if (-not ("TebunkoXlsxAnswersNative" -as [type])) {
    Add-Type -Namespace "" -Name TebunkoXlsxAnswersNative -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}

$booksDir = Join-Path $OutDir "books"
$rerouteDir = Join-Path $OutDir "reroute"
$mainNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$worksheetType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
$utf8 = New-Object System.Text.UTF8Encoding($false)
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$fixedTime = [DateTimeOffset]::new(2026, 1, 1, 0, 0, 0, [TimeSpan]::Zero)

# ---------------------------------------------------------------- 試験ブック（ZIP を直に書く）

function escapeXml([string]$text) { return [System.Security.SecurityElement]::Escape($text) }

function writeBook {
    # $sheets: @{ Name; Xml（worksheet の中身）; Hidden; Type（リレーションシップの種類。無ければワークシート） }。$customFormats は 164 番から順に numFmt にする。
    # $xfNumFmtIds は cellXfs の 1 番目からの numFmtId（0 番目は標準）。$namespace はブックとシートの名前空間（Strict OOXML の試験ブックだけ変える）。
    # ZIP の時刻は固定し、同じ引数なら同じバイト列にする
    # $firstFormatId は $customFormats の最初の numFmtId（既定は 164。組み込みの番号に formatCode を書いたブックを作るときだけ変える）
    # $bookViews は workbook.xml の bookViews（作業中のシート activeTab を決めるときだけ書く）。$formatCode16 は $customFormats の添字 → Excel 2016 以降の
    # 書式コード（numFmt の x16r2:formatCode16）
    param ([string]$path, $sheets, [string[]]$customFormats, [int[]]$xfNumFmtIds, [bool]$date1904 = $false, [string]$dxfXml = "", [string]$calcPr = "", [string]$namespace = $mainNamespace, [int]$firstFormatId = 164,
        [string]$bookViews = "", [hashtable]$formatCode16 = @{})

    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    $stream = [System.IO.File]::Open($path, "CreateNew")
    $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        $add = {
            param ([string]$name, [string]$text)
            $entry = $zip.CreateEntry($name)
            $entry.LastWriteTime = $fixedTime
            $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
            try { $writer.Write($text) } finally { $writer.Dispose() }
        }
        $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"
        $main = "xmlns=""$namespace"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"""
        $types = $head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        for ($i = 1; $i -le $sheets.Count; $i++) {
            $types += "<Override PartName=""/xl/worksheets/sheet$i.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
        }
        & $add "[Content_Types].xml" ($types + '</Types>')
        & $add "_rels/.rels" ($head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        $book = $head + "<workbook $main>"
        if ($date1904) { $book += '<workbookPr date1904="1"/>' }
        $book += $bookViews + '<sheets>'
        $rels = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        for ($i = 1; $i -le $sheets.Count; $i++) {
            $sheet = $sheets[$i - 1]
            $state = if ($sheet.ContainsKey("Hidden") -and $sheet.Hidden) { ' state="hidden"' } else { "" }
            $book += "<sheet name=""$(escapeXml $sheet.Name)"" sheetId=""$i""$state r:id=""rId$i""/>"
            $type = if ($sheet.ContainsKey("Type")) { $sheet.Type } else { $worksheetType }
            $rels += "<Relationship Id=""rId$i"" Type=""$type"" Target=""worksheets/sheet$i.xml""/>"
            & $add "xl/worksheets/sheet$i.xml" ($head + "<worksheet $main>" + $sheet.Xml + '</worksheet>')
        }
        & $add "xl/workbook.xml" ($book + '</sheets>' + $calcPr + '</workbook>')
        & $add "xl/_rels/workbook.xml.rels" ($rels + '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        $styles = $head + "<styleSheet xmlns=""$namespace"">"
        if ($formatCode16.Count -gt 0) {
            $styles = $head + "<styleSheet xmlns=""$namespace"" xmlns:mc=""http://schemas.openxmlformats.org/markup-compatibility/2006"" mc:Ignorable=""x16r2"" xmlns:x16r2=""http://schemas.microsoft.com/office/spreadsheetml/2015/02/main"">"
        }
        if ($customFormats.Count -gt 0) {
            $styles += "<numFmts count=""$($customFormats.Count)"">"
            for ($i = 0; $i -lt $customFormats.Count; $i++) {
                $code16 = if ($formatCode16.ContainsKey($i)) { " x16r2:formatCode16=""$(escapeXml $formatCode16[$i])""" } else { "" }
                $styles += "<numFmt numFmtId=""$($firstFormatId + $i)"" formatCode=""$(escapeXml $customFormats[$i])""$code16/>"
            }
            $styles += '</numFmts>'
        }
        $styles += '<fonts count="1"><font><sz val="11"/><name val="游ゴシック"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        $styles += "<cellXfs count=""$($xfNumFmtIds.Count + 1)""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>"
        foreach ($id in $xfNumFmtIds) {
            $styles += "<xf numFmtId=""$id"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>"
        }
        $styles += '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' + $dxfXml + '</styleSheet>'
        & $add "xl/styles.xml" $styles
    } finally {
        $zip.Dispose()
        $stream.Dispose()
    }
}

function textCell([string]$ref, [string]$text) {
    return "<c r=""$ref"" t=""inlineStr""><is><t xml:space=""preserve"">$(escapeXml $text)</t></is></c>"
}

function newMatrixSheetXml {
    # 行 = 書式（A 列に書式の名前）、列 = 値（1 行目に値の生の文字）。列は広くする
    param ([string[]]$values, [string[]]$labels, [bool]$isText)

    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append('<cols><col min="1" max="1" width="40" customWidth="1"/><col min="2" max="60" width="60" customWidth="1"/></cols><sheetData>')
    [void]$xml.Append('<row r="1">' + (textCell "A1" "format"))
    for ($j = 0; $j -lt $values.Count; $j++) { [void]$xml.Append((textCell "$(toColumnName ($j + 2))1" $values[$j])) }
    [void]$xml.Append('</row>')
    for ($i = 0; $i -lt $labels.Count; $i++) {
        $row = $i + 2
        [void]$xml.Append("<row r=""$row"">" + (textCell "A$row" $labels[$i]))
        for ($j = 0; $j -lt $values.Count; $j++) {
            $ref = "$(toColumnName ($j + 2))$row"
            if ($isText) {
                [void]$xml.Append("<c r=""$ref"" s=""$($i + 1)"" t=""inlineStr""><is><t xml:space=""preserve"">$(escapeXml $values[$j])</t></is></c>")
            } else {
                [void]$xml.Append("<c r=""$ref"" s=""$($i + 1)""><v>$($values[$j])</v></c>")
            }
        }
        [void]$xml.Append('</row>')
    }
    return $xml.Append('</sheetData>').ToString()
}

function newZipBooks {
    # 書式の総当たり・テキスト保存の規則・再計算・条件付き書式・丸めの境目の試験ブック。
    # 開くたびに値が変わる揮発性の関数（TODAY・RAND など）は、答えが変わってしまうため入れない
    $builtinIds = @(0..22) + @(27..58)
    $custom = @(
        '0', '0.0', '#,##0.000', '0.00%', '0%', '#,##0,', '#,##0,,', '0.0,"千"', '000-0000', '00000',
        '#,##0;[Red]-#,##0', '#,##0;"▲"#,##0', '#,##0;"△"#,##0;"-"', '0;-0;;@', ';;;', '0;0', '0;(0)', '0.00;-0.00;0.00;"文字:"@',
        '0_);(0)', '#,##0_ ', '#,##0 ', '* #,##0', '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-', '#,##0"円"', '"¥"#,##0', '[$¥-411]#,##0', '[$$-409]#,##0.00', '\$#,##0',
        '0.00E+00', '##0.0E+0', '0.0E-0', '# ?/?', '# ??/??', '?/4', '# ?/8', '0 ?/?',
        'General"個"', '"約"General', 'General;-General', '[Red]General', '0.##', '#.##', '#', '?.??', '0.0?', '#,###', '#,##0.00;;',
        '[>=100]"多";[<0]"負";"少"', '[<1]0.00;0', '[DBNum1]General', '[DBNum1][$-411]General', '[DBNum2]0', '[DBNum3]0',
        'yyyy/mm/dd', 'yy/m/d', 'm/d', 'mm/dd(aaa)', 'yyyy"年"m"月"d"日"(aaaa)', 'ggge"年"m"月"d"日"', '[$-411]ggge"年"m"月"d"日"', 'gge"年"', 'ge.m.d', 'ee"年"',
        'ddd', 'dddd', 'mmm', 'mmmm', 'mmmmm', 'mmm d, yyyy', 'd-mmm-yy', 'yyyy-mm-dd hh:mm:ss', 'yyyy/m/d h:mm:ss AM/PM',
        'h:mm', 'hh:mm:ss', 'h:mm AM/PM', 'h:mm:ss A/P', 'am/pm h:mm', '[h]:mm', '[hh]:mm:ss', '[mm]:ss', '[s]', 'mm:ss.0', 'h:mm:ss.000', 'h"時"mm"分"ss"秒"', 'm"分"', 'h:m',
        '[$-409]mmm-yy', '[$-409]dddd', '[$-F800]dddd, mmmm dd, yyyy', '[$-F400]h:mm:ss AM/PM', 'yyyy', 'e', 'aaa', 'aaaa',
        '@', '@"様"', '"注: "@', '@_ ', '* @', '"["@"]"',
        '\¥#,##0', '¥#,##0', '"¥"0', '"円"0', '"$"0', '"€"0', '"￥"0', '[$￥-411]0', '[$€-407]0', '"¥"#,##0;"¥"\-#,##0', '¥#,##0;¥\-#,##0', '"¥"#,##0;[Red]"¥"\-#,##0',
        '[>0]"正";[<0]0;"零"', '[<0]0;0', '[<=-1]"小";[>=1]"大";0.0', '[=1]"一";0', '#,##0;-#,##0', '#,##0;\-#,##0', '_ * #,##0_ ;_ * \-#,##0_ ;_ * "-"_ ;_ @_ ',
        '[DBNum1]0', '[DBNum1]#,##0', '[DBNum1]0.00', '[DBNum2]General', '[DBNum3]General', '[DBNum3]0.00', '[DBNum3]#,##0', '[DBNum2]0.0',
        '[DBNum1]ggge"年"m"月"d"日"', '[DBNum3]ggge"年"m"月"d"日"', '[DBNum1][$-411]ggge"年"m"月"d"日"', '[DBNum3]yyyy/m/d', '[DBNum1]h:mm', '[DBNum2]yyyy"年"m"月"d"日"', '[DBNum3][$-411]ge.m.d',
        'yyyy/m/d', 'yyyy/m/d h:mm', 'yyyy"年"m"月"d"日"', 'yyyy"年"m"月"', 'm"月"d"日"', 'h"時"mm"分"', 'm/d/yyyy', 'm/d', 'mm/dd/yyyy', 'd/m/yyyy', 'yyyy.m.d', 'yyyy-m-d', 'dd-mm-yyyy'
    )
    $numbers = @("0", "1", "-1", "1234.5678", "-1234.5678", "0.5", "0.125", "1E-05", "123456789012", "0.33333333333333331", "45658.75", "60", "61", "0.99999999", "2.5E+15", "-0.0004", "99.995", "1234567.891", "12345678901", "0.000123456", "1.5", "2.5", "-2.5", "0.05")
    $texts = @("abc", "123", "", " 前後 ", "全角ＡＢＣ")
    $xfIds = New-Object System.Collections.Generic.List[int]
    $labels = New-Object System.Collections.Generic.List[string]
    foreach ($id in $builtinIds) { $xfIds.Add($id); $labels.Add("builtin:$id") }
    for ($i = 0; $i -lt $custom.Count; $i++) { $xfIds.Add(164 + $i); $labels.Add($custom[$i]) }

    writeBook (Join-Path $booksDir "matrix_number.xlsx") @(@{ Name = "数値"; Xml = (newMatrixSheetXml $numbers $labels $false) }) $custom $xfIds.ToArray()
    writeBook (Join-Path $booksDir "matrix_number_1904.xlsx") @(@{ Name = "数値1904"; Xml = (newMatrixSheetXml $numbers $labels $false) }) $custom $xfIds.ToArray() $true
    writeBook (Join-Path $booksDir "matrix_text.xlsx") @(@{ Name = "文字"; Xml = (newMatrixSheetXml $texts $labels $true) }) $custom $xfIds.ToArray()

    # テキスト保存の規則（囲み・前後の空白・長い文字・非表示の行と列・結合・真偽・エラー・数式の結果・狭い列）
    $layout = New-Object System.Text.StringBuilder
    [void]$layout.Append('<sheetData>')
    $cases = @("カンマ,入り", 'ダブル"クォート', '"先頭がクォート', "セミコロン;入り", "改行`n入り", " 先頭の空白", "末尾の空白 ", "タブ_x0009_記号", "CR_x000D_記号", "全角，カンマ", "=式に見える", "'先頭のアポストロフィ")
    $row = 1
    foreach ($case in $cases) { [void]$layout.Append("<row r=""$row"">" + (textCell "A$row" $case) + (textCell "B$row" "次") + '</row>'); $row++ }
    [void]$layout.Append("<row r=""$row""><c r=""A$row"" t=""inlineStr""><is><t>  先頭の空白（preserve 無し）</t></is></c><c r=""B$row"" t=""inlineStr""><is><t>末尾の空白（preserve 無し）  </t></is></c></row>"); $row++
    foreach ($long in @(("あ" * 300), ("い" * 2000), ("う" * 32000))) { [void]$layout.Append("<row r=""$row"">" + (textCell "A$row" $long) + '</row>'); $row++ }
    [void]$layout.Append("<row r=""$row"" hidden=""1"">" + (textCell "A$row" "非表示の行") + '</row>'); $row++
    [void]$layout.Append("<row r=""$row"">" + (textCell "C$row" "C列") + (textCell "D$row" "非表示の列D") + (textCell "E$row" "E列") + '</row>'); $row++
    $mergeRow = $row
    [void]$layout.Append("<row r=""$row"">" + (textCell "F$row" "結合の左上") + (textCell "G$row" "結合で隠れた値") + '</row>'); $row++
    [void]$layout.Append("<row r=""$row""><c r=""A$row"" t=""b""><v>1</v></c><c r=""B$row"" t=""b""><v>0</v></c><c r=""C$row"" t=""e""><v>#DIV/0!</v></c><c r=""D$row"" t=""e""><v>#N/A</v></c></row>"); $row++
    # 数式の結果が保存されていないセルと、数式を表示するシートは、Excel なしの読み手が Excel に回すので reroute\ に置く
    [void]$layout.Append("<row r=""$row""><c r=""A$row""><f>1+1</f><v>2</v></c><c r=""B$row"" t=""str""><f>""a""&amp;""b""</f><v>ab</v></c></row>"); $row++
    [void]$layout.Append("<row r=""$row""><c r=""H$row"" s=""1""><v>45658</v></c><c r=""I$row""><v>1234567.891</v></c><c r=""J$row""><v>0.333333333333333</v></c></row>"); $row++
    [void]$layout.Append('</sheetData>')
    $layoutXml = '<cols><col min="4" max="4" width="9" hidden="1"/><col min="8" max="8" width="2" customWidth="1"/><col min="9" max="10" width="4" customWidth="1"/></cols>' + $layout.ToString() + "<mergeCells count=""1""><mergeCell ref=""F${mergeRow}:G${mergeRow}""/></mergeCells>"
    $zeroXml = '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><v>0</v></c><c r="B1"><v>1</v></c><c r="C1" s="1"><v>0</v></c></row></sheetData>'
    $filterXml = '<sheetData><row r="1">' + (textCell "A1" "見出し") + '</row><row r="2">' + (textCell "A2" "見える") + '</row><row r="3" hidden="1">' + (textCell "A3" "フィルタで隠れた") + '</row></sheetData><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="見える"/></filters></filterColumn></autoFilter>'
    $outlineXml = '<sheetData><row r="1">' + (textCell "A1" "親") + '</row><row r="2" outlineLevel="1" hidden="1">' + (textCell "A2" "畳んだ子") + '</row><row r="3" collapsed="1">' + (textCell "A3" "次") + '</row></sheetData>'
    writeBook (Join-Path $booksDir "probe_layout.xlsx") @(
        @{ Name = "規則"; Xml = $layoutXml }, @{ Name = "ゼロ非表示"; Xml = $zeroXml }, @{ Name = "フィルタ"; Xml = $filterXml }, @{ Name = "アウトライン"; Xml = $outlineXml },
        # 非表示のシートは出さないので、Excel に回す形（数式を表示する・数式の結果が無い）があっても読む
        @{ Name = "隠しシート"; Xml = '<sheetViews><sheetView showFormulas="1" workbookViewId="0"/></sheetViews><sheetData><row r="1">' + (textCell "A1" "隠し") + '<c r="B1"><f>3*3</f></c></row></sheetData>'; Hidden = $true }
    ) @() @(14)

    # 数式のキャッシュ値と、開いたときの再計算（calcPr の違い）。A: 正しいキャッシュ値 / B: わざと違うキャッシュ値 / C: 文字の数式で違うキャッシュ値
    $calcXml = '<sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><f>1+1</f><v>5</v></c><c r="C1" t="str"><f>"x"&amp;"y"</f><v>違う文字</v></c></row></sheetData>'
    $calcCases = [ordered]@{ "calc_none" = ""; "calc_excel" = '<calcPr calcId="191029"/>'; "calc_fullload" = '<calcPr calcId="191029" fullCalcOnLoad="1"/>'; "calc_old" = '<calcPr calcId="124519"/>'; "calc_manual" = '<calcPr calcId="191029" calcMode="manual"/>' }
    foreach ($name in $calcCases.Keys) {
        writeBook (Join-Path $booksDir "$name.xlsx") @(@{ Name = "計算"; Xml = $calcXml }) @() @() $false "" $calcCases[$name]
    }

    # 条件付き書式で表示形式が変わるセル（dxf の numFmt）
    $dxf = '<dxfs count="1"><dxf><numFmt numFmtId="200" formatCode="&quot;条件&quot;0.000"/></dxf></dxfs>'
    $cfXml = '<sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>50</v></c></row></sheetData><conditionalFormatting sqref="A1:B1"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>'
    writeBook (Join-Path $booksDir "cond_format.xlsx") @(@{ Name = "条件付き"; Xml = $cfXml }) @() @() $false $dxf

    # 数値の丸めの境目（種を決めた乱数と、境目の値）
    $invariant = [System.Globalization.CultureInfo]::InvariantCulture
    $random = New-Object System.Random 20261129
    $values = New-Object System.Collections.Generic.List[string]
    foreach ($exponent in -12..15) {
        for ($k = 0; $k -lt 12; $k++) {
            $mantissa = $random.NextDouble() * 9 + 1
            if ($random.Next(2) -eq 0) { $mantissa = -$mantissa }
            $values.Add(($mantissa * [math]::Pow(10, $exponent)).ToString("R", $invariant))
        }
    }
    foreach ($value in @("0.1", "0.2", "0.3", "1.005", "2.675", "1.0000000000000002", "0.30000000000000004", "123456789012345", "1234567890123456", "12345678901234567", "99999999999", "999999999999", "0.0000000001", "9.99999999999E-10", "1E+100", "-1E-300", "0.5", "1.5", "2.5", "0.045", "0.055", "1234.5", "1234.45", "1.23456789012E+19",
            "78738176780165.25", "-78738176780165.25", "78738176780165.75", "1234567890123.125", "1234567890123.375", "1234567890123.625", "1234567890123.875",
            "12345678901234.5", "12345678901235.5", "-12345678901234.5", "123456789012345.5", "0.12345678901234500", "0.12345678901234550", "4503599627370497", "9007199254740993")) {
        $values.Add($value)
    }
    $precisionFormats = @("General", "0", "0.00", "#,##0.0000000000", "0.00E+00", "0.000%", "# ?/?", "yyyy/mm/dd hh:mm:ss", "[h]:mm:ss.000")
    $precision = New-Object System.Text.StringBuilder
    [void]$precision.Append('<cols><col min="1" max="20" width="60" customWidth="1"/></cols><sheetData>')
    for ($i = 0; $i -lt $values.Count; $i++) {
        [void]$precision.Append("<row r=""$($i + 1)"">")
        for ($j = 0; $j -lt $precisionFormats.Count; $j++) {
            [void]$precision.Append("<c r=""$(toColumnName ($j + 1))$($i + 1)"" s=""$($j + 1)""><v>$($values[$i])</v></c>")
        }
        [void]$precision.Append('</row>')
    }
    [void]$precision.Append('</sheetData>')
    $precisionIds = @(0) + @(1..($precisionFormats.Count - 1) | ForEach-Object { 163 + $_ })
    writeBook (Join-Path $booksDir "precision.xlsx") @(@{ Name = "丸め"; Xml = $precision.ToString() }) @($precisionFormats | Select-Object -Skip 1) $precisionIds

    # 言語を指定した月名・曜日（[$-411]・[$-409] と mmm・mmmm・mmmmm・ddd・dddd の組み合わせ）
    $nameFormats = @(foreach ($lang in @('[$-411]', '[$-409]')) { foreach ($part in @('mmm', 'mmmm', 'mmmmm', 'ddd', 'dddd', 'yyyy/m/d(ddd)')) { "$lang$part" } })
    $nameIds = @(for ($i = 0; $i -lt $nameFormats.Count; $i++) { 164 + $i })
    $nameValues = @("45658.75", "45700", "45800", "45901", "1")
    writeBook (Join-Path $booksDir "locale_names.xlsx") @(@{ Name = "言語つきの名前"; Xml = (newMatrixSheetXml $nameValues $nameFormats $false) }) $nameFormats $nameIds

    # 組み込みの番号（164 未満）に formatCode も書いてあるブック（14 番に mm-dd-yy・3 番に 0.000）。Excel がどちらで出すかを答えで確かめる
    $overrideFormats = @('mm-dd-yy', '0.000')
    writeBook (Join-Path $booksDir "builtin_override.xlsx") @(@{ Name = "組み込みの上書き"; Xml = (newMatrixSheetXml @("45658.75", "1234.5") @("builtin:14", "builtin:15") $false) }) $overrideFormats @(14, 15) $false "" "" $mainNamespace 14

    newFormatCaseBooks
}

function newRowsSheetXml {
    # 行ごとに書式 1 つ（A 列に書式の名前、B 列から値）。$rows は @(書式, 値…) の並びで、行 i のセルは i 番目の書式（スタイル i + 1）。
    # 値の b:1・b:0 は真偽のセル、t:<文字> は文字のセル
    param ($rows)

    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append('<cols><col min="1" max="1" width="40" customWidth="1"/><col min="2" max="10" width="60" customWidth="1"/></cols><sheetData>')
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $row = $i + 1
        [void]$xml.Append("<row r=""$row"">" + (textCell "A$row" $rows[$i][0]))
        for ($j = 1; $j -lt $rows[$i].Count; $j++) {
            $ref = "$(toColumnName ($j + 1))$row"
            $value = $rows[$i][$j]
            if ($value -like "b:*") { [void]$xml.Append("<c r=""$ref"" s=""$($i + 1)"" t=""b""><v>$($value.Substring(2))</v></c>") }
            elseif ($value -like "t:*") { [void]$xml.Append("<c r=""$ref"" s=""$($i + 1)"" t=""inlineStr""><is><t xml:space=""preserve"">$(escapeXml $value.Substring(2))</t></is></c>") }
            else { [void]$xml.Append("<c r=""$ref"" s=""$($i + 1)""><v>$value</v></c>") }
        }
        [void]$xml.Append('</row>')
    }
    return $xml.Append('</sheetData>').ToString()
}

function newFormatCaseBooks {
    # 書式の総当たりの外で、Excel なしの読み手の字が Excel と違った書式と値（日本語の午前・午後、文字の区切りのある日付の負の値、指数の丸めの繰り上がり、
    # 文字の書式の負の数、真偽の文字の区切り、経過時間の負の値、分数の桁区切りと整数の部分の埋め、255 文字を超える字（数と文字の区切り）、
    # 丸めると 9999 年を超える日時、[DBNum3] の日本語の午前・午後と曜日など）。
    # 行を足すときは後ろに足す（2 枚目のシートが 7 番目の書式のスタイルを使う）
    $text = { param ([int]$length) "t:" + ("a" * $length) }
    # 絵文字（UTF-16 で 2 つ）
    $emoji = [char]::ConvertFromUtf32(0x1F600)
    $rows = @(
        @('[$-411]h:mm AM/PM', '0.1', '0.75', '0', '0.5'),
        @('[$-411]h:mm:ss AM/PM', '0.1', '0.75'),
        @('[$-411]h:mm A/P', '0.1', '0.75'),
        @('[$-411]AM/PM h:mm', '0.1', '0.75'),
        @('[$-411]yyyy/m/d h:mm am/pm', '45000.1', '45000.75'),
        @('[$-409]h:mm AM/PM', '0.1', '0.75'),
        @('yyyy/m/d;@', '-0.5', '-1', '45000', '3000000'),
        @('h:mm;@', '-0.5', '0.25'),
        @('[$-409]h:mm AM/PM;@', '-0.5', '0.75'),
        @('[$-411]ggge"年"m"月"d"日";@', '-0.5', '45000'),
        @('0.00;@', '-1.5', '2'),
        @('0;@', '-1'),
        @('0.00E+00', '999.5', '9.995', '99950', '0.0009995', '9.9949', '-999.5'),
        @('#.##E+00', '999.5', '9.995'),
        @('##0.0E+0', '999.95', '99995', '0.99995'),
        @('0.0E+0', '9.96', '99.96'),
        @('00.00E+000', '3.14159', '36526', '0.05', '9.9999', '999.99', '0', '0.5'),
        @('000E+0', '12345', '9.9999'),
        @('0.00e+00', '3.14159', '0.0123'),
        @('0.0e-0', '3.14159', '0.0123'),
        @('@', '-84322.367810794312', '-8.469031412372847E-5', '-0.5', '-123456789012', '-1234567.891', '84322.367810794312'),
        @('"["@"]"', '-9.87654321E-7', '-1234.56789012', 'b:1', 'b:0'),
        @('@@', '-84322.367810794312', 'b:0', 'b:1'),
        @(';;;', 'b:1', 'b:0', '1'),
        @('_ * #,##0_ ;_ * \-#,##0_ ;_ * "-"_ ;_ @_ ', 'b:1', 'b:0'),
        @('0.00;\-0.00;0.00;"文字:"@', 'b:1'),
        @('0.00', 'b:1'),
        @('@"様"', 'b:0'),
        @('General', 'b:1', 'b:0'),
        @('[h]', '-0.0086', '-1.5', '-0.5'),
        @('[m]', '-0.000001', '-1'),
        @('[s]', '-0.000001', '-1'),
        @('[ss].00', '-1', '-0.5', '0.5', '2958465.5', '2958466', '5815552.5'),
        @('[s]', '2958466', '5815552.5'),
        @('[s].0', '-0.5'),
        @('#,##0 ?/?', '29124.09', '1000.25', '0.25', '1234567.5'),
        @('#,### ?/?', '1000.25'),
        @('?/2', '2.5', '10000'),
        @('?/4', '1000', '5000'),
        @('?/?', '9999.5', '20000.5'),
        @('0.000', '1E+250', '1E+251'),
        @('0', '1E+254', '1E+255'),
        @('#,##0', '1E+191', '1E+192'),
        @('# ??/100', '2.25', '40.31', '1.001'),
        @('?/100', '0.29', '2.6'),
        # 文字の区切りの字が 255 文字を超えると #（@ だけの区切りは超えてもそのまま）
        @('_ * #,##0_ ;_ * \-#,##0_ ;_ * "-"_ ;_ @_ ', (& $text 253), (& $text 254)),
        @('@', (& $text 256)),
        @('0;-0;;@', (& $text 256)),
        @('[Red]@', (& $text 255), (& $text 256)),
        @('"x"@', (& $text 254), (& $text 255)),
        @('@*-', (& $text 255), (& $text 256)),
        @('@@', (& $text 127), (& $text 128)),
        # 負号を含めて 256 文字の数
        @('0', '-1E+253', '-1E+254'),
        # 分数の整数の部分の埋め
        @('00 ?/?', '5.5', '0.5', '0', '5', '-5.5'),
        @('0,000 ?/?', '5.5', '12345.5'),
        @('000 ??/??', '12.5'),
        @('?? ?/?', '5.5', '0.5', '0', '12.5', '123.5'),
        @('#,#00 ?/?', '5.5', '12345.5'),
        @('?0 ?/?', '0.5', '5.5'),
        @('# ?/?', '0', '0.5'),
        # [DBNum3] の日本語の午前・午後と曜日
        @('[DBNum3][$-411]h:mm AM/PM', '0.75', '0.1'),
        @('[DBNum3][$-411]ddd dddd aaa', '45000.75'),
        # 丸めると 9999 年 12 月 31 日を超える日時
        @('yyyy/m/d h:mm', '2958465.999995', '2958465.999994'),
        @('[h]:mm', '2958465.9999999', '2958465.99999'),
        @('[ss].00', '2958465.99999995', '2958465.9999999'),
        @('d', '2958465.9999999'),
        @('[s]', '2958465.9999999', '2958466.5'),
        # [$-409] の午前・午後と曜日、和暦の年 r、[$-411] の月名の 1 文字
        @('[$-409]h:mm A/P', '0.25', '0.75'),
        @('[$-409]h:mm am/pm', '0.25', '0.75'),
        @('[$-409]AM/PM h:mm', '0.25', '0.75'),
        @('[$-409]A/P', '0.25', '0.75'),
        @('h:mm a/p', '0.25', '0.75'),
        @('[$-409]aaa', '45658', '45659'),
        @('[$-409]yyyy/m/d(aaaa)', '45658'),
        @('r', '45658.75', '1462', '32516', '0', '43585'),
        @('rr"年"m"月"d"日"', '45658.75', '32516', '43586'),
        @('[$-409]rr', '45658.75'),
        @('[$-411]mmmmm', '366', '45689'),
        @('[$-411]mmmmmm', '366'),
        # 小数点の後ろの , （千で割る）
        @('0.,', '1234567', '999', '0.5'),
        @('#,###.,', '1234.5678', '0.5', '1234567'),
        @('0.,,', '1234567890'),
        @('0.,%', '1234567'),
        # " で囲んだ \ 1 文字（¥ と同じ。組み込みの 5〜8 番と同じ字の書式も）
        @('"\"0', '1', '-1'),
        @('0"\"', '1'),
        @('"\\"0', '1'),
        @('"\"#,##0;"\"-#,##0', '1234', '-1234'),
        @('"¥"#,##0.00;[Red]"¥"-#,##0.00', '1234.5', '-1234.5'),
        # 数字の部品の無い区切りの負号と、条件付きの書式の負号
        @('"文字"', '-1', '0', '1'),
        @('"文字";"負"', '-1'),
        @('[<=0]"以下";"超"', '-1', '0', '1'),
        @('[<0]"負";"正"', '-1'),
        @('[<=0]0', '-5'),
        @('[<-1]0', '-5'),
        @('[>100]"大";[>10]"中";"小"', '-1', '5', '50', '500'),
        @('[>-1]0.0;[Red]-0', '-1', '-0.5', '0.5'),
        @('[>-10]0;0', '-5', '-20'),
        @('[<5]"小"0;"大"0', '-5', '7'),
        @('[>=0]"a"0;[<-10]"b"0;"c"0', '-5', '-15', '5'),
        @('[=1]"one";"rest"0', '-5', '5'),
        # 条件は丸める前の値で比べる
        @('[=1]"一";0', '1.0000000000000002', '1'),
        @('[>=1]"大";"小"', '0.99999999999999989'),
        @('[=0.3]"x";0.0', '0.30000000000000004', '0.3'),
        # 分数の # の桁（埋めない・区切りを出さない）
        @('# #/#', '0', '0.5', '1.5', '-0.5'),
        @('# #/?', '0.5', '0'),
        @('# ?/#', '0.5', '0'),
        @('? #/#', '0.5', '0'),
        @('#-#/#', '0.5', '1.5'),
        @('# #/4', '0.5', '0'),
        @('# #/# "円"', '0.5', '0'),
        @('#/#', '0.5', '0'),
        # [DBNum] の標準のとても小さい値（桁を並べる。255 文字まで。負号は数えない）と、ふつうの値
        @('[DBNum1]General', '1E-100', '1E-253', '-1E-253', '1.23456789012345E-20', '12345'),
        @('[DBNum3]General', '1E-100', '0.5'),
        # 非正規化数（0）、百分率のあふれ、double の最大
        @('General', '4.9406564584124654E-324', '-4.9406564584124654E-324', '1.7976931348623157E+308', '-1.7976931348623157E+308'),
        @('0.00E+00', '4.9406564584124654E-324', '1.7976931348623157E+308'),
        @('0%', '9.99999999999999E+307', '-9.99999999999999E+307'),
        @('0.00%', '1E+308'),
        @('##0.0E+0', '1.7976931348623157E+308'),
        # 数の区切りの言語の指定のうち、数字の形を変えないもの（読む）と、[DBNum3] の 411 の日付（読む）
        @('[$-1010409]0', '12345'),
        @('[$-1000000]0.00', '12345'),
        @('[$-ja-JP]0', '12345'),
        @('[$-en-US]#,##0.00', '12345'),
        @('[DBNum3][$-411]yyyy/m/d', '45000.75'),
        # ゼロを表示しないシート（3 枚目）で使う書式
        @('0.00;-0.00;"ゼロ"', '0', '1'),
        @('0;-0;0', '0'),
        @('0;-0;@', '0'),
        @('[<0]"負";"零"', '0'),
        # 2 つの区切りの条件付きの書式の、2 つ目（条件なし）の負号（1 つ目が = でなく境目が 0 以下なら付けない）
        @('[>0]0;-0', '-1'),
        @('[>0]#,##0;[Red]-#,##0', '-1'),
        @('[>0]0;"▲"0', '-1'),
        @('[<-5]0;0', '-1', '-7'),
        @('[<=-1]"a";"b"', '-0.99999999999999989', '-1'),
        @('[>5]0;0', '-1'),
        @('[=-1]0;0', '-1', '-0.99999999999999989'),
        @('[>=-1]0;0', '-1', '-7'),
        @('[<>0]0;0', '-1'),
        # 会計の 41〜44 番と同じ字で、- を \ なしで書いた書式（今の字は組み込み）
        @('_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ ', '-1234.5', '1234.5', '0'),
        @('_ "¥"* #,##0_ ;_ "¥"* -#,##0_ ;_ "¥"* "-"_ ;_ @_ ', '-1234.5', '1234.5', '0'),
        @('_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * "-"??_ ;_ @_ ', '-1234.5', '0'),
        @('_ "¥"* #,##0.00_ ;_ "¥"* -#,##0.00_ ;_ "¥"* "-"??_ ;_ @_ ', '-1234.5', '0'),
        @('_ "\"* #,##0_ ;_ "\"* -#,##0_ ;_ "\"* "-"_ ;_ @_ ', '-1234.5'),
        # ゼロを表示しないシートで、3 つ以上の区切りの条件付きの書式（3 枚目で使う）
        @('[>0]0;[<0]-0;"z"', '1', '-1'),
        @('[=0]"z";[>0]0;-0', '1', '-1'),
        @('[>0]0;[<0]-0;0', '1', '-1'),
        @('[=0]"z";0', '1'),
        # 負号を付ける区切りで絶対値が丸めて 0 になる負の値は、絶対値で区切りを選び直す
        @('[<=0]"▲"0;0', '-0.4', '-0.6'),
        @('[>=0]"a"0;[<-10]"b"0;"c"0', '-0.4', '-0.6'),
        @('[<=0]-0;0', '-0.4', '-0.6'),
        @('[<0.3]"x"0;"y"0', '-0.4', '-0.04'),
        @('[<=0]"n"0.0;"p"0.0', '-0.04', '-0.4'),
        @('[<=0]"a"0;[>=0]"b"0;"c"0', '-0.4', '-0.6'),
        @('[<1]0.00;0', '-0.0004', '-0.4'),
        # [$-409] の元号（出さない）と和暦の年（西暦の 4 桁）
        @('[$-409]ggge', '43586', '0'),
        @('[$-409]g ee', '43586'),
        @('[$-409]ge.m.d', '32516'),
        # 指数の形の , （千で割らない）
        @('0.,E+0', '1234567'),
        @('0,E+0', '1234567'),
        @('0.0,E+0', '1234567', '0.5'),
        @('#,##0.0E+0', '1234567', '0.5'),
        @('00,E+0', '0.5'),
        # 条件の境目は有効数字 15 桁に切り捨てる
        @('[>123456789012345678]"a";"b"', '123456789012345000', '123456789012345500'),
        @('[>0.1234567890123459]"a";"b"', '0.123456789012345', '0.1234567890123455'),
        # 整数の桁の無い書式も整数の部分を出す
        @('.00', '1234.567', '0.5', '0', '-1234.567'),
        @('.0,', '1234567'),
        @('.', '1234.567', '0.5'),
        @('.##', '1234.567'),
        @('.,', '1234567'),
        @('"x".00', '1234.567'),
        @('.00E+00', '1234.567', '0.5'),
        @('.0%', '1234.567'),
        # 漢数字と日本語の言語の指定（読む）
        @('[DBNum1][$-411]0', '12345'),
        @('[DBNum1][$-ja-JP]0', '12345'),
        @('[DBNum1][$¥-411]0', '12345'),
        @('[DBNum1][$¥]0', '100'),
        # 文字のセルと真偽のセルは、最後の @ の区切りで出す（日本語の日付と時刻の既定の書式 yyyy/m/d;@ など。右から左の文字・絵文字も）
        @('yyyy/m/d;@', 't:abc', 't:', 't:未定', 'b:1', 'b:0', 't:مرحبا بالعالم', 't:שלום עולם', ('t:' + $emoji + '絵文字👍')),
        @('[$-409]h:mm AM/PM;@', 't:abc', 'b:1'),
        @('[$-411]ggge"年"m"月"d"日";@', 't:未定', 'b:0'),
        @('0;"<"@">"', 't:abc', 't:', 'b:1', 't:مرحبا بالعالم', ('t:' + $emoji + '絵文字👍')),
        @('#,##0;"("@")"', 't:abc'),
        @('0;@_)', 't:abc'),
        @('0.00;"文字:"@*-', 't:abc'),
        @('0;-0;@', 't:abc', 'b:1'),
        @('0;-0;"<"@">"', 't:abc', 't:'),
        @('0;-0;@@', 't:abc', 'b:0'),
        @('yyyy/m/d;yyyy/m/d;@', 't:abc'),
        # 文字の区切りの 255 文字の境目（@ だけの区切りは超えてもそのまま。数え方は UTF-16 の数）
        @('yyyy/m/d;@', (& $text 256)),
        @('0;"<"@">"', (& $text 253), (& $text 254)),
        @('0;"x"@', (& $text 254), (& $text 255)),
        @('0;@*-', (& $text 255), (& $text 256)),
        @('0;"x"@', ('t:' + ($emoji * 127)), ('t:' + ($emoji * 128))),
        # 文字の区切りの , と、" で囲むか \ を付けた数字・/（文字のまま。数の部品 0 . % / のある文字の区切りは、Excel がブックを開かない）
        @('0;@,', 't:abc', 't:', 'b:1'),
        @('0;@"0"', 't:abc'),
        @('0;@\0', 't:abc'),
        @('0;@"/"', 't:abc', 'b:1')
    )
    $formats = [string[]]@($rows | ForEach-Object { $_[0] })
    $ids = [int[]]@(for ($i = 0; $i -lt $formats.Count; $i++) { 164 + $i })
    # 2 枚目は、# になるセル（yyyy/m/d;@ の負の値）だけのシート（シートが消えない）
    $hashOnly = '<sheetData><row r="1"><c r="A1" s="7"><v>-0.5</v></c></row></sheetData>'
    # 3 枚目は、ゼロを表示しないシート（3 つ目の区切りのある書式だけ、その区切りで出す。非正規化数も 0）
    $zeroCells = New-Object System.Text.StringBuilder
    $column = 1
    foreach ($code in @('0.00;-0.00;"ゼロ"', '0;-0;0', '0;-0;@', '[<0]"負";"零"', 'General', '[>0]0;[<0]-0;"z"', '[=0]"z";[>0]0;-0', '[>0]0;[<0]-0;0', '[=0]"z";0')) {
        $style = [array]::IndexOf($formats, $code) + 1
        foreach ($value in @('0', '1E-320')) {
            [void]$zeroCells.Append("<c r=""$(toColumnName $column)1"" s=""$style""><v>$value</v></c>")
            $column++
        }
    }
    $zeroXml = '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews><sheetData><row r="1">' + $zeroCells.ToString() + '<c r="' + (toColumnName $column) + '1"><v>1</v></c></row></sheetData>'
    # 4 枚目は、真偽の値を XML の書き方（true・false）で書いたセル
    $boolXml = '<sheetData><row r="1"><c r="A1" t="b"><v>true</v></c><c r="B1" t="b"><v>false</v></c><c r="C1" t="b"><v>1</v></c></row></sheetData>'
    writeBook (Join-Path $booksDir "format_cases.xlsx") @(
        @{ Name = "書式の境目"; Xml = (newRowsSheetXml $rows) }, @{ Name = "#だけ"; Xml = $hashOnly }, @{ Name = "ゼロ非表示"; Xml = $zeroXml }, @{ Name = "真偽の書き方"; Xml = $boolXml }
    ) $formats $ids

    # 非表示の 1 枚目と作業中の 2 枚目（bookViews の activeTab）、formatCode16 のある書式（元年でないもの）は読む
    $viewXml = '<sheetData><row r="1">' + (textCell "A1" "見える") + '<c r="B1" s="1"><v>1234.5</v></c></row></sheetData>'
    writeBook (Join-Path $booksDir "book_views.xlsx") @(@{ Name = "隠し"; Xml = '<sheetData><row r="1">' + (textCell "A1" "隠し") + '</row></sheetData>'; Hidden = $true }, @{ Name = "見える"; Xml = $viewXml }) @('#,##0.00') @(164) $false "" "" $mainNamespace 164 '<bookViews><workbookView activeTab="1"/></bookViews>' @{ 0 = '[$-en-US]#,##0.00' }

    # formatCode16 に元年（x-gannen）のある書式でも、和暦の年が 1 でない値は formatCode と同じ字（読む。年が 1 の値は reroute\gannen_format16）
    $gannenXml = '<sheetData><row r="1"><c r="A1" s="1"><v>45658</v></c><c r="B1" s="1"><v>43585</v></c><c r="C1" s="1"><v>1</v></c><c r="D1" s="2"><v>45658</v></c></row></sheetData>'
    writeBook (Join-Path $booksDir "gannen_years.xlsx") @(@{ Name = "和暦"; Xml = $gannenXml }) @('[$]ggge"年"m"月"d"日";@', '[$]ge.m.d') @(164, 165) $false "" "" $mainNamespace 164 "" @{ 0 = '[$-ja-JP-x-gannen]ggge"年"m"月"d"日";@'; 1 = '[$-ja-JP-x-gannen]ge.m.d' }

    # 1904 年起点の日付の上限（9999 年 12 月 31 日 = 2957003）と負の値
    $rows1904 = @(
        @('yyyy/m/d', '3000000', '2957003', '2957004', '-0.5'),
        @('yyyy/m/d;@', '-0.5'),
        @('[ss].00', '-0.5', '2958465'),
        @('[h]', '-0.0086', '2958465.99999'),
        @('mm:ss', '2958465'),
        @('yyyy/m/d h:mm', '2957003.999995', '2957003.999994'),
        # 負の区切り（2 つ目）の時刻は、区切りに書いた - だけを出す
        @('[h]:mm;[Red]-[h]:mm', '-0.5', '-1', '-0.0086', '0.5'),
        @('[h]:mm;[h]:mm', '-0.5'),
        @('[>0]h:mm;-h:mm', '-0.5'),
        @('[<-5]h:mm;-h:mm', '-0.5'),
        # 1 つ目の区切りの言語の指定は、後ろの日付の区切りにも効く（後ろの区切りの指定は使わない）
        @('[$-409]aaa;aaa', '-0.5'),
        @('[$-409]A/P;A/P;A/P', '-0.5', '0', '0.5'),
        @('[$-411]mmm;mmm', '-1'),
        @('[$-409]mmm;[$-411]mmm', '-1'),
        @('aaa;[$-409]aaa', '-1')
    )
    $formats1904 = [string[]]@($rows1904 | ForEach-Object { $_[0] })
    $ids1904 = [int[]]@(for ($i = 0; $i -lt $formats1904.Count; $i++) { 164 + $i })
    writeBook (Join-Path $booksDir "format_cases_1904.xlsx") @(@{ Name = "1904年起点"; Xml = (newRowsSheetXml $rows1904) }) $formats1904 $ids1904 $true
}

function newRerouteBooks {
    # Excel なしの読み手（scripts\native\XlsxReader.cs）が読まずに Excel に回すブック。回す理由ごとに 1 冊。
    # どのブックも、回す理由になる形のほかは普通のセル（文字と数値）だけにする（ほかの理由で回らないように）
    [System.IO.Directory]::CreateDirectory($rerouteDir) | Out-Null
    $plain = (textCell "A1" "普通の文字") + '<c r="B1"><v>1</v></c>'
    $sheet = { param ([string]$cells, [string]$before = "") $before + '<sheetData><row r="1">' + $plain + $cells + '</row></sheetData>' }
    $books = [ordered]@{
        # 数式の結果が保存されていないセル（数値の数式と、文字の数式）
        "no_cached_value" = @{ Sheets = @(@{ Name = "結果なし"; Xml = (& $sheet '<c r="C1"><f>3*3</f></c><c r="D1" t="str"><f>"x"&amp;"y"</f></c>') }) }
        # 数式を表示するシート
        "show_formulas" = @{ Sheets = @(@{ Name = "数式表示"; Xml = (& $sheet '<c r="C1"><f>1+1</f><v>2</v></c>' '<sheetViews><sheetView showFormulas="1" workbookViewId="0"/></sheetViews>') }) }
        # 値のメタデータのあるセル（データ型・セル内の画像。キャッシュ値は #VALUE!）
        "rich_value" = @{ Sheets = @(@{ Name = "リッチ値"; Xml = (& $sheet '<c r="C1" t="e" vm="1"><v>#VALUE!</v></c>') }) }
        # 日付の型のセル
        "date_cell" = @{ Sheets = @(@{ Name = "日付型"; Xml = (& $sheet '<c r="C1" t="d"><v>2025-01-01T00:00:00</v></c>') }) }
        # 知らない型のセル
        "unknown_cell_type" = @{ Sheets = @(@{ Name = "知らない型"; Xml = (& $sheet '<c r="C1" t="x"><v>1</v></c>') }) }
        # 数でない数値のセル（書式の再現が例外にする）
        "bad_number" = @{ Sheets = @(@{ Name = "数でない"; Xml = (& $sheet '<c r="C1"><v>abc</v></c>') }) }
        # [DBNum1] の日付（書式の再現が確かめていない部品）
        "dbnum_date" = @{ Sheets = @(@{ Name = "漢数字の日付"; Xml = (& $sheet '<c r="C1" s="1"><v>45658</v></c>') }); Formats = @('[DBNum1]ggge"年"m"月"d"日"') }
        # 分子の大きい仮分数（書式の再現が確かめていない部品）
        "fraction_large" = @{ Sheets = @(@{ Name = "大きい仮分数"; Xml = (& $sheet '<c r="C1" s="1"><v>45658.75</v></c>') }); Formats = @('?/4') }
        # 分子・分母の桁に 0 のある分数（書式の再現が確かめていない部品。Excel は分母を前に 0 で埋める）
        "fraction_zero" = @{ Sheets = @(@{ Name = "分数の0"; Xml = (& $sheet '<c r="C1" s="1"><v>1000.25</v></c>') }); Formats = @('# 0/00') }
        # 暦の指定（B2 はヒジュラ暦。テキスト保存と画面の表示で暦が違う）
        "hijri_calendar" = @{ Sheets = @(@{ Name = "暦"; Xml = (& $sheet '<c r="C1" s="1"><v>45000</v></c>') }); Formats = @('B2yyyy/mm/dd') }
        # 1 京以上の漢数字の標準（位取りでなく桁を並べる）
        "dbnum_large" = @{ Sheets = @(@{ Name = "大きい漢数字"; Xml = (& $sheet '<c r="C1" s="1"><v>1E+20</v></c>') }); Formats = @('[DBNum1]General') }
        # 大きすぎる経過時間
        "elapsed_large" = @{ Sheets = @(@{ Name = "大きい経過時間"; Xml = (& $sheet '<c r="C1" s="1"><v>1E+100</v></c>') }); Formats = @('[s]') }
        # @ が最後でない区切りにある書式の文字（Excel はこの形の書式のブックを開かない）
        "at_not_last" = @{ Sheets = @(@{ Name = "途中の文字の区切り"; Xml = (& $sheet ((textCell "C1" "abc") -replace '<c r="C1"', '<c r="C1" s="1"')) }); Formats = @('"x"@;0') }
        # 条件と @ のある区切りが混ざる書式の数（区切りの選び方を詰めていない）
        "cond_at" = @{ Sheets = @(@{ Name = "条件と文字"; Xml = (& $sheet '<c r="C1" s="1"><v>-5</v></c>') }); Formats = @('[<0]0;@') }
        # 作業中のシート（bookViews が無いので 1 枚目）が非表示（ほかの道具が作ったブック。Excel のテキスト保存は非表示のシートも出す）
        "hidden_active_sheet" = @{ Sheets = @(@{ Name = "隠し"; Xml = (& $sheet ""); Hidden = $true }, @{ Name = "見える"; Xml = (& $sheet "") }) }
        # formatCode16 に元年（x-gannen）のある書式（Excel は 平成元年 と出す。formatCode には書かれない）
        "gannen_format16" = @{ Sheets = @(@{ Name = "元年"; Xml = (& $sheet '<c r="C1" s="1"><v>32516</v></c>') }); Formats = @('[$]ggge"年"m"月"d"日";@'); Format16 = @{ 0 = '[$-ja-JP-x-gannen]ggge"年"m"月"d"日";@' } }
        # 数式の保存値が空（<v/>。ほかの道具が書く）
        "empty_cached_value" = @{ Sheets = @(@{ Name = "空の保存値"; Xml = (& $sheet '<c r="C1"><f>B1*2</f><v/></c>') }) }
        # 真偽のセルの値が 1・0・true・false のどれでもない
        "bool_value" = @{ Sheets = @(@{ Name = "真偽の値"; Xml = (& $sheet '<c r="C1" t="b"><v>yes</v></c>') }) }
        # 分母を決めた分数で、分子が半分の近く（Excel の丸めの向きが値によって違う）
        "fraction_half" = @{ Sheets = @(@{ Name = "半分の分数"; Xml = (& $sheet '<c r="C1" s="1"><v>2.675</v></c>') }); Formats = @('# ??/100') }
        # システムの長い日付（地域の設定の形を直せないときだけ回る。読み手のテストが、直せない形を頼みで渡す）
        "system_date" = @{ Sheets = @(@{ Name = "長い日付"; Xml = (& $sheet '<c r="C1" s="1"><v>45658.75</v></c><c r="D1" s="2"><v>45658.75</v></c>') }); Formats = @('[$-F800]dddd, mmmm dd, yyyy', '[$-F400]h:mm:ss AM/PM') }
        # ワークシートでもグラフシートでもないシート（Excel 4.0 のマクロのシート）
        "macro_sheet" = @{ Sheets = @(@{ Name = "マクロ"; Xml = (& $sheet ""); Type = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" }) }
        # Strict OOXML
        "strict" = @{ Sheets = @(@{ Name = "厳格"; Xml = (& $sheet "") }); Namespace = "http://purl.oclc.org/ooxml/spreadsheetml/main" }
        # 壊れた XML のシート（閉じていない要素）
        "broken_xml" = @{ Sheets = @(@{ Name = "壊れた"; Xml = '<sheetData><row r="1">' + $plain }) }
    }
    foreach ($name in $books.Keys) {
        $book = $books[$name]
        [string[]]$formats = @()
        if ($book.ContainsKey("Formats")) { $formats = $book.Formats }
        $ids = [int[]]@(for ($i = 0; $i -lt $formats.Count; $i++) { 164 + $i })
        $namespace = if ($book.ContainsKey("Namespace")) { $book.Namespace } else { $mainNamespace }
        $format16 = if ($book.ContainsKey("Format16")) { $book.Format16 } else { @{} }
        writeBook (Join-Path $rerouteDir "$name.xlsx") $book.Sheets $formats $ids $false "" "" $namespace 164 "" $format16
    }
}

# ---------------------------------------------------------------- Excel

function startExcel {
    # 自分で Excel を起こし、COM と Process を返す（Process は起こした直後に PID から取り、ハンドルを持っておく）
    $app = New-Object -ComObject Excel.Application
    $processId = [uint32]0
    [void][TebunkoXlsxAnswersNative]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$processId)
    $process = [System.Diagnostics.Process]::GetProcessById([int]$processId)
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.ScreenUpdating = $false
    $app.EnableEvents = $false
    $app.AutomationSecurity = 3   # msoAutomationSecurityForceDisable（マクロを動かさない）
    return @{ App = $app; Process = $process }
}

function stopExcel {
    param ($excel)
    try {
        $excel.App.Quit()
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel.App)
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if (-not $excel.Process.WaitForExit(15000)) {
            stopStartedProcess $excel.Process
        }
    }
}

function releaseCom($object) {
    if ($null -ne $object) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
}

function newObjectBook {
    # 図形・コメント・ヘッダー/フッターのあるブックを Excel で作る（Excel が保存した本物の XML にするため）。
    # セルの答えのほか、6-3 の図形などの読み手の比べにも使う
    param ($app, [string]$path)

    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    $wb = $app.Workbooks.Add()
    try {
        $ws = $wb.Worksheets.Item(1)
        $ws.Name = "図形"
        $ws.Range("A1").Value2 = "項目"; $ws.Range("B1").Value2 = "売上"; $ws.Range("C1").Value2 = "利益"
        $ws.Range("A2").Value2 = "東"; $ws.Range("B2").Value2 = 100; $ws.Range("C2").Value2 = 30
        $ws.Range("A3").Value2 = "西"; $ws.Range("B3").Value2 = 80; $ws.Range("C3").Value2 = 20
        $ws.Range("A4").Value2 = "南"; $ws.Range("B4").Value2 = 60; $ws.Range("C4").Value2 = 10
        $textBox = $ws.Shapes.AddTextbox(1, 200, 20, 150, 60)
        $textBox.TextFrame2.TextRange.Text = "1 行目の段落`r2 行目　""引用""`r`rタブ`tの後`v改行の後"
        $sameBox = $ws.Shapes.AddTextbox(1, 200, 20, 100, 30)
        $sameBox.TextFrame2.TextRange.Text = "同じ位置の 2 つ目"
        $left = $ws.Shapes.AddShape(1, 400, 100, 80, 40); $left.TextFrame2.TextRange.Text = "グループの左"
        $right = $ws.Shapes.AddShape(1, 490, 100, 80, 40); $right.TextFrame2.TextRange.Text = "グループの右"
        [void]$ws.Shapes.Range([object[]]@($left.Name, $right.Name)).Group()
        [void]$ws.Shapes.AddTextEffect(0, "ワードアートの文字", "Arial", 24, 0, 0, 50, 300)
        $chart = $ws.ChartObjects().Add(50, 400, 300, 200).Chart
        $chart.SetSourceData($ws.Range("A1:C4"))
        $chart.ChartType = 51
        $chart.HasTitle = $true; $chart.ChartTitle.Text = "地域別の売上"
        $axis = $chart.Axes(2); $axis.HasTitle = $true; $axis.AxisTitle.Text = "金額（万円）"
        $smartArt = $ws.Shapes.AddSmartArt($app.SmartArtLayouts.Item(1), 400, 300, 300, 150)
        $nodes = $smartArt.SmartArt.AllNodes
        for ($i = 1; $i -le $nodes.Count; $i++) { $nodes.Item($i).TextFrame2.TextRange.Text = "段階$i" }
        [void]$ws.Range("B2").AddComment("メモの 1 行目`n2 行目 ""引用""")
        [void]$ws.Range("C3").AddComment("C3 のメモ")
        [void]$ws.Range("A10").AddComment("下の行のメモ")
        $thread = $ws.Range("A4").AddCommentThreaded("スレッドの最初")
        [void]$thread.AddReply("返信の文字")
        $page = $ws.PageSetup
        $page.LeftHeader = "社外秘&&部外秘"
        $page.CenterHeader = '&"ＭＳ ゴシック,太字"&12見出し&K00FF00色'
        $page.RightHeader = "&P / &N ページ &D &T"
        $page.LeftFooter = "&F &A &Z"
        $page.CenterFooter = "1 行目`n2 行目"
        $page.DifferentFirstPageHeaderFooter = $true
        $page.FirstPage.CenterHeader.Text = "先頭ページのヘッダー"
        $page.OddAndEvenPagesHeaderFooter = $true
        $page.EvenPage.CenterFooter.Text = "偶数ページのフッター"

        $hidden = $wb.Worksheets.Add([Type]::Missing, $ws)
        $hidden.Name = "隠し"
        $hiddenBox = $hidden.Shapes.AddTextbox(1, 10, 10, 100, 30); $hiddenBox.TextFrame2.TextRange.Text = "非表示のシートの図形"
        $hidden.Visible = 0
        $headerOnly = $wb.Worksheets.Add([Type]::Missing, $hidden)
        $headerOnly.Name = "ヘッダーだけ"
        $headerOnly.Range("A1").Value2 = "本文"
        $headerOnly.PageSetup.CenterHeader = "&L左だけ&R右だけ"
        $chartSheet = $wb.Charts.Add()
        $chartSheet.SetSourceData($ws.Range("A1:B4"))
        $chartSheet.HasTitle = $true; $chartSheet.ChartTitle.Text = "グラフシートの題"
        $chartSheet.Name = "グラフ1"
        $chartSheet.PageSetup.CenterFooter = "グラフシートのフッター"
        $wb.SaveAs($path, 51)
    } finally {
        $wb.Close($false)
        releaseCom $wb
    }
}

# ---------------------------------------------------------------- 答え

function quoteTsvCell {
    # テキスト保存と同じ囲みの規則: , " タブ 改行 を含むセルだけ " で囲み、中の " は "" にする
    param ([string]$text)
    if ($text -match '[,"\t\r\n]') { return '"' + $text.Replace('"', '""') + '"' }
    return $text
}

function writeAnswer {
    # 製品の prettyTsv と同じ形（BOM 付き UTF-8・末尾に CRLF）で書く。空なら書かない
    param ([string]$dir, [string]$sheetName, [string]$content)
    if ($content -eq "") { return }
    [System.IO.Directory]::CreateDirectory($dir) | Out-Null
    [System.IO.File]::WriteAllText((Join-Path $dir "$sheetName.tsv"), "${content}`r`n", $utf8Bom)
}

function openBook {
    param ($app, [string]$path)
    # 読み取り専用・リンク更新なし（製品の extractWorkbook と同じ開き方）
    return $app.Workbooks.Open($path, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
}

function writeSaveAnswers {
    # 今の製品の経路: 表示しているシートごとに SaveAs(42) し、使用範囲の左上を formatTsv に渡して A1 からの位置に戻す。
    # $local を付けると SaveAs の Local（10 番目の引数）を True にする（local\ の答え。日付・通貨などが地域の設定の規則で書かれる）
    param ($app, [string]$bookPath, [string]$outDir, [string]$tmpDir, [bool]$local = $false)

    $sheets = New-Object System.Collections.Generic.List[object]
    $wb = openBook $app $bookPath
    try {
        $worksheets = $wb.Worksheets
        foreach ($ws in @($worksheets)) {
            try {
                if ($ws.Visible -ne -1) { continue }
                $used = $ws.UsedRange
                $first = @($used.Row, $used.Column)
                releaseCom $used
                # SaveAs はシートの名前を保存先のファイル名に変えるため、名前は先に控える
                $sheetName = $ws.Name
                $tmpPath = Join-Path $tmpDir ("sheet{0}.tmp" -f $ws.Index)
                [void]$ws.Activate()
                if ($local) {
                    $missing = [Type]::Missing
                    [void]$ws.SaveAs($tmpPath, 42, $missing, $missing, $missing, $missing, $missing, $missing, $missing, $true)
                } else {
                    [void]$ws.SaveAs($tmpPath, 42)
                }
                $sheets.Add(@($sheetName, $tmpPath, $first[0], $first[1]))
            } finally {
                releaseCom $ws
            }
        }
        releaseCom $worksheets
    } finally {
        $wb.Close($false)
        releaseCom $wb
    }
    foreach ($sheet in $sheets) {
        $content = formatTsv ([System.IO.File]::ReadAllText($sheet[1])) $sheet[2] $sheet[3]
        writeAnswer $outDir $sheet[0] $content
        Remove-Item -LiteralPath $sheet[1] -Force
    }
}

function writeDisplayAnswers {
    # 画面の表示: 使用範囲の行・列を表示し、列を自動調整してから（列幅で字が変わらないように）、セルごとに Range.Text を読む。ブックは保存しない
    param ($app, [string]$bookPath, [string]$outDir)

    $wb = openBook $app $bookPath
    try {
        $worksheets = $wb.Worksheets
        foreach ($ws in @($worksheets)) {
            try {
                if ($ws.Visible -ne -1) { continue }
                $used = $ws.UsedRange
                try {
                    $columns = $used.EntireColumn
                    $columns.Hidden = $false
                    [void]$columns.AutoFit()
                    releaseCom $columns
                    $rowCount = $used.Rows.Count
                    $columnCount = $used.Columns.Count
                    $lines = New-Object System.Collections.Generic.List[string]
                    for ($r = 1; $r -le $rowCount; $r++) {
                        $cells = New-Object System.Collections.Generic.List[string]
                        for ($c = 1; $c -le $columnCount; $c++) {
                            $cell = $used.Cells.Item($r, $c)
                            $cells.Add((quoteTsvCell ([string]$cell.Text)))
                            releaseCom $cell
                        }
                        $lines.Add(($cells -join "`t"))
                    }
                    writeAnswer $outDir $ws.Name (formatTsv ($lines -join "`r`n") $used.Row $used.Column)
                } finally {
                    releaseCom $used
                }
            } finally {
                releaseCom $ws
            }
        }
        releaseCom $worksheets
    } finally {
        $wb.Close($false)
        releaseCom $wb
    }
}

# ---------------------------------------------------------------- 本体

[System.IO.Directory]::CreateDirectory($booksDir) | Out-Null
if ($ZipBooksOnly) {
    newZipBooks
    newRerouteBooks
    return
}
$tmpDir = Join-Path ([System.IO.Path]::GetTempPath()) ("tebunko_xlsx_answers_" + [guid]::NewGuid().ToString("N"))
[System.IO.Directory]::CreateDirectory($tmpDir) | Out-Null
$excel = $null
try {
    # ユーザー名は Excel が起動するときに読むので、起動の前に変える
    setTestOfficeUser $officeUserKey $officeUserBackup
    $excel = startExcel
    if (-not $AnswersOnly) {
        newZipBooks
        newRerouteBooks
        $objectBook = Join-Path $booksDir "objects.xlsx"
        newObjectBook $excel.App $objectBook
        # Excel が保存したブックには、作成者名・コメントの作成者の表示名・保存先のパス・プリンターの設定が入る。取り除いてから答えを作る
        & "$PSScriptRoot\scrub_personal.ps1" -Path $booksDir
    }
    foreach ($kind in @("save", "local", "display")) {
        $dir = Join-Path $OutDir $kind
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
    }
    foreach ($book in @(Get-ChildItem -LiteralPath $booksDir -Filter *.xlsx | Sort-Object Name)) {
        Write-Output "答え: $($book.Name)"
        # 元のブックを Excel に開かせたまま保存し直さないよう、写しを開く（SaveAs でブックの名前が変わるため）
        $copy = Join-Path $tmpDir $book.Name
        Copy-Item -LiteralPath $book.FullName -Destination $copy -Force
        writeSaveAnswers $excel.App $copy (Join-Path $OutDir "save\$($book.BaseName)") $tmpDir
        writeSaveAnswers $excel.App $copy (Join-Path $OutDir "local\$($book.BaseName)") $tmpDir $true
        writeDisplayAnswers $excel.App $copy (Join-Path $OutDir "display\$($book.BaseName)")
        Remove-Item -LiteralPath $copy -Force
    }
} finally {
    try {
        if ($null -ne $excel) { stopExcel $excel }
    } finally {
        [void](restoreOfficeUser $officeUserKey $officeUserBackup)
        Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
