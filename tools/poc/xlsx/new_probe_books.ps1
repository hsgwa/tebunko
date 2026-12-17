# PoC: 突き合わせ用の試験ブックを、Excel を使わずに ZIP で直接作る。
#   matrix_number.xlsx … 行 = 書式（組み込みの番号・ユーザー定義）、列 = 数値。列幅は広い
#   matrix_text.xlsx   … 行 = 書式、列 = 文字の値
#   probe_layout.xlsx  … テキスト保存の規則（囲み・非表示・結合・長い文字・狭い列・数式の結果が無いなど）
# 使い方: .\tools\poc\xlsx\new_probe_books.ps1 -Out <フォルダ>
param ([Parameter(Mandatory)] [string]$Out)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
New-Item -ItemType Directory -Force $Out | Out-Null
$inv = [Globalization.CultureInfo]::InvariantCulture

function esc([string]$s) { return [Security.SecurityElement]::Escape($s) }
function colName([int]$n) { $s = ""; while ($n -gt 0) { $n--; $s = [string][char](65 + $n % 26) + $s; $n = [math]::Floor($n / 26) }; return $s }

function writeBook([string]$path, $sheets, [string[]]$customFormats, [int[]]$xfNumFmtIds, [bool]$date1904 = $false, [string]$dxfXml = "", [string]$calcPr = "") {
    # $sheets: @{ Name; Xml（sheetData を含む worksheet の中身）; Hidden }
    if (Test-Path $path) { Remove-Item -LiteralPath $path -Force }
    $fs = [IO.File]::Open($path, "CreateNew")
    $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Create)
    $utf8 = New-Object Text.UTF8Encoding($false)
    function add([string]$name, [string]$text) {
        $e = $zip.CreateEntry($name)
        $w = New-Object IO.StreamWriter($e.Open(), $utf8)
        $w.Write($text); $w.Dispose()
    }
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n"
    $ct = $head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    for ($i = 1; $i -le $sheets.Count; $i++) { $ct += "<Override PartName=""/xl/worksheets/sheet$i.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>" }
    $ct += '</Types>'
    add "[Content_Types].xml" $ct
    add "_rels/.rels" ($head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    $wb = $head + '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    if ($date1904) { $wb += '<workbookPr date1904="1"/>' }
    $wb += '<sheets>'
    $rels = $head + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    for ($i = 1; $i -le $sheets.Count; $i++) {
        $s = $sheets[$i - 1]
        $state = if ($s.Hidden) { ' state="hidden"' } else { "" }
        $wb += "<sheet name=""$(esc $s.Name)"" sheetId=""$i""$state r:id=""rId$i""/>"
        $rels += "<Relationship Id=""rId$i"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"" Target=""worksheets/sheet$i.xml""/>"
        add "xl/worksheets/sheet$i.xml" ($head + '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + $s.Xml + '</worksheet>')
    }
    $wb += '</sheets>' + $calcPr + '</workbook>'
    $rels += "<Relationship Id=""rId99"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"" Target=""styles.xml""/></Relationships>"
    add "xl/workbook.xml" $wb
    add "xl/_rels/workbook.xml.rels" $rels
    $st = $head + '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    if ($customFormats.Count -gt 0) {
        $st += "<numFmts count=""$($customFormats.Count)"">"
        for ($i = 0; $i -lt $customFormats.Count; $i++) { $st += "<numFmt numFmtId=""$(164 + $i)"" formatCode=""$(esc $customFormats[$i])""/>" }
        $st += '</numFmts>'
    }
    $st += '<fonts count="1"><font><sz val="11"/><name val="游ゴシック"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    $st += "<cellXfs count=""$($xfNumFmtIds.Count + 1)""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>"
    foreach ($id in $xfNumFmtIds) { $st += "<xf numFmtId=""$id"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" }
    $st += '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' + $dxfXml + '</styleSheet>'
    add "xl/styles.xml" $st
    $zip.Dispose(); $fs.Dispose()
}

# --- 書式の一覧 ---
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

$formatsList = New-Object System.Collections.Generic.List[string]
$xfIds = New-Object System.Collections.Generic.List[int]
$labels = New-Object System.Collections.Generic.List[string]
foreach ($id in $builtinIds) { $xfIds.Add($id); $labels.Add("builtin:$id") }
for ($i = 0; $i -lt $custom.Count; $i++) { $xfIds.Add(164 + $i); $labels.Add($custom[$i]) }

function matrixSheet($values, [bool]$isText) {
    $x = '<cols><col min="1" max="1" width="40" customWidth="1"/><col min="2" max="60" width="60" customWidth="1"/></cols><sheetData>'
    # 1 行目: 見出し（書式の名前は A 列、値の生の文字は 1 行目）
    $x += '<row r="1"><c r="A1" t="inlineStr"><is><t>format</t></is></c>'
    for ($j = 0; $j -lt $values.Count; $j++) { $x += "<c r=""$(colName ($j + 2))1"" t=""inlineStr""><is><t xml:space=""preserve"">$(esc $values[$j])</t></is></c>" }
    $x += '</row>'
    for ($i = 0; $i -lt $labels.Count; $i++) {
        $r = $i + 2
        $x += "<row r=""$r""><c r=""A$r"" t=""inlineStr""><is><t>$(esc $labels[$i])</t></is></c>"
        for ($j = 0; $j -lt $values.Count; $j++) {
            $ref = "$(colName ($j + 2))$r"
            if ($isText) { $x += "<c r=""$ref"" s=""$($i + 1)"" t=""inlineStr""><is><t xml:space=""preserve"">$(esc $values[$j])</t></is></c>" }
            else { $x += "<c r=""$ref"" s=""$($i + 1)""><v>$($values[$j])</v></c>" }
        }
        $x += '</row>'
    }
    return $x + '</sheetData>'
}

writeBook (Join-Path $Out "matrix_number.xlsx") @(@{ Name = "数値"; Xml = (matrixSheet $numbers $false) }) $custom $xfIds.ToArray()
writeBook (Join-Path $Out "matrix_number_1904.xlsx") @(@{ Name = "数値1904"; Xml = (matrixSheet $numbers $false) }) $custom $xfIds.ToArray() $true
writeBook (Join-Path $Out "matrix_text.xlsx") @(@{ Name = "文字"; Xml = (matrixSheet $texts $true) }) $custom $xfIds.ToArray()

# --- テキスト保存の規則を見る ---
function cellStr([string]$ref, [string]$text) { return "<c r=""$ref"" t=""inlineStr""><is><t xml:space=""preserve"">$(esc $text)</t></is></c>" }
$layout = '<sheetData>'
$cases = @(
    "カンマ,入り", 'ダブル"クォート', '"先頭がクォート', "セミコロン;入り", "改行`n入り", " 先頭の空白", "末尾の空白 ", "タブ_x0009_記号", "CR_x000D_記号", "全角，カンマ", "=式に見える", "'先頭のアポストロフィ"
)
$r = 1
foreach ($c in $cases) { $layout += "<row r=""$r"">" + (cellStr "A$r" $c) + (cellStr "B$r" "次") + '</row>'; $r++ }
# xml:space="preserve" の無い前後の空白
$layout += "<row r=""$r""><c r=""A$r"" t=""inlineStr""><is><t>  先頭の空白（preserve 無し）</t></is></c><c r=""B$r"" t=""inlineStr""><is><t>末尾の空白（preserve 無し）  </t></is></c></row>"; $r++
# 長い文字
$layout += "<row r=""$r"">" + (cellStr "A$r" ("あ" * 300)) + '</row>'; $r++
$layout += "<row r=""$r"">" + (cellStr "A$r" ("い" * 2000)) + '</row>'; $r++
$layout += "<row r=""$r"">" + (cellStr "A$r" ("う" * 32000)) + '</row>'; $r++
# 非表示の行（hidden）
$layout += "<row r=""$r"" hidden=""1"">" + (cellStr "A$r" "非表示の行") + '</row>'; $r++
# 非表示の列（D 列）
$layout += "<row r=""$r"">" + (cellStr "C$r" "C列") + (cellStr "D$r" "非表示の列D") + (cellStr "E$r" "E列") + '</row>'; $r++
# 結合（F:G の結合。G には値が残っている）
$layout += "<row r=""$r"">" + (cellStr "F$r" "結合の左上") + (cellStr "G$r" "結合で隠れた値") + '</row>'; $mergeRow = $r; $r++
# 真偽・エラー・数式の結果
$layout += "<row r=""$r""><c r=""A$r"" t=""b""><v>1</v></c><c r=""B$r"" t=""b""><v>0</v></c><c r=""C$r"" t=""e""><v>#DIV/0!</v></c><c r=""D$r"" t=""e""><v>#N/A</v></c></row>"; $r++
$layout += "<row r=""$r""><c r=""A$r""><f>1+1</f><v>2</v></c><c r=""B$r"" t=""str""><f>""a""&amp;""b""</f><v>ab</v></c><c r=""C$r""><f>3*3</f></c><c r=""D$r""><f>TODAY()</f><v>1</v></c></row>"; $r++
# 狭い列（H 列は幅 2）に日付と長い数
$layout += "<row r=""$r""><c r=""H$r"" s=""1""><v>45658</v></c><c r=""I$r""><v>1234567.891</v></c><c r=""J$r""><v>0.333333333333333</v></c></row>"; $r++
$layout += '</sheetData>'
$layoutXml = '<cols><col min="4" max="4" width="9" hidden="1"/><col min="8" max="8" width="2" customWidth="1"/><col min="9" max="10" width="4" customWidth="1"/></cols>' + $layout + "<mergeCells count=""1""><mergeCell ref=""F${mergeRow}:G${mergeRow}""/></mergeCells>"
# 書式の xf 1 = yyyy/m/d（組み込みの 14）
$zeroXml = '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><v>0</v></c><c r="B1"><v>1</v></c><c r="C1" s="1"><v>0</v></c></row></sheetData>'
$formulaXml = '<sheetViews><sheetView showFormulas="1" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><v>5</v></c></row></sheetData>'
$filterXml = '<sheetData><row r="1">' + (cellStr "A1" "見出し") + '</row><row r="2">' + (cellStr "A2" "見える") + '</row><row r="3" hidden="1">' + (cellStr "A3" "フィルタで隠れた") + '</row></sheetData><autoFilter ref="A1:A3"><filterColumn colId="0"><filters><filter val="見える"/></filters></filterColumn></autoFilter>'
$outlineXml = '<sheetData><row r="1">' + (cellStr "A1" "親") + '</row><row r="2" outlineLevel="1" hidden="1">' + (cellStr "A2" "畳んだ子") + '</row><row r="3" collapsed="1">' + (cellStr "A3" "次") + '</row></sheetData>'
writeBook (Join-Path $Out "probe_layout.xlsx") @(
    @{ Name = "規則"; Xml = $layoutXml }, @{ Name = "ゼロ非表示"; Xml = $zeroXml }, @{ Name = "数式表示"; Xml = $formulaXml },
    @{ Name = "フィルタ"; Xml = $filterXml }, @{ Name = "アウトライン"; Xml = $outlineXml }, @{ Name = "隠しシート"; Xml = '<sheetData><row r="1">' + (cellStr "A1" "隠し") + '</row></sheetData>'; Hidden = $true }
) @() @(14)
# --- 数式のキャッシュ値と再計算 ---
# A: 正しいキャッシュ値 / B: わざと違うキャッシュ値（1+1 に 5）/ C: 揮発性（NOW）/ D: 他シート参照
function calcSheet() {
    return '<sheetData><row r="1"><c r="A1"><f>1+1</f><v>2</v></c><c r="B1"><f>1+1</f><v>5</v></c><c r="C1"><f>RAND()</f><v>0.5</v></c><c r="D1" t="str"><f>"x"&amp;"y"</f><v>違う文字</v></c></row></sheetData>'
}
writeBook (Join-Path $Out "calc_none.xlsx") @(@{ Name = "計算"; Xml = (calcSheet) }) @() @()
writeBook (Join-Path $Out "calc_excel.xlsx") @(@{ Name = "計算"; Xml = (calcSheet) }) @() @() $false "" '<calcPr calcId="191029"/>'
writeBook (Join-Path $Out "calc_fullload.xlsx") @(@{ Name = "計算"; Xml = (calcSheet) }) @() @() $false "" '<calcPr calcId="191029" fullCalcOnLoad="1"/>'
writeBook (Join-Path $Out "calc_old.xlsx") @(@{ Name = "計算"; Xml = (calcSheet) }) @() @() $false "" '<calcPr calcId="124519"/>'
writeBook (Join-Path $Out "calc_manual.xlsx") @(@{ Name = "計算"; Xml = (calcSheet) }) @() @() $false "" '<calcPr calcId="191029" calcMode="manual"/>'

# --- 条件付き書式で表示形式が変わるセル（dxf の numFmt）---
$dxf = '<dxfs count="1"><dxf><numFmt numFmtId="200" formatCode="&quot;条件&quot;0.000"/></dxf></dxfs>'
$cfXml = '<sheetData><row r="1"><c r="A1"><v>5</v></c><c r="B1"><v>50</v></c></row></sheetData><conditionalFormatting sqref="A1:B1"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>'
writeBook (Join-Path $Out "cond_format.xlsx") @(@{ Name = "条件付き"; Xml = $cfXml }) @() @() $false $dxf

# --- 数値の丸めの境目（乱数）---
$rand = New-Object System.Random 20261129
$vals = New-Object System.Collections.Generic.List[string]
foreach ($e in -12..15) { for ($k = 0; $k -lt 12; $k++) { $m = $rand.NextDouble() * 9 + 1; if ($rand.Next(2) -eq 0) { $m = -$m }; $vals.Add(($m * [math]::Pow(10, $e)).ToString("R", $inv)) } }
foreach ($x in @("0.1", "0.2", "0.3", "1.005", "2.675", "1.0000000000000002", "0.30000000000000004", "123456789012345", "1234567890123456", "12345678901234567", "99999999999", "999999999999", "0.0000000001", "9.99999999999E-10", "1E+100", "-1E-300", "0.5", "1.5", "2.5", "0.045", "0.055", "1234.5", "1234.45", "1.23456789012E+19",
    "78738176780165.25", "-78738176780165.25", "78738176780165.75", "1234567890123.125", "1234567890123.375", "1234567890123.625", "1234567890123.875",
    "12345678901234.5", "12345678901235.5", "-12345678901234.5", "123456789012345.5", "0.12345678901234500", "0.12345678901234550", "4503599627370497", "9007199254740993")) { $vals.Add($x) }
$precFormats = @("General", "0", "0.00", "#,##0.0000000000", "0.00E+00", "0.000%", "# ?/?", "yyyy/mm/dd hh:mm:ss", "[h]:mm:ss.000")
$px = '<cols><col min="1" max="20" width="60" customWidth="1"/></cols><sheetData>'
for ($i = 0; $i -lt $vals.Count; $i++) {
    $r = $i + 1
    $px += "<row r=""$r"">"
    for ($j = 0; $j -lt $precFormats.Count; $j++) { $px += "<c r=""$(colName ($j + 1))$r"" s=""$($j + 1)""><v>$($vals[$i])</v></c>" }
    $px += '</row>'
}
$px += '</sheetData>'
$pIds = @(0) + @(1..($precFormats.Count - 1) | ForEach-Object { 163 + $_ })
writeBook (Join-Path $Out "precision.xlsx") @(@{ Name = "丸め"; Xml = $px }) @($precFormats | Select-Object -Skip 1) $pIds
Write-Output "作成: $Out"
