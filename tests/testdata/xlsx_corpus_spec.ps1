# .xlsx の合成の試験ブックの山の仕様の表（make_xlsx_corpus.ps1 が dot-source する）。軸と値の一覧と、どのブックがどの値を持つかは
# docs\design\testing\xlsx-corpus.md。ブックの期待（read = C# の読み手が読んで Excel の答えと同じ字 / reroute: <理由> = 読まずに Excel に回す）は、
# ここに書いたものが manifest.tsv に写り、テストが確かめる。
#
# 書式の決まり:
#   - C# が読む見込みの書式は、書式 × 値の表のブック（nf_*）にまとめる。1 つの書式が読めないとブック全部が Excel に回るので、
#     回す見込みの書式・値（unsupported-format の部品）は、理由ごとの小さいブック（rr_*・nf_locale_*）に分ける。
#   - 書式コードは Excel が受け付ける形だけ（受け付けない形は開くときに直されてしまい、答えにならない）。
#   - 乱数は種を決めたもの（同じ仕様なら同じブック）。

. "$PSScriptRoot\xlsx_corpus_excel_spec.ps1"
$corpusSeed = 20261210

# ---------------------------------------------------------------- 値

function getSerial([int]$y, [int]$m, [int]$d) {
    # 1900 年起点のシリアル値（1900 年 3 月 1 日より後。OLE の日付と同じ）
    return [string][int][DateTime]::new($y, $m, $d).ToOADate()
}

# 数値の書式に流す値: 0 と -0・よくある値・15〜17 桁・とても小さい値と大きい値・丸めの境目・負の値
$poolNum = @('0', '-0', '1', '-1', '0.5', '-0.5', '7', '10', '100', '1000', '12345', '1234.5678', '-1234.5678', '0.1', '0.3', '3.14159265358979',
    '1E-05', '0.000123456', '123456789012', '1234567.891', '123456789012345', '1234567890123456', '12345678901234567', '0.12345678901234568',
    '0.30000000000000004', '1.0000000000000002', '99999999999999.9', '1E-10', '1E-100', '1E-300', '2.2250738585072014E-308',
    '1E+15', '1E+16', '1E+100', '1E+300', '-1E+300',
    '1.5', '2.5', '-2.5', '0.05', '0.15', '0.25', '0.005', '0.015', '0.025', '2.675', '1.005', '9.995', '99.995', '0.045', '1234.5', '1234.45',
    '999999.5', '0.9999999', '-0.0004', '-999.5')
# 日付の書式に流す値: 1900 年のうるう年の誤り（59・60・61）・上限（2958465）と超える値・負の値・和暦の境目・曜日 7 日・月 12 か月
$poolDate = @('0', '1', '2', '31', '59', '60', '61', '366', '1462', '36526', '43831.999999', '44927.5', '45292.25', '45658.75', '45000.000005787', '25569', '3653',
    '2958465', '2958465.99999', '2958466', '-1', '-0.5', '0.5') +
    @((getSerial 1912 7 29), (getSerial 1912 7 30), (getSerial 1926 12 24), (getSerial 1926 12 25), (getSerial 1989 1 7), (getSerial 1989 1 8), (getSerial 2019 4 30), (getSerial 2019 5 1)) +
    @(45659..45664 | ForEach-Object { [string]$_ }) +
    @(2..12 | ForEach-Object { getSerial 2025 $_ 15 })
# 時刻の書式に流す値: 1 に近い値（24:00 への繰り上がり）・秒の小数の丸め・負の値・1 を超える値
$poolTime = @('0', '0.041666666666666664', '0.25', '0.5', '0.75', '0.999988425925926', '0.99999999', '0.9999999999', '1.000001', '1.0416666666666667',
    '100.5', '1.1574074074074073E-05', '5.787037037037037E-06', '5.6712962962962962E-06', '0.123456789', '2.75', '0.00069444444444444447', '1E-07',
    '0.00069443287037037033', '1000.25', '-0.5', '-0.0086', '45658.999994213', '0.3333333333333333', '0.6666666666666666')
$poolElapsed = $poolTime + @('12345.678', '1E+10', '-1', '2958465.5', '36.5')
# 文字の書式に流す値（t: は文字・b: は真偽・e: はエラー。ほかは数値）
$poolText = @('t:abc', 't:123', 't:', 't: 前後 ', 't:全角ＡＢＣ', 't:-1', 't:TRUE', 't:1E5', 't:a"b', 't:x,y', 't:@', "t:改行`nあり", 'b:1', 'b:0', '0', '1.5', '-1', '1234.5678', '45658.75', 'e:#N/A')
# 分数の書式に流す値（大きい値は分子があふれるので、整数の部分のある書式だけ）
$poolFraction = @('0', '0.25', '0.5', '0.75', '0.3333333333333333', '0.6666666666666666', '0.1', '0.2', '0.125', '0.0625', '3.14159265358979', '1.5', '-1.5', '2.25',
    '10.2', '123.456', '1234.5678', '-1234.5678', '0.001', '0.999', '1E-05', '7.5', '99.99', '1000.25', '29124.09', '0.14285714285714285', '2.718281828459045', '0.0001', '-0.5', '12345.6789')

# ---------------------------------------------------------------- 書式

function getBuiltinIds { return @(0..22) + @(27..58) }
function getUnknownBuiltinIds { return @(23..26) + @(59..163) }

function getNumericGrammarCodes {
    # 数値の書式の文法から、種を決めて書式を作る: [色][接頭の文字] 整数の部分 小数の部分 [千単位の ,][%] [接尾の文字] を 1〜4 区切り
    param ([int]$count, [int]$seed)
    $rng = New-Object System.Random $seed
    $ints = @('0', '#', '?', '00', '000', '##0', '#,##0', '#,###', '0,000', '#0', '??0', '#,##0', '0', '#,##0')
    $decs = @('', '', '.0', '.00', '.000', '.0000', '.##', '.0#', '.??', '.0?', '.000000000000000', '.', '.00')
    $scales = @('', '', '', '', '', '', ',', ',,')
    $pcts = @('', '', '', '', '', '', '', '%')
    $affixes = @('', '', '', '', '', '', '"円"', '" kg"', '\A', '"¥"', '\$', '$', '-', '+', '(', ')', '"$"', '€', '£', '¥', ' ', '_)', '_(', '_-', '_ ',
        '[$¥-411]', '[$$-409]', '[$€-407]', '[$£-809]', '[$₩-412]', '[$¥-804]', '[$€-40C]', '[$NT$-404]', '"約"', '\ ', '"("', '"▲"', '"△"')
    $fills = @('* ', '*-', '**', '*.')
    $colors = @('', '', '', '', '', '', '[Red]', '[Blue]', '[Color10]', '[Green]', '[Magenta]')
    $zeros = @('0', '"-"', '"ゼロ"', '', '0.0', '"−"')
    $texts = @('@', '"T:"@', '@" 様"', '"["@"]"')
    $codes = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    $guard = 0
    while ($codes.Count -lt $count -and $guard++ -lt $count * 20) {
        $section = {
            param ([bool]$negative)
            $prefix = $affixes[$rng.Next($affixes.Count)]
            $suffix = $affixes[$rng.Next($affixes.Count)]
            if ($negative -and $rng.Next(2) -eq 0) { $prefix = @('-', '\-', '"▲"', '(', '"△"')[$rng.Next(5)] }
            # 1 つの区切りに [$…] は 1 つだけ（2 つあると Excel が開かない）
            if ($prefix.StartsWith('[$') -and $suffix.StartsWith('[$')) { $suffix = '"円"' }
            $fill = if ($rng.Next(10) -eq 0) { $fills[$rng.Next($fills.Count)] } else { "" }
            $body = $ints[$rng.Next($ints.Count)] + $decs[$rng.Next($decs.Count)] + $scales[$rng.Next($scales.Count)] + $pcts[$rng.Next($pcts.Count)]
            if ($fill -and $rng.Next(2) -eq 0) { return $colors[$rng.Next($colors.Count)] + $prefix + $fill + $body + $suffix }
            return $colors[$rng.Next($colors.Count)] + $prefix + $body + $fill + $suffix
        }
        $n = @(1, 1, 1, 1, 2, 2, 2, 3, 3, 4)[$rng.Next(10)]
        $parts = @(& $section $false)
        if ($n -ge 2) { $parts += & $section $true }
        if ($n -ge 3) { $parts += $zeros[$rng.Next($zeros.Count)] }
        if ($n -ge 4) { $parts += $texts[$rng.Next($texts.Count)] }
        $code = $parts -join ";"
        if ($seen.ContainsKey($code)) { continue }
        $seen[$code] = $true
        $codes.Add($code)
    }
    return $codes.ToArray()
}

function getExponentCodes {
    return @('0.00E+00', '0E+0', '##0.0E+0', '0.0E-0', '0.000E-00', '00.00E+000', '#.##E+00', '0.0##E+0', '#E+0', '0.00e+00', '0.00e-00', '0.00E+0000',
        '000.0E+00', '#,##0.00E+00', '0.00E+00;-0.00E+00', '[Red]0.0E+0', '0.00E+00"x"', '"a"0E+0', '##0.00E-0', '?.??E+00', '0E-00', '0.E+00', '#0.0E+0',
        '0.00E+00;[Red]-0.00E+00', '##0E+0', '###.##E+00', '0.000000E+00', '0.00E+00;(0.00E+00);"zero"')
}

function getFractionCodes {
    return @('# ?/?', '# ??/??', '# ???/???', '?/?', '??/??', '???/???', '# ?/2', '# ?/4', '# ?/8', '# ??/16', '# ?/10', '# ??/100', '# ?/3', '0 ?/?',
        '#,##0 ?/?', '# #/#', '# ?/?;-# ?/?', '[Red]# ?/?', '# ?/? "kg"', '"約"# ?/?', '# ????/????', '# ??/32', '#" "?/?', '0 ??/??', '# ?/?;(# ?/?)',
        '?/2', '?/4', '?/8', '??/16', '???/100')
}

function getPercentScaleCodes {
    return @('0%', '0.0%', '0.00%', '#,##0%', '%0', '0.0%;-0.0%', '0%;[Red]-0%', '0.00%_)', '0,', '0.0,', '#,##0,', '#,##0,,', '#,##0,,,', '#,##0.0,,"M"',
        '0.0,"千"', '#,##0.00,', '0,"K"', '#,##0,;-#,##0,', '0‰', '0.00 "‰"', '#,##0.0%', '0%"増"', '#,##0.000,,')
}

function getConditionCodes {
    # 条件の無い区切りが 2 つ以上ある形（[=-1]"マイナス一";0;0）は回す見込みなので rr_condrest
    return @('[>=100]"多";[<0]"負";"少"', '[<1]0.00;0', '[>1000000]0.0,,"M";[>1000]0.0,"K";0', '[<=-1]"小";[>=1]"大";0.0', '[=1]"一";0',
        '[>0]"正";[<0]0;"零"', '[<0]0;0', '[Red][<=100]0;[Blue][>100]0', '[<>0]0;"ゼロ"', '[>=0.5]0%;0.0%', '[>5]"high";[<-5]"low";0',
        '[>=1000]0.0E+0;0', '[<0.001]0.000E+0;0.000', '[=0]"ゼロ";0', '[>=100][Red]0;0', '[Red][>=100]0;[Blue]0', '[>=1E3]#,##0;0.00',
        '[<=0]"以下";"超"', '[>-1]0.0;[Red]-0', '[>100]"大";[>10]"中";"小"', '[<-100]"<";[>100]">";"="')
}

function getColorCodes {
    return @('[Red]0', '[Blue]0;[Red]-0', '[Color10]0.00', '[RED]0', '[red]0', '[Magenta]0', '[Black]0', '[White]0', '[Cyan]0', '[Green]0', '[Yellow]0',
        '[Color1]0', '[Color56]0', '[Blue]0;[Red]-0;[Green]0;[Magenta]@', '[Color 3]#,##0', '[Red]#,##0.00;[Blue]-#,##0.00', '[Color15]0%', '[Green]General')
}

function getCurrencyCodes {
    return @('[$¥-411]#,##0', '[$$-409]#,##0.00', '[$€-407]#,##0.00', '[$€-40C]#,##0.00', '#,##0.00 [$€-40C]', '[$£-809]#,##0.00', '[$₩-412]#,##0',
        '[$¥-804]#,##0.00', '[$NT$-404]#,##0', '[$-411]#,##0', '[$-409]#,##0', '[$USD] #,##0.00', '[$€-1]#,##0.00', '"¥"#,##0;"¥"\-#,##0', '¥#,##0;¥\-#,##0',
        '"¥"#,##0;[Red]"¥"\-#,##0', '\$#,##0.00', '$#,##0.00_);($#,##0.00)', '_ ¥* #,##0_ ;_ ¥* \-#,##0_ ;_ ¥* "-"_ ;_ @_ ', '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
        '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', '#,##0"円"', '"￥"0', '[$￥-411]0', '#,##0" pcs"', '[$-ja-JP]#,##0')
}

function getLiteralCodes {
    return @('\A0', '0\%', '"注:"0', '0"個"', '!(0!)', '0.0 "℃"', '\-0', '0\ 0', '\"0\"', '"a;b"0', '0\;0', '"[Red]"0', '0"%"', '"%"0', '0\,0', '0"E+"0',
        '# "#"', '0 "?"', '"0"0', '0_W', '_W0', '0_)', '_(0_)', '0*x', '*x0', '0* ', '** 0', '"\"0', '0"\"', '"文字"', '"文字";"負"', '0" 円"', '0.00"%"', '"("0")"',
        '0"年"', '"ID-"0000', '000-0000', '00000', '0000.00', '"No."000', '#,##0" 件"', '0\.0', '0.0\.0', '0\/0', '"/"0', '0" / "0', '0"(税込)"', '[$-411]0"円"',
        '"a""b"0', '0 "x" 0', '\\0')
}

function getGeneralCodes {
    return @('General', 'general', 'GENERAL', 'General"個"', '"約"General', 'General;-General', 'General;General;General', '[Red]General', 'General;General;General;General',
        '0;-0;0;General', 'General_)', '"("General")"', 'General\ ', '* General', 'General* ', 'General;[Red]-General', 'General;(General)', '_(General_)')
}

function getSectionCodes {
    return @('0;-0', '0;(0)', '0;-0;"zero"', '0;-0;"zero";@', ';;;', '0;;', ';-0', ';;0', ';;;@', '0;0', '0;0;0', '0.00;-0.00;0.00;"文字:"@',
        '#,##0;-#,##0;"-";@', '0;"▲"0', '0;[Red]"▲"0;"0"', '0.0;-0.0;;', '#,##0;;', ';;"ゼロ"', '0;-0;0;"T:"@', '#,##0_ ;[Red]\-#,##0\ ', '0_);[Red](0)',
        'yyyy/m/d;"負"', '0;-0;"-";"文字"', 'General;-General;"ゼロ";@')
}

function getTextCodes {
    return @('@', '@"様"', '"注: "@', '@_ ', '* @', '"["@"]"', '(@)', '@@', '[Red]@', '@*.', '*-@', '0;-0;0;@', '0;-0;0;"T:"@', ';;;@', 'General;General;General;@"x"',
        '@" "@', '"<"@">"', '@\-@', '"@"@', ';;;"固定"', '0;-0;0;', '0;@')
}

function getDbNumCodes {
    return @('[DBNum1]General', '[DBNum2]General', '[DBNum3]General', '[DBNum1]0', '[DBNum1]#,##0', '[DBNum1]0.00', '[DBNum2]0', '[DBNum2]#,##0', '[DBNum3]0',
        '[DBNum3]#,##0.00', '[DBNum1][$-411]General', '[$-411][DBNum1]General', '[DBNum1]0"円"', '[DBNum2]0.0"個"', '[DBNum3]0"人"', '[DBNum1]#,##0;[DBNum1]-#,##0',
        '[DBNum1][$-411]#,##0', '[DBNum2][$-411]0', '[DBNum3][$-411]0.0', '[DBNum1]0;"負"0')
}

function getDateCodes {
    # 日付の部品の並び（言語の指定は別に足す）
    return @('yyyy/m/d', 'yyyy/mm/dd', 'yy/m/d', 'yy-mm-dd', 'yyyy-mm-dd', 'yyyy.m.d', 'yyyy"年"m"月"d"日"', 'yyyy"年"mm"月"dd"日"', 'm/d/yyyy', 'mm/dd/yy',
        'd/m/yyyy', 'dd-mm-yyyy', 'd-mmm-yy', 'dd-mmm-yyyy', 'mmm d, yyyy', 'mmmm d, yyyy', 'd mmmm yyyy', 'mmm-yy', 'mmmm yyyy', 'yyyymmdd', 'yyyy"年"m"月"',
        'm"月"d"日"', 'm/d', 'mm/dd', 'd', 'dd', 'mmm', 'mmmm', 'mmmmm', 'yy', 'yyyy', 'y', 'yyy', 'yyyyy', 'mmmmm-yy', 'dddd', 'ddd', 'aaa', 'aaaa', 'd"日"',
        'yyyy/m/d(aaa)', 'yyyy/m/d aaaa', 'm/d(ddd)', 'dddd, mmmm d, yyyy', 'yyyy"年"m"月"d"日"(aaaa)', 'yy.mm.dd', 'yyyy\/mm\/dd', 'yyyy/m/d;@', '(aaa)', 'mm"月"', 'dd"日"(ddd)')
}

function getTimeCodes {
    return @('h:mm', 'hh:mm', 'h:mm:ss', 'hh:mm:ss', 'h"時"mm"分"', 'h"時"mm"分"ss"秒"', 'h:mm AM/PM', 'hh:mm AM/PM', 'h:mm:ss AM/PM', 'h:mm am/pm', 'h:mm A/P',
        'h:mm a/p', 'AM/PM h:mm', 'AM/PM h"時"mm"分"', 'h AM/PM', 'mm:ss', 'm:ss', 'ss', 's', 'h', 'hh', 'mm:ss.0', 'ss.00', 'h:mm:ss.000', 'hh:mm:ss.00', 'h:m', 'm:s',
        'h:mm:ss;@', 'yyyy/m/d h:mm', 'yyyy-mm-dd hh:mm:ss', 'm/d/yy h:mm AM/PM', 'yyyy/m/d h:mm:ss.000', 'yyyy"年"m"月"d"日" h"時"mm"分"', 'd-mmm-yy hh:mm',
        'yyyy/mm/dd hh:mm:ss.0', 'mmm d h:mm AM/PM', 'hh:mm:ss A/P')
}

function getElapsedCodes {
    return @('[h]', '[hh]', '[m]', '[mm]', '[s]', '[ss]', '[h]:mm', '[h]:mm:ss', '[hh]:mm:ss', '[m]:ss', '[mm]:ss', '[mm]:ss.0', '[ss].00', '[s].000', '[h]:mm:ss.0',
        '[h]"時間"mm"分"', '[h]:mm:ss;@', '[hhh]', '[h] "h"', '[h]:mm;[Red]-[h]:mm', '[mmm]:ss', '[sss]', '[h]:mm:ss.00')
}

function getEraCodes {
    return @('ggge"年"m"月"d"日"', 'gge"年"m"月"d"日"', 'ge.m.d', 'gggee"年"mm"月"dd"日"', 'g e/m/d', 'ee"年"', 'e"年"', 'ggg', 'gg', 'g', 'e', 'ee', 'r', 'rr', 'rr"年"',
        'ggge"年"', 'ge', 'ge.mm.dd', 'gggee"年"', 'e/m/d', 'ggge"年"m"月"d"日"(aaa)', 'ggge"年"m"月"d"日" h"時"mm"分"', 'gggge', 'eee')
}

# ---------------------------------------------------------------- ブックの形を作る道具

function testTextCellRerouted {
    # 文字と真偽のセルを、C# の読み手が Excel に回す見込みの書式か（"…"・\ の後・_ と * の次の字・[…] は数えない）。
    # 文字の区切りは、区切りが 4 つ以上なら 4 つ目、3 つまでなら @ のある最後の区切り。@ が最後でない区切りにある（atsection）か、
    # 文字の区切りに数の部品（0・#・?・.・%・/）がある（textpart）と回す。どちらも Excel はその書式のブックを開かない
    param ([string]$code)
    $sections = New-Object System.Collections.Generic.List[string]
    $current = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $code.Length; $i++) {
        $c = $code[$i]
        if ($c -eq '"') { $end = $code.IndexOf('"', $i + 1); if ($end -lt 0) { break }; $i = $end; [void]$current.Append('"'); continue }
        if ($c -eq '\' -or $c -eq '_' -or $c -eq '*') { $i++; [void]$current.Append(' '); continue }
        if ($c -eq '[') { $end = $code.IndexOf(']', $i + 1); if ($end -lt 0) { break }; $i = $end; continue }
        if ($c -eq ';') { $sections.Add($current.ToString()); [void]$current.Clear(); continue }
        [void]$current.Append($c)
    }
    $sections.Add($current.ToString())
    if ($sections.Count -ge 4) { return ($sections[3] -match '[0#?.%/]') }
    $atSections = @(for ($s = 0; $s -lt $sections.Count; $s++) { if ($sections[$s].Contains('@')) { $s } })
    if ($atSections.Count -eq 0) { return $false }
    if (@($atSections | Where-Object { $_ -ne $sections.Count - 1 }).Count -gt 0) { return $true }
    return ($sections[$sections.Count - 1] -match '[0#?.%/]')
}

function newFormatBook {
    # 書式 × 値の表のブックの形。$codes は書式コード（builtin:<番号> は組み込みの番号）。$exclude は scriptblock（書式・値 → 外すなら真）。
    # 外したセルは空にする（書式・値の組を回す見込みのブックに分ける）
    param ([string]$sheet, [string[]]$codes, [string[]]$values, [bool]$date1904 = $false, $exclude = $null, [int]$firstId = 164)
    $numFmts = [ordered]@{}
    $xfs = New-Object System.Collections.Generic.List[int]
    $labels = New-Object System.Collections.Generic.List[string]
    $next = $firstId
    foreach ($code in $codes) {
        if ($code -like "builtin:*") { $xfs.Add([int]$code.Substring(8)); $labels.Add($code); continue }
        $numFmts["$next"] = $code
        $xfs.Add($next)
        $labels.Add($code)
        $next++
    }
    $styles = [int[]]@(1..$codes.Count)
    $sst = New-Object System.Collections.Generic.List[string]
    $rowsCells = $null
    if ($null -ne $exclude) {
        $rowsCells = @(foreach ($code in $codes) { , @(foreach ($v in $values) { if (& $exclude $code $v) { $null } else { $v } }) })
    }
    $xml = if ($null -ne $rowsCells) { newMatrixSheetWithHoles $labels.ToArray() $styles $values $rowsCells $sst } else { newMatrixSheet $labels.ToArray() $styles $values $sst }
    return @{ Sheets = @(@{ Name = $sheet; Xml = $xml }); NumFmts = $numFmts; Xfs = $xfs.ToArray(); Date1904 = $date1904; Sst = $sst }
}

function newMatrixSheetWithHoles {
    # newMatrixSheet と同じ形（1 行目は値の名前）で、$rowsCells の $null のセルは書かない
    param ([string[]]$labels, [int[]]$styles, [string[]]$values, $rowsCells, $sst)
    $header = newMatrixSheet @() @() $values $sst
    $body = New-Object System.Text.StringBuilder
    for ($i = 0; $i -lt $labels.Count; $i++) {
        $r = $i + 2
        [void]$body.Append("<row r=""$r"">" + (newCellXml "A$r" "t:$($labels[$i])" 0 $sst))
        $cells = @($rowsCells[$i])
        for ($j = 0; $j -lt $cells.Count; $j++) {
            if ($null -eq $cells[$j]) { continue }
            [void]$body.Append((newCellXml "$(getColumnLetters ($j + 2))$r" $cells[$j] $styles[$i] $sst))
        }
        [void]$body.Append('</row>')
    }
    return $header.Replace('</sheetData>', $body.ToString() + '</sheetData>')
}

function newFormatSpec {
    # 書式 × 値の表のブックの仕様（ZIP を直に書く。期待は read、答えは save と local）
    param ([string]$name, [string]$sheet, [string[]]$codes, [string[]]$values, [string[]]$dims, [string]$note, [bool]$date1904 = $false, $exclude = $null, [string]$expect = "read")
    return @{ Name = $name; Ext = ".xlsx"; Maker = "zip"; Expect = $expect; Answers = @("save", "local"); Dims = $dims; Note = $note
        Book = (newFormatBook $sheet $codes $values $date1904 $exclude) }
}

function newSheetSpec {
    # セルを並べたシートのブックの仕様（ZIP を直に書く）。$rows は行ごとの値の並び（newCellXml の書き方。$null は空のセル）
    param ([string]$name, [hashtable]$book, [string]$expect, [string[]]$dims, [string]$note, [string[]]$answers = @("save", "local"), [string[]]$flags = @())
    return @{ Name = $name; Ext = ".xlsx"; Maker = "zip"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Book = $book }
}

function newRowsXml {
    # 行ごとの値の並び（1 行目から）を sheetData にする。値は newCellXml の書き方、"<スタイル>|<値>" でスタイルを付ける
    param ($rows, $sst)
    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append('<sheetData>')
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $r = $i + 1
        [void]$xml.Append("<row r=""$r"">")
        $cells = @($rows[$i])
        for ($j = 0; $j -lt $cells.Count; $j++) {
            if ($null -eq $cells[$j]) { continue }
            $value = [string]$cells[$j]
            $style = 0
            if ($value -match '^(\d+)\|(.*)$') { $style = [int]$Matches[1]; $value = $Matches[2] }
            [void]$xml.Append((newCellXml "$(getColumnLetters ($j + 1))$r" $value $style $sst))
        }
        [void]$xml.Append('</row>')
    }
    return $xml.Append('</sheetData>').ToString()
}

function newSimpleBook {
    # シート 1 枚・普通のセル（文字と数値）のブックの形
    param ([string]$sheetXml = "", [string]$sheet = "S")
    if (-not $sheetXml) { $sheetXml = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>普通の文字</t></is></c><c r="B1"><v>1</v></c><c r="C1"><v>2.5</v></c></row></sheetData>' }
    return @{ Sheets = @(@{ Name = $sheet; Xml = $sheetXml }) }
}

# ---------------------------------------------------------------- Excel で作るブックの道具

function newCorpusExcelBook {
    # シート 1 枚の新しいブック（シート名を決める）
    param ($app, [string]$sheet = "S")
    $wb = $app.Workbooks.Add()
    while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
    $wb.Worksheets.Item(1).Name = $sheet
    return $wb
}

function setCorpusValue {
    # セル（範囲）の Value2 に値を置く。PowerShell の COM の受け渡しは、Cells.Item で取ったセルに前に渡した値の型に引きずられて
    # 「Int32 を String にできない」で落ちることがあるので、1 つの値は IDispatch で直に呼ぶ（2 次元の配列は直に呼ぶと Excel が受け取らないので、そのまま渡す）
    param ($range, $value)
    if ($value -is [array]) { $range.Value2 = $value; return }
    [void][System.__ComObject].InvokeMember("Value2", [System.Reflection.BindingFlags]::SetProperty, $null, $range, @(, $value))
}
function setCorpusValues {
    # 左上 $cell から、行の並び（各行は値の並び）を Value2 で置く
    param ($ws, [string]$cell, $rows)
    $rowCount = $rows.Count
    $columnCount = 0
    foreach ($row in $rows) { $columnCount = [Math]::Max($columnCount, @($row).Count) }
    $array = New-Object 'object[,]' $rowCount, $columnCount
    for ($i = 0; $i -lt $rowCount; $i++) { $row = @($rows[$i]); for ($j = 0; $j -lt $row.Count; $j++) { $array[$i, $j] = $row[$j] } }
    $start = $ws.Range($cell)
    setCorpusValue $ws.Range($start, $start.Offset($rowCount - 1, $columnCount - 1)) $array
}

function getCorpusSalesRows {
    # 実務ふうの表（見出しと 8 行）
    return @(
        @('日付', '区分', '品名', '数量', '単価', '金額'),
        @(45658, '営業', 'りんご', 12, 150, 1800), @(45659, '管理', 'みかん', 5, 80.5, 402.5), @(45660, '営業', 'ぶどう', -3, 1200, -3600),
        @(45661, 'その他', 'もも', 0, 300, 0), @(45662, '営業', 'なし', 7, 210.25, 1471.75), @(45663, '管理', 'りんご', 20, 150, 3000),
        @(45664, '営業', 'かき', 1, 99999.99, 99999.99), @(45665, 'その他', 'くり', 3, 0.5, 1.5))
}

function getRoundTripBuild {
    # ZIP を直に書いたブックを Excel で開いて .xlsx に保存し直す（Excel が書く形の書式コード・スタイルにする）
    param ([string]$source)
    return {
        param ($app, $path)
        $wb = $app.Workbooks.Open($source, 0, $true)
        $wb.SaveAs($path, 51)
    }.GetNewClosure()
}

# ---------------------------------------------------------------- 合成のブック

function getZipVariantPlainXml {
    # ZIP と部品の書き方の違いのブックのシートの中身（どれも同じ普通のシート）
    return '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>ZIP の違い</t></is></c><c r="B1" s="1"><v>45658.75</v></c><c r="C1"><v>-1234.5678</v></c></row><row r="2"><c r="A2" t="s"><v>0</v></c></row></sheetData>'
}

function newZipVariantBook {
    # ZIP と部品の書き方の違いのブックの形（どれも中身は同じ普通のブック）
    return @{ Sheets = @(@{ Name = "Z"; Xml = (getZipVariantPlainXml) }); NumFmts = [ordered]@{}; Xfs = @(14); Sst = [System.Collections.Generic.List[string]]@("共有の文字") }
}

function getCorpusBuiltinSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 組み込みの番号
    $builtinValues = $poolNum + @('45658.75', '0.999988425925926', '1462', '2958465', '-1')
    # 分数の 12・13 番に 1E+28 以上の値は回す見込み（rr_fraction_large_int）なので流さない
    $builtinExclude = { param ($code, $v) ($code -eq 'builtin:12' -or $code -eq 'builtin:13') -and [Math]::Abs([double]::Parse($v, [System.Globalization.CultureInfo]::InvariantCulture)) -ge 1E+20 }
    & $add (newFormatSpec "nf_builtin" "組み込み" @(getBuiltinIds | ForEach-Object { "builtin:$_" }) $builtinValues @("nf.builtin") "C# の表にある組み込みの番号（0〜22・27〜58）× 数値と日付" $false $builtinExclude)
    & $add (newFormatSpec "nf_builtin_1904" "組み込み1904" @(getBuiltinIds | ForEach-Object { "builtin:$_" }) $builtinValues @("nf.builtin", "val.date.1904") "組み込みの番号（1904 年起点）" $true $builtinExclude)
    & $add (newFormatSpec "nf_value_edges" "端の値" @('General', '0', '0.00', '#,##0', '0%', '0.00%', '0.00E+00', 'yyyy/m/d', '@', '[DBNum1]0', '0.0E+0;-0.0E+0') @('9.99999999999999E+307', '-9.99999999999999E+307', '1E+308', '2.2250738585072014E-308', '-2.2250738585072014E-308', '1E-307') @("val.huge", "val.tiny") "Excel が持てる上限に近い値と、正規化数の下限（百分率・指数・分数で値があふれる）")
    & $add (newFormatSpec "nf_builtin_unknown" "番号だけ" @(getUnknownBuiltinIds | ForEach-Object { "builtin:$_" }) @('0', '1.5', '-1234.5678', '45658.75', '0.5', 't:abc') @("nf.builtin.unknown") `
            "書式コードの無い 23〜26・59〜163 番（東アジアの 59〜81 番を含む）" $false $null "reroute: unsupported-format: builtin:23")
    $override = newFormatBook "上書き" @('0.00', 'yyyy-mm-dd', '"文字"@', '[$-411]ggge"年"', '0.0%', 'h:mm', '#,##0', 'General', '"番号"0') @('0', '1.5', '-1234.5678', '45658.75', 't:abc') $false $null 0
    $override.NumFmts = [ordered]@{ 0 = '0.00'; 14 = 'yyyy-mm-dd'; 49 = '"文字"@'; 27 = '[$-411]ggge"年"'; 9 = '0.0%'; 20 = 'h:mm'; 3 = '#,##0'; 23 = 'General'; 100 = '"番号"0' }
    $override.Xfs = @(0, 14, 49, 27, 9, 20, 3, 23, 100)
    & $add @{ Name = "nf_builtin_override"; Ext = ".xlsx"; Maker = "zip"; Expect = "read"; Answers = @("save", "local"); Dims = @("nf.builtin.override"); Note = "組み込みの番号（0・3・9・14・20・23・27・49・100）に書式コードも書いたブック"; Book = $override }
    return $specs.ToArray()
}

function getCorpusNumberSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- ユーザー定義の書式（数値）
    $numeric = getNumericGrammarCodes 400 $corpusSeed
    for ($k = 0; $k -lt 4; $k++) {
        $part = @($numeric | Select-Object -Skip ($k * 100) -First 100)
        & $add (newFormatSpec "nf_num_$k" "数値$k" $part $poolNum @("nf.num.grammar", "nf.sections", "nf.color", "nf.literal", "nf.scale", "nf.percent", "nf.fill", "nf.pad") "数値の書式の文法から作った書式（種 $corpusSeed の $($k * 100)〜$($k * 100 + 99) 番目）× 数値")
    }
    & $add (newFormatSpec "nf_exponent" "指数" (getExponentCodes) $poolNum @("nf.exponent") "指数（E+・E-・e+・e-、仮数と指数の桁）")
    $fractionExclude = { param ($code, $v) $x = [double]::Parse($v, [System.Globalization.CultureInfo]::InvariantCulture); ($code -notmatch '^[^/]*[#0?]\s' -and [Math]::Abs($x) -ge 1000) }
    & $add (newFormatSpec "nf_fraction" "分数" (getFractionCodes) $poolFraction @("nf.fraction") "分数（?/?・??/??・#/8・/100 など。整数の部分の無い書式に大きい値は流さない）" $false $fractionExclude)
    & $add (newFormatSpec "nf_percent_scale" "百分率" (getPercentScaleCodes) $poolNum @("nf.percent", "nf.scale", "nf.permille") "%・‰・千単位で割る ,")
    & $add (newFormatSpec "nf_condition" "条件" (getConditionCodes) $poolNum @("nf.condition") "条件つきの区切り（[>=100] など。どの条件にも合わない値は rr_condnone）")
    & $add (newFormatSpec "nf_color" "色" (getColorCodes) $poolNum @("nf.color") "色（[Red]・[Color10]・大文字と小文字）")
    & $add (newFormatSpec "nf_currency" "通貨" (getCurrencyCodes) $poolNum @("nf.currency", "nf.locale.num") "通貨の記号と言語の指定（数値の区切りの [$-xxx] は字に効かない）・会計")
    & $add (newFormatSpec "nf_literal" "リテラル" (getLiteralCodes) $poolNum @("nf.literal", "nf.escape", "nf.pad", "nf.fill") "\ の文字・引用符の文字・_x の空白・*x の埋め")
    & $add (newFormatSpec "nf_general" "標準" (getGeneralCodes) $poolNum @("nf.general") "General（大文字と小文字・文字を付けたもの・区切り）")
    & $add (newFormatSpec "nf_sections" "区切り" (getSectionCodes) ($poolNum + @('t:abc', 'b:1')) @("nf.sections") "1〜4 区切り（空の区切り・文字の区切り。C# が回す見込みの書式の文字と真偽は外す）" $false { param ($code, $v) $v -match '^(t|b):' -and (testTextCellRerouted $code) })
    & $add (newFormatSpec "nf_text" "文字" (getTextCodes) $poolText @("nf.text", "val.bool", "val.error") "文字の区切り（@）× 文字・数値・真偽・エラー（3 つまでの区切りの最後の @ も文字の区切り。C# が回す見込みの書式の文字と真偽は外し、rr_textpart と reroute\at_not_last で確かめる）" $false { param ($code, $v) $v -match '^(t|b):' -and (testTextCellRerouted $code) })
    # 標準（General）のとても小さい値（桁を並べると 255 文字を超え、Excel は指数の形にする）は回す見込みなので rr_dbnum_general_tiny
    $dbnumExclude = { param ($code, $v) $x = [Math]::Abs([double]::Parse($v, [System.Globalization.CultureInfo]::InvariantCulture)); $x -ge 1E+16 -or ($code -match 'General' -and $x -ne 0 -and $x -lt 1E-200) }
    & $add (newFormatSpec "nf_dbnum" "漢数字" (getDbNumCodes) $poolNum @("nf.dbnum") "[DBNum1]〜[DBNum3] の数値（1 京以上は nf_dbnum_large、標準のとても小さい値は rr_dbnum_general_tiny）" $false $dbnumExclude)
    & $add (newFormatSpec "nf_dbnum_general_small" "漢数字の小さい値" @('[DBNum1]General', '[DBNum2]General', '[DBNum3]General') @('1E-100', '1E-200', '1.23E-250', '1E-253', '-1E-100', '0.000123456') @("nf.dbnum.small") "[DBNum1]〜[DBNum3] の標準の小さい値（桁を並べた字が 255 文字まで。1E-253 は 255 文字ちょうど）")
    & $add (newFormatSpec "rr_dbnum_general_tiny" "漢数字のとても小さい値" @('[DBNum1]General', '[DBNum2]General', '[DBNum3]General') @('1E-300', '2.2250738585072014E-308', '1E-254', '-1E-300') @("nf.dbnum.small") "[DBNum1]〜[DBNum3] の標準のとても小さい値（桁を並べると 255 文字を超え、Excel は指数の形にする）" $false $null "reroute: unsupported-format: dbnumexp")
    return $specs.ToArray()
}

function getCorpusDateTimeSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 日付・時刻（1900 年起点と 1904 年起点）
    $dates = @(getDateCodes)
    foreach ($system in @(@{ Suffix = ""; D1904 = $false; Dim = "val.date.1900" }, @{ Suffix = "1904"; D1904 = $true; Dim = "val.date.1904" })) {
        foreach ($locale in @(@{ Tag = ""; Name = "none" }, @{ Tag = '[$-411]'; Name = "411" }, @{ Tag = '[$-409]'; Name = "409" })) {
            $codes = @($dates | ForEach-Object { $locale.Tag + $_ })
            & $add (newFormatSpec "nf_date_$($locale.Name)$($system.Suffix)" "日付$($locale.Name)" $codes $poolDate @("nf.date", "nf.locale.$($locale.Name)", $system.Dim) "日付の部品（y・m・d・aaa・ddd の並び）× 日付の値（言語 $($locale.Name)）" $system.D1904)
        }
        $times = @(getTimeCodes)
        $timeCodes = @($times) + @($times | Where-Object { $_ -match 'AM/PM|A/P|am/pm|a/p' } | ForEach-Object { '[$-411]' + $_ }) + @($times | Where-Object { $_ -match 'AM/PM|A/P' } | ForEach-Object { '[$-409]' + $_ })
        & $add (newFormatSpec "nf_time$($system.Suffix)" "時刻" $timeCodes ($poolTime + @('45658.75', '36526.5')) @("nf.time", "nf.ampm", "nf.subsecond", $system.Dim) "時刻（h・m・s・AM/PM・A/P・午前/午後・秒の小数）" $system.D1904)
        & $add (newFormatSpec "nf_elapsed$($system.Suffix)" "経過時間" (getElapsedCodes) $poolElapsed @("nf.elapsed", $system.Dim) "経過時間（[h]・[m]・[s]・秒の小数・負の値）" $system.D1904)
        $eras = @(getEraCodes)
        $eraCodes = @($eras) + @($eras | Select-Object -First 8 | ForEach-Object { '[$-411]' + $_ })
        & $add (newFormatSpec "nf_era$($system.Suffix)" "和暦" $eraCodes $poolDate @("nf.era", $system.Dim) "和暦（g・gg・ggg・e・ee・r・rr）" $system.D1904)
    }
    & $add (newFormatSpec "nf_dbnum_date" "漢数字の日付" @('[DBNum3]yyyy/m/d', '[DBNum3]h:mm', '[DBNum3]ggge"年"m"月"d"日"', '[DBNum3][$-411]ge.m.d', '[DBNum3]yyyy"年"m"月"d"日"', '[DBNum3]m"月"d"日"(aaa)') $poolDate @("nf.dbnum.date3") "[DBNum3] の日付・時刻")
    return $specs.ToArray()
}

function getCorpusLocaleSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 言語の指定（日付の区切りは 411・409 だけを C# が読む。ほかは言語ごとに 1 冊）
    $localeCodes = @('yyyy/m/d', 'mmmm d, yyyy', 'dddd', 'ddd', 'mmm', 'h:mm AM/PM', 'ggge"年"m"月"d"日"', 'yyyy"年"m"月"d"日"')
    $localeValues = @('45658.75', '45700', '45800.5', '45901', '1', '60', '32516', '43586', '0.25', '2958465')
    foreach ($tag in @('804', '404', '412', '407', '40C', '809', 'ja-JP', 'en-US', 'ja-JP-x-gannen', '1010409', '2000000', '1000000', '1060401', 'D07041E', 'x-sysdate', '41E')) {
        $safe = $tag.Replace("-", "_").Replace(",", "_").ToLowerInvariant()
        $codes = @($localeCodes | ForEach-Object { "[`$-$tag]$_" })
        $spec = newFormatSpec "nf_locale_$safe" "言語$safe" $codes $localeValues @("nf.locale.$($tag.ToLowerInvariant())") "日付の区切りの言語の指定 [`$-$tag]" $false $null "reroute: unsupported-format: locale:$($tag.ToUpperInvariant())"
        # ヒジュラ暦・仏暦の暦の指定とタイ語の名前は、Local:=True のテキスト保存（西暦・英語の名前）と画面の表示（その暦・タイ語）が違うので、
        # Range.Find の確かめをしない（findmiss の *）
        if (@('1060401', 'D07041E', '41E') -contains $tag) { $spec.FindMiss = @('*') }
        & $add $spec
    }
    # 数値の区切りの言語の指定は字に効かない。数字の形を変える指定（LCID の上の 1 バイトが 2 以上）と、システムの日付・時刻の指定は回す見込み
    $numeralValues = @('0', '12345', '-1234.5678', '0.5')
    & $add (newFormatSpec "nf_numeral" "数字の形" @('[$-1000000]0.00', '[$-1010409]0', '[$-ja-JP]0', '[$-en-US]#,##0.00') $numeralValues @("nf.locale.numeral") "数値の区切りの言語の指定で、字に効かないもの（[$-1000000]・[$-1010409]・[$-ja-JP]・[$-en-US]）")
    & $add (newFormatSpec "rr_numeral_shape" "数字の形を変える" @('[$-2000000]0', '[$-2010000]0', '[$-3000000]0', '[$-D07041E]#,##0') $numeralValues @("nf.locale.numeral.shape") "数字の形を変える言語の指定（[$-2000000] はアラビア・インドの数字）" $false $null "reroute: unsupported-format: locale:2000000")
    & $add (newFormatSpec "rr_sysdate_number" "数のシステムの日付" @('[$-x-sysdate]0', '[$-x-systime]0') $numeralValues @("nf.locale.numeral.system") "数値の区切りのシステムの日付・時刻の指定（数を長い日付・時刻で出す）" $false $null "reroute: unsupported-format: locale:X-SYSDATE")
    return $specs.ToArray()
}

function getCorpusRerouteSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 回す見込みの書式（理由ごとに 1 冊。Excel の答えも作る）
    $rr = @(
        @{ Name = "rr_condnone"; Codes = @('[>100]0;[<-100]0'); Values = @('5', '0', '-5'); Reason = "condnone"; Note = "条件つきの 2 区切りで、どちらの条件にも合わない値" }
        @{ Name = "rr_fraction_zero_num"; Codes = @('# 0/4'); Values = @('1.25'); Reason = "fractionzero"; Note = "分子の桁に 0 のある分数" }
        @{ Name = "rr_calendar_b1"; Codes = @('B1yyyy/mm/dd'); Values = @('45000'); Reason = "calendar"; Note = "暦の指定 B1" }
        @{ Name = "rr_dbnum2_date"; Codes = @('[DBNum2]yyyy"年"m"月"d"日"'); Values = @('45658'); Reason = "dbnumdate"; Note = "[DBNum2] の日付" }
        @{ Name = "rr_fraction_large_int"; Codes = @('# ?/?'); Values = @('1E+28'); Reason = "fractionlarge"; Note = "整数の部分が大きい分数" }
    )
    & $add (newFormatSpec "nf_dbnum_large" "大きい漢数字" @('[DBNum1]0', '[DBNum2]#,##0', '[DBNum3]0', '[DBNum1]0.00') @('1E+16', '1E+20', '12345678901234567', '-1E+17', '1E+15') @("nf.dbnum.large") "1 京以上の漢数字（0・#,##0 の書式は位取りでなく桁を並べる。標準は rr）")
    & $add (newFormatSpec "nf_elapsed_large" "大きい経過時間" @('[h]:mm', '[h]', '[m]', '[s]') @('1E+15', '1E+20', '-1E+15', '9.1E+22') @("nf.elapsed.large") "大きい経過時間（1E+28 秒より小さいもの）")
    foreach ($r in $rr) {
        & $add (newFormatSpec $r.Name "回す" $r.Codes $r.Values @("nf.reroute.$($r.Reason)") $r.Note $false $null "reroute: unsupported-format: $($r.Reason)")
    }
    return $specs.ToArray()
}

function getCorpusFamilySpecs1 {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 影の運転と Excel の答えの比べで食い違った書式の族（族ごとに 1 冊。読み手を直す・Excel に回すが族ごとに決まるように分ける）
    # 百分率で桁があふれる大きい値（Excel は 1.00E+10 の形にする）
    & $add ((newFormatSpec "nf_percent_large" "大きい百分率" @('0%', '0.00%', '0.0%', '#,##0%', '0\%', '0%;-0%') @('1E+9', '1E+10', '1E+13', '1E+14', '1E+15', '1.5E+16', '1E+20', '1E+100', '1E+248', '1E+249', '1E+250', '1E+251', '1E+252', '-1E+20', '-1E+250', '-1E+251', '123456789.123') @("nf.percent.large") "百分率で桁があふれる大きい値（負号を含めて 255 文字の字は、テキスト保存は書くが画面は # なので Range.Find は当たらない）") + @{ FindMiss = @("大きい百分率!M2", "大きい百分率!P2", "大きい百分率!M7", "大きい百分率!P7") })
    # 文字の区切りの結果が 255 文字を超える（Excel は 256 文字から # を 255 個。@ だけの書式は除く）
    $longTexts = @(foreach ($n in @(127, 128, 200, 253, 254, 255, 256, 300)) { "t:" + ("a" * $n) })
    & $add (newFormatSpec "nf_text_long" "長い文字の区切り" @('@', '"x"@', '@" "', '@@', '@*-', '@_)', '0;0;0;"<"@">"', '_ * #,##0_ ;_ * \-#,##0_ ;_ * "-"_ ;_ @_ ', '"["@"]"', '0;-0;0;@"様"') $longTexts @("nf.text.long") "文字の区切りの結果が 255 文字を超える（@ だけの書式は超えても出す）")
    # 条件つきの区切りと @ の区切りを組み合わせた書式（数値だけ。文字は @ が 4 つ目以外の区切りにあるので Excel に回す見込み）
    & $add (newFormatSpec "nf_condition_at" "条件と文字" @('[<0]0;@', '[=0]"zero";@', '[>100]0.0;@', '[>0]0;@', '[>100]0;[<-100]0;@', '[<0]"neg"0;@', '[>100]yyyy/m/d;@', '[>=0]0.00;@') @('5', '0', '-5', '50', '150', '-150', '0.5', '-0.5') @("nf.condition.at") "条件つきの区切りと @ の区切り（[<0]0;@ など）× 数値。区切りの選び方を詰めていないので回す" $false $null "reroute: unsupported-format: condat")
    # 分数の整数の部分に 0 か ? の桁が 2 つ以上
    & $add (newFormatSpec "nf_fraction_intdigits" "分数の整数" @('00 ?/?', '0,000 ?/?', '000 ??/??', '?? ?/?', '#,#00 ?/?', '00 ??/??', '?? ??/100', '000 ?/8', '0000 ?/?') @('0', '0.5', '5', '5.5', '12.5', '123.25', '-5.5', '1234.75', '0.333333333333333') @("nf.fraction.intdigits") "分数の整数の部分に 0・? の桁が 2 つ以上（00 ?/?・0,000 ?/?・?? ?/?）")
    # [DBNum3] と [$-411] の日付・時刻（AM/PM・mmm・ddd の名前）。[DBNum1]・[DBNum2] の日付は回す見込みなので rr_dbnum12_locale_date
    $dbnumDateValues = @('45000.75', '45000.1', '45658', '0.5', '1', '45001')
    & $add (newFormatSpec "nf_dbnum3_locale_date" "漢数字と言語" @('[DBNum3][$-411]h:mm AM/PM', '[DBNum3][$-411]ddd', '[DBNum3][$-411]dddd', '[DBNum3][$-411]aaa', '[$-411][DBNum3]dddd') $dbnumDateValues @("nf.dbnum.locale.date") "[DBNum3] と [`$-411] の日付・時刻（AM/PM・曜日。日本語の月名は rr_dbnum3_monthname、411 でない言語は rr_dbnum3_409_date）")
    & $add (newFormatSpec "rr_dbnum3_409_date" "漢数字と英語" @('[DBNum3][$-409]mmm d ddd', '[DBNum3][$-409]h:mm AM/PM') $dbnumDateValues @("nf.dbnum.locale.date") "[DBNum3] と 411 でない言語の日付（Excel は全角の数字にしない）" $false $null "reroute: unsupported-format: dbnumdate")
    & $add (newFormatSpec "rr_dbnum3_monthname" "漢数字の月名" @('[DBNum3][$-411]mmm d ddd', '[DBNum3][$-411]mmmm') $dbnumDateValues @("nf.dbnum.locale.date") "[DBNum3] と [`$-411] の日本語の月名" $false $null "reroute: unsupported-format: dbnumdate")
    & $add (newFormatSpec "rr_dbnum12_locale_date" "漢数字と言語" @('[DBNum1][$-411]h:mm AM/PM', '[DBNum2][$-411]mmm', '[DBNum1][$-411]ddd', '[DBNum1][$-411]aaaa') $dbnumDateValues @("nf.dbnum.locale.date") "[DBNum1]・[DBNum2] と [`$-411] の日付・時刻" $false $null "reroute: unsupported-format: dbnumdate")
    # 仏暦の年の b・bb・bbbb（暦の指定 B1・B2 は rr_calendar_b1 と reroute\hijri_calendar）
    & $add (newFormatSpec "nf_buddhist" "仏暦" @('bbbb/m/d', 'yyyy/m/d bb', 'b', 'bb', 'bbbb', '[$-411]bbbb', '[$-409]bbbb"年"', 'bbbb"年"m"月"', 'bb.mm.dd') @('45000', '45658.75', '1', '60', '36526', '2958465') @("nf.buddhist") "仏暦の年の部品 b・bb・bbbb（言語の指定なし・411・409。テキスト保存は西暦、画面は仏暦なので回す）" $false $null "reroute: unsupported-format: calendar")
    # 9999 年 12 月 31 日を超えて丸め上がる値（1900 年起点と 1904 年起点。1904 年起点の上限は 2957003）
    $roundCodes = @('yyyy/m/d h:mm', 'yyyy/m/d', 'd', '[h]:mm', '[ss].00', 'yyyy/m/d h:mm:ss', 'h:mm:ss', 'mm:ss.0', '[m]', 'yyyy/m/d h:mm:ss.000')
    $roundValues = @('2958465', '2958465.5', '2958465.9999', '2958465.99999', '2958465.999994', '2958465.999995', '2958465.9999999', '2958465.99999995', '2958465.99999999', '2958466',
        '2957003.5', '2957003.99999', '2957003.999995', '2957003.9999999', '2957004')
    & $add (newFormatSpec "nf_date_roundup" "丸め上がり" $roundCodes $roundValues @("nf.date.roundup", "val.date.1900") "9999 年 12 月 31 日を超えて丸め上がる値（1900 年起点）")
    & $add (newFormatSpec "nf_date_roundup1904" "丸め上がり1904" $roundCodes $roundValues @("nf.date.roundup", "val.date.1904") "9999 年 12 月 31 日を超えて丸め上がる値（1904 年起点）" $true)
    # 日本語の既定の書式で ;@ で終わるものを、文字と真偽のセルに（3 つまでの区切りの最後の @ の区切りで読む）
    & $add (newFormatSpec "nf_at_default" "既定の書式と文字" @('yyyy/m/d;@', '[$-409]h:mm AM/PM;@', '[$-411]ggge"年"m"月"d"日";@', 'm"月"d"日";@', 'h:mm;@', '0;"<"@">"', '0;-0;"<"@">"') @('t:abc', 't:2025/1/1', 't:', 'b:1', 'b:0', 't:全角ＡＢＣ') @("nf.at.default") `
            "日本語の既定の書式（yyyy/m/d;@ など）× 文字と真偽（最後の @ の区切りで読む）")
    # 2・3 つの区切りの最後に @ がある書式 × 文字・真偽・数（数には @ の区切りを使わない）
    & $add (newFormatSpec "nf_at_last" "最後の文字の区切り" @('0;@', '0;-0;@', '0.00;@', 'General;@', '#,##0;-#,##0;@', '0;@_)', '0;-0;@@', '0;@,', '0;@"0"') @('t:abc', 't:', 'b:1', 'b:0', '5', '-5', '0', '1234.5') @("nf.at.last") `
            "2・3 つの区切りの最後に @ がある書式（0;@・0;-0;@・0;@, など）× 文字・真偽・数")
    # 文字の区切りに数の部品がある書式（Excel はこの形の書式のブックを開かないので、答えは作れない。C# は文字と真偽のセルを回す）
    $textpart = newFormatSpec "rr_textpart" "文字と数の部品" @('0;0@', '0;0.0"x"@', '0;@%', '0;-0;0;0@') @('t:abc', '5') @("nf.at.textpart") `
        "文字の区切りに数の部品（0・#・?・.・%・/）がある書式の文字（答えは作れない）" $false $null "reroute: unsupported-format: textpart"
    $textpart.Answers = @()
    & $add $textpart
    return $specs.ToArray()
}

function getCorpusFamilySpecs2 {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 影の運転と Excel の答えの比べで食い違った書式の族（続き）
    # 条件の無い区切りが 2 つ以上ある条件つきの書式（2 つ目を負の値・3 つ目をそのほかに使い分けるかが決まっていない）
    & $add (newFormatSpec "rr_condrest" "条件の残り" @('[=-1]"マイナス一";0;0', '[>100]"大";0;0') @('-1', '-0.5', '0', '5', '150') @("nf.condition.rest") "条件の無い区切りが 2 つ以上ある条件つきの書式" $false $null "reroute: unsupported-format: condrest")
    # 条件つきの 2 区切りで、境目が 0 以下の条件と負号（2 つ目の区切りの値の符号）
    $cond2Values = @('5', '1', '0.5', '0', '-0', '-0.5', '-1', '-3', '-5', '-5.5', '-6', '-10', '1234.5678', '-1234.5678')
    & $add (newFormatSpec "nf_cond2_sign" "条件と負号" @('[>0]0;-0', '[>0]0;"▲"0', '[<-5]0;0', '[<=-1]"a";"b"', '[>=0]0;-0', '[<0]"▲"0;0', '[<=-1]0;-0', '[>0]0.0;-0.0') $cond2Values @("nf.condition.sign") "条件つきの 2 区切りで、境目が 0 以下の条件と負号（[>0]0;-0・[<-5]0;0・[<=-1]""a"";""b""）")
    & $add (newFormatSpec "nf_cond2_sign1904" "条件と負号1904" @('[>0]h:mm;-h:mm', '[>0][h]:mm;-[h]:mm', '[>=0]h:mm;-h:mm', '[<0]-h:mm;h:mm') @('0.25', '0.75', '1.5', '0', '-0.25', '-0.75', '-1.5', '-0.0001') @("nf.condition.sign", "val.date.1904") "条件つきの 2 区切りの時刻（1904 年起点は負の時刻を書ける）" $true)
    # 条件つきの書式の負の区切りで、0 に丸まる負の値
    $roundZeroValues = @('-0.4', '-0.49', '-0.5', '-0.04', '-1E-10', '-0.6', '0', '-0', '-9.6', '-10.4', '-10.5', '-10.6')
    & $add (newFormatSpec "nf_cond_round_zero" "条件と丸め" @('[<=0]"▲"0;0', '[>=0]"a"0;[<-10]"b"0;"c"0', '[<0]"▲"0.0;0.0', '[>=0]0;[<0]"▲"0') $roundZeroValues @("nf.condition.roundzero") "条件つきの書式の負の区切りで、0 に丸まる負の値（[<=0]""▲""0;0 の -0.4 など）")
    # 条件の区切り 1 つだけの書式（[<=0]0）は、0 に丸まる負の値を絶対値で選び直すと、どの条件にも合わないので回す見込み
    & $add (newFormatSpec "rr_cond_round_zero_single" "条件1つと丸め" @('[<=0]0', '[<=0]0.0') $roundZeroValues @("nf.condition.roundzero") "条件の区切り 1 つだけの書式（[<=0]0）で、0 に丸まる負の値" $false $null "reroute: unsupported-format: condnone")
    # [DBNum1]〜[DBNum3] と 411 でない言語の指定の数値の区切り
    $dbnumLocaleCodes = @(foreach ($tag in @('804', '409', '412', '1010411')) { "[DBNum1][`$-$tag]0"; "[DBNum2][`$-$tag]#,##0"; "[DBNum3][`$-$tag]0.00"; "[DBNum1][`$-$tag]General" })
    & $add (newFormatSpec "rr_dbnum_locale_num" "漢数字と言語の数" $dbnumLocaleCodes @('0', '1', '10', '12', '123', '1234', '10000', '12345678', '100000000', '-45', '0.5', '3.14') @("nf.dbnum.locale.num") "[DBNum1]〜[DBNum3] と 411 でない言語の指定（804・409・412・1010411）の数値の区切り（中国語の漢数字・算用数字のままなどになるので回す）" $false $null "reroute: unsupported-format: dbnumlocale")
    # 組み込みの 41〜44 番（会計）に、\ の無い書式コードを書いたブック（日本語の形と英語の形）
    $acctValues = @('0', '1234', '-1234', '0.5', '-0.5', '1234.567', '-1234.567', '0.004', 't:abc')
    foreach ($style in @(
            @{ Name = "nf_builtin_4144_ja"; Codes = [ordered]@{ 41 = '_ * #,##0_ ;_ * -#,##0_ ;_ * "-"_ ;_ @_ '; 42 = '_ "¥"* #,##0_ ;_ "¥"* -#,##0_ ;_ "¥"* "-"_ ;_ @_ '; 43 = '_ * #,##0.00_ ;_ * -#,##0.00_ ;_ * "-"??_ ;_ @_ '; 44 = '_ "¥"* #,##0.00_ ;_ "¥"* -#,##0.00_ ;_ "¥"* "-"??_ ;_ @_ ' }; Note = "日本語の形（\- を - に）" },
            @{ Name = "nf_builtin_4144_us"; Codes = [ordered]@{ 41 = '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)'; 42 = '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)'; 43 = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'; 44 = '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)' }; Note = "英語の形（\( \) を ( ) に）" })) {
        $acct = newFormatBook "会計" @('builtin:41', 'builtin:42', 'builtin:43', 'builtin:44') $acctValues
        $acct.NumFmts = $style.Codes
        & $add @{ Name = $style.Name; Ext = ".xlsx"; Maker = "zip"; Expect = "read"; Answers = @("save", "local"); Dims = @("nf.builtin.override.acct"); Note = "組み込みの 41〜44 番に \ の無い書式コードを書いたブック: $($style.Note)"; Book = $acct }
    }
    # ゼロを表示しないシートで、3 つ以上の区切りのある条件つきの書式
    $zeroCond = newFormatBook "ゼロと条件" @('[>0]"正";[<0]"負";"零"', '[>=1]0;[<=-1]-0;0.0', '[=0]"zero";[<0]-0;0', '[<0]"負";[>100]"大";0', '[>0]0;[<0]-0;"ゼロ"', '[>0]0;[<0]-0;0;@', '[>=100]"多";[<0]"負";"少"', '0;-0;"ゼロ"') @('0', '-0', '1E-20', '0.4', '-0.4', '5', '-5', '150')
    $zeroCond.Sheets[0].Xml = '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews>' + $zeroCond.Sheets[0].Xml
    & $add (newSheetSpec "book_zero_hidden_cond" $zeroCond "read" @("struct.zeros.cond") "ゼロを表示しないシートで、3 つ以上の区切りのある条件つきの書式（0・-0・0 に丸まる値）")
    # [$-409] と和暦の g・e・r
    & $add (newFormatSpec "nf_era_409" "英語と和暦" @('[$-409]ggge"年"m"月"d"日"', '[$-409]ge.m.d', '[$-409]gge', '[$-409]g', '[$-409]gg', '[$-409]ggg', '[$-409]e', '[$-409]ee', '[$-409]gggee"年"', '[$-409]r', '[$-409]rr') @('1', '61', '1462', '4594', '4595', '9855', '9856', '32515', '32516', '43585', '43586', '45658', '2958465') @("nf.era.409") "[`$-409] の区切りの和暦の部品（g・gg・ggg・e・ee・r・rr）× 元号の境目")
    # 指数の区切りの千単位で割る ,（0.,E+0・0,E+0）
    & $add (newFormatSpec "nf_exponent_scale" "指数と千単位" @('0.,E+0', '0,E+0', '0.0,E+00', '##0.,E+0', '0,,E+0') @('0', '1', '12', '1234', '1234567', '0.001234', '-1234.5678', '1E+10', '1E-10', '999999') @("nf.exponent.scale") "指数の区切りの千単位で割る ,（0.,E+0・0,E+0）")
    # 条件の境目の値が 15 桁を超える
    & $add (newFormatSpec "nf_condition_digits" "条件の桁" @('[>1.0000000000000002]"大";"小"', '[=0.30000000000000004]"x";0.00', '[<12345678901234567]0;"big"', '[>=9007199254740993]"y";0', '[=1.00000000000000001]"一";0', '[>0.1234567890123456789]"a";"b"', '[<=-1.0000000000000002]"m";0') `
            @('1', '1.0000000000000002', '1.0000000000000004', '0.3', '0.30000000000000004', '12345678901234567', '12345678901234568', '12345678901234500', '9007199254740992', '9007199254740994', '0.12345678901234568', '0.1234567890123456', '-1', '-1.0000000000000002') @("nf.condition.digits") "条件の境目の値が 15 桁を超える（Excel は境目を 15 桁に丸めて比べるか）")
    # 1 つ目の区切りだけに [$-409] がある（後ろの区切りは言語の指定なし）
    $firstLocaleCodes = @('[$-409]aaa;aaa', '[$-409]aaaa;aaaa', '[$-409]ddd;ddd', '[$-409]mmm;mmm', '[$-409]h:mm A/P;h:mm A/P', '[$-409]h:mm AM/PM;h:mm AM/PM', 'aaa;[$-409]aaa', '[$-409]aaa;aaa;aaa')
    $firstLocaleValues = @('45658', '45659.75', '0.25', '0.75', '0', '-0.25', '-1', '-45658')
    & $add (newFormatSpec "nf_locale_first_section" "1つ目の言語" $firstLocaleCodes $firstLocaleValues @("nf.locale.firstsection", "val.date.1900") "1 つ目の区切りだけに [`$-409] があり、後ろの区切りに言語の指定が無い（aaa;aaa・A/P;A/P）")
    & $add (newFormatSpec "nf_locale_first_section1904" "1つ目の言語1904" $firstLocaleCodes $firstLocaleValues @("nf.locale.firstsection", "val.date.1904") "1 つ目の区切りだけに [`$-409] がある（1904 年起点。負の値の区切りも日付・時刻で書ける）" $true)
    # 整数の桁の無い書式（.00・.0,）
    & $add (newFormatSpec "nf_no_int_digits" "整数の桁なし" @('.00', '.0,', '.##', '.0', '.00;-.00', '"x".00', '.0%', '.000', '.00_)', '.0,,') @('0', '0.5', '-0.5', '1', '12.345', '-12.345', '1234.5678', '0.004', '0.005', '999.995', '1E+10', '1234567') @("nf.noint") "整数の桁の無い書式（.00・.0, など）")
    return $specs.ToArray()
}

function getCorpusValueSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- 値の書き方（ほかの道具が書く <v> の字）・エラー・真偽
    $lexical = @('-0', '1.0', '1e2', '1E+2', '.5', '5.', '0001', '4.9406564584124654E-324', '1e-400', '123456789012345678901234567890', '0.1000000000000000055511151231257827', '1E-307', '9.99999999999999E+307')
    & $add (newSheetSpec "val_double_max" @{ Sheets = @(@{ Name = "最大"; Xml = (newRowsXml @(, @('t:double の最大', '1.7976931348623157E+308', '-1.7976931348623157E+308')) $null) }) } "read" @("val.huge") "double の最大（Excel では持てない値。ほかの道具が書く）")
    $sst = New-Object System.Collections.Generic.List[string]
    $lexRows = @(foreach ($v in $lexical) { , @("t:$v", $v, "1|$v", "2|$v") })
    # 30 桁の数を 0.000 で: テキスト保存は全部の桁を書くが、画面では列を自動調整しても # になるので Range.Find は当たらない
    & $add ((newSheetSpec "val_lexical" @{ Sheets = @(@{ Name = "値の字"; Xml = (newRowsXml $lexRows $sst) }); NumFmts = [ordered]@{ 164 = '0.000' }; Xfs = @(164, 14); Sst = $sst } "read" @("val.lexical", "val.zero", "val.tiny", "val.huge", "val.digits") "<v> の字の書き方（-0・1e2・.5・5.・0001・非正規化数・1e-400・30 桁。+1 は Excel が開かないので入れない）") + @{ FindMiss = @("値の字!C10") })
    $errors = @('#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#BUSY!')
    $errRows = @(foreach ($e in $errors) { , @("t:$e", "e:$e", "1|e:$e") })
    & $add (newSheetSpec "val_errors" @{ Sheets = @(@{ Name = "エラー"; Xml = (newRowsXml $errRows $null) }); NumFmts = [ordered]@{ 164 = '"x"@' }; Xfs = @(164) } "read" @("val.error") "エラーの値（#GETTING_DATA・#BUSY! を含む。#SPILL!・#CALC! などは数式の結果にしか置けないので book_xl_formulas）× 書式")
    $boolRows = @(@('t:1', 'b:1', '1|b:1', '2|b:1', '3|b:1'), @('t:0', 'b:0', '1|b:0', '2|b:0', '3|b:0'), @('t:true', 'raw:<v>true</v>'), @('t:false', 'raw:<v>false</v>'))
    $boolBook = @{ Sheets = @(@{ Name = "真偽"; Xml = (newRowsXml $boolRows $null).Replace('<c r="B3"><v>true</v></c>', '<c r="B3" t="b"><v>true</v></c>').Replace('<c r="B4"><v>false</v></c>', '<c r="B4" t="b"><v>false</v></c>') }); NumFmts = [ordered]@{ 164 = '"["@"]"'; 165 = '0.00'; 166 = ';;;' }; Xfs = @(164, 165, 166) }
    # <v>true</v>・<v>false</v>（ほかの道具が書く）の真偽は、テキスト保存は TRUE・FALSE だが、Range.Find では当たらない
    & $add ((newSheetSpec "val_bool" $boolBook "read" @("val.bool") "真偽（1・0・true・false）× 書式") + @{ FindMiss = @("真偽!B3", "真偽!B4") })
    return $specs.ToArray()
}

function getCorpusCellSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- セルの持ち方（共有文字列・inlineStr・リッチテキスト・ふりがな・quotePrefix・特殊な文字）
    $special = @("改行`nあり", "CRLF_x000D_`nあり", "CR_x000D_だけ", "タブ`tあり", " 前後の空白 ", "全角　空白", "サロゲート𠮷野家", "絵文字🍣👨‍👩‍👧🇯🇵", ("結合文字かﾞが" + [char]0x3099 + "e" + [char]0x301),
        "アラビア語 مرحبا", "ヘブライ語 שלום", ("ゼロ幅" + [char]0x200B + "空白" + [char]0x200D + "結合" + [char]0xFEFF), ("NBSP" + [char]0xA0 + "空白"), "=1+1", "'先頭のアポストロフィ", "00123", "1E5", "TRUE",
        '"引用"', "x,y", "制御_x0001_文字", "下線_x005F_x0041_", ("U+FFFD" + [char]0xFFFD), "ノーブレーク‑ハイフン", "①②③㈱", "ｶﾀｶﾅ")
    $sstItems = New-Object System.Collections.Generic.List[string]
    $stringRows = @(foreach ($s in $special) { , @("s:$s", "t:$s") })
    # セルの中の CR（CRLF・CR だけ）は、本文では改行と同じ文字にそろえるので、local の字で Range.Find をしても当たらない
    & $add ((newSheetSpec "cell_strings" @{ Sheets = @(@{ Name = "文字"; Xml = (newRowsXml $stringRows $sstItems) }); Sst = $sstItems } "read" @("cell.sst","cell.inline", "cell.text.special", "cell.text.surrogate", "cell.text.combining", "cell.text.rtl", "cell.text.zerowidth", "cell.text.crlf", "cell.text.escape") "特殊な文字（改行・サロゲート・絵文字・結合文字・右から左・ゼロ幅・_xHHHH_）を共有文字列と inlineStr で") + @{ FindMiss = @("文字!A2", "文字!B2", "文字!A3", "文字!B3") })
    $richSst = New-Object System.Collections.Generic.List[string]
    foreach ($item in @(
            '<r><rPr><b/><sz val="11"/><rFont val="游ゴシック"/></rPr><t>太字</t></r><r><t xml:space="preserve"> と普通</t></r>',
            '<r><t>前</t></r><r><rPr><color rgb="FFFF0000"/></rPr><t xml:space="preserve"> 赤 </t></r><r><t>後</t></r>',
            '<t>漢字</t><rPh sb="0" eb="2"><t>カンジ</t></rPh><phoneticPr fontId="0"/>',
            '<r><t>東京</t></r><r><t>都</t></r><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><rPh sb="2" eb="3"><t>ト</t></rPh><phoneticPr fontId="0" type="noConversion"/>',
            '<t>  空白 preserve なし  </t>',
            '<t xml:space="preserve">  空白 preserve あり  </t>',
            '<r><t xml:space="preserve">a</t></r><r><rPr><vertAlign val="superscript"/></rPr><t>2</t></r>',
            '<t/>',
            '<t>&lt;&amp;&gt;"''</t>')) { $richSst.Add($item) }
    $richRows = @(0..($richSst.Count - 1) | ForEach-Object { , @("raw:<v>$_</v>") })
    $richXml = (newRowsXml $richRows $null) -replace '<c r="(A\d+)">', '<c r="$1" t="s">'
    & $add (newSheetSpec "cell_rich_phonetic" @{ Sheets = @(@{ Name = "リッチ"; Xml = $richXml }); Sst = $richSst } "read" @("cell.rich", "cell.phonetic", "cell.sst.space") "リッチテキストの共有文字列・ふりがな（rPh）・前後の空白")
    $longRows = @(, @("t:" + ("長" * 32767))) + @(, @("t:" + ("x" * 32765) + "🍣")) + @(, @("s:" + ("a" * 32767)))
    $longSst = New-Object System.Collections.Generic.List[string]
    & $add (newSheetSpec "cell_long" @{ Sheets = @(@{ Name = "長い"; Xml = (newRowsXml $longRows $longSst) }); Sst = $longSst } "read" @("cell.text.32767") "32,767 文字の文字（上限ちょうど・サロゲートで終わる・共有文字列）")
    $qpRows = @(@('1|t:00123', '1|t:=1+1', '1|t:2025/1/1', '1|t:TRUE', '1|t:1E5', '2|t:abc', '2|12345'))
    $qpBook = @{ Sheets = @(@{ Name = "接頭"; Xml = (newRowsXml $qpRows $null) }); NumFmts = [ordered]@{}; Xfs = @(@{ Id = 0; Extra = ' quotePrefix="1"' }, @{ Id = 49; Extra = ' quotePrefix="1"' }) }
    & $add (newSheetSpec "cell_quoteprefix" $qpBook "read" @("cell.quoteprefix") "quotePrefix（先頭の ' で入れた文字）")
    $formulaRows = @(
        @('f:1+1|2', 'fs:"a"&"b"|ab', 'raw:<f>1=1</f><v>1</v>', 'raw:<f>1/0</f><v>#DIV/0!</v>'),
        @('f:PI()|3.1415926535897931', 'fs:""|', 'f:DATE(2025,1,1)|45658', 'f:0.1+0.2|0.30000000000000004'),
        @('raw:<f t="shared" ref="A3:A5" si="0">ROW()*2</f><v>6</v>', 'raw:<f t="array" ref="B3">SUM({1,2,3})</f><v>6</v>', 'fs:"x"&1|x1', 'f:-0|0'),
        @('raw:<f t="shared" si="0"/><v>8</v>'), @('raw:<f t="shared" si="0"/><v>10</v>'))
    $formulaXml = (newRowsXml $formulaRows $null).Replace('<c r="C1"><f>1=1</f>', '<c r="C1" t="b"><f>1=1</f>').Replace('<c r="D1"><f>1/0</f>', '<c r="D1" t="e"><f>1/0</f>')
    & $add (newSheetSpec "cell_formulas" @{ Sheets = @(@{ Name = "数式"; Xml = $formulaXml }); NumFmts = [ordered]@{}; Xfs = @(14) } "read" @("cell.formula", "cell.formula.shared", "cell.formula.array", "cell.formula.types") "数式の保存値（数値・文字・真偽・エラー・空の文字・共有の数式・配列数式）")
    $emptyRows = @(@('1|empty:', '2|empty:', 't:値'), @('raw:<v></v>', '1|raw:<v/>'), @($null, $null, '3|empty:'))
    & $add (newSheetSpec "cell_empty_styled" @{ Sheets = @(@{ Name = "空"; Xml = (newRowsXml $emptyRows $null) }); NumFmts = [ordered]@{ 164 = '"x"0' }; Xfs = @(14, 164, 49) } "read" @("cell.empty.styled") "値の無いスタイルだけのセル・空の <v>")
    & $add (newSheetSpec "rr_date_cell_iso" (newSimpleBook ('<sheetData><row r="1"><c r="A1" t="d"><v>2025-01-01</v></c><c r="B1" t="d" s="1"><v>2025-01-01T12:30:00Z</v></c></row></sheetData>')) "reroute: date-cell" @("cell.datecell") "日付の型のセル（ISO 8601。ほかの道具が書く）")
    $specs[$specs.Count - 1].Book.Xfs = @(14)
    return $specs.ToArray()
}

function getCorpusStructureSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- ブックとシートの作り（ZIP を直に書くもの）
    $many = @(1..120 | ForEach-Object { @{ Name = "S$_"; Xml = "<sheetData><row r=""1""><c r=""A1""><v>$_</v></c></row></sheetData>" } })
    & $add (newSheetSpec "book_many_sheets" @{ Sheets = $many } "read" @("struct.sheets.many") "120 枚のシート")
    $odd = @("Sheet (x) 'q' r", "シート　全角空白", " 先頭の空白", "末尾の空白 ", "a_b", "100%", "a""b", "a<b>c", "a|b", "#値", "1", "Sheet1 (2)", "記号!@#$&+=,.;", "絵文字🍣", "31文字のシート名ちょうど123456789012345678", "_x0041_", "ＡＢＣ")
    $oddSheets = @(for ($i = 0; $i -lt $odd.Count; $i++) { @{ Name = $odd[$i]; Xml = "<sheetData><row r=""1""><c r=""A1"" t=""inlineStr""><is><t>シート$i</t></is></c><c r=""B1""><v>$i</v></c></row></sheetData>" } })
    & $add (newSheetSpec "book_sheet_names" @{ Sheets = $oddSheets } "read" @("struct.sheetnames") "変わったシート名（記号・空白・ファイル名に使えない字・_x0041_・31 文字）")
    $hidden = @(
        @{ Name = "隠し"; State = "hidden"; Xml = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>隠し</t></is></c></row></sheetData>' },
        @{ Name = "見える"; Xml = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>見える</t></is></c></row></sheetData>' },
        @{ Name = "とても隠し"; State = "veryHidden"; Xml = '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>とても隠し</t></is></c></row></sheetData>' },
        @{ Name = "空"; Xml = '<sheetData/>' },
        @{ Name = "見える2"; Xml = '<sheetData><row r="2"><c r="B2"><v>2</v></c></row></sheetData>' })
    # 作業中のシート（bookViews の activeTab）は見えるシートにする。作業中のシートが非表示のブックは rr_hidden_active_sheet
    & $add (newSheetSpec "book_hidden_sheets" @{ Sheets = $hidden; BookViews = '<bookViews><workbookView activeTab="1"/></bookViews>' } "read" @("struct.hidden.sheet", "struct.veryhidden", "struct.sheets.empty") "非表示・完全に非表示のシート（先頭が非表示。作業中は 2 枚目の見えるシート）と空のシート")
    & $add (newSheetSpec "rr_hidden_active_sheet" @{ Sheets = $hidden } "reroute: hidden-active-sheet" @("struct.hidden.active") "作業中のシートが非表示（bookViews が無いので先頭の非表示のシートが作業中。Excel のテキスト保存はそのシートも書く）")
    & $add (newSheetSpec "book_empty" @{ Sheets = @(@{ Name = "空1"; Xml = '<sheetData/>' }, @{ Name = "空2"; Xml = '<dimension ref="A1"/><sheetData><row r="1"/></sheetData>' }) } "read" @("struct.sheets.empty") "空のシートだけのブック（Excel は答えのシートを書かないので、答えは無い）" @())
    $sparse = '<dimension ref="A1:XFD20000"/><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="XFD1"><v>2</v></c></row><row r="5"><c r="ZZ5" t="inlineStr"><is><t>遠い列</t></is></c></row><row r="20000"><c r="C20000"><v>3</v></c></row></sheetData>'
    & $add (newSheetSpec "book_sparse" (newSimpleBook $sparse "まばら") "read" @("struct.sparse") "離れたセル（XFD1・ZZ5・C20000。XFD1048576 は答えが大きいので読み手のテストで作る）")
    $hiddenRowsXml = '<sheetFormatPr defaultRowHeight="18.75"/><cols><col min="2" max="2" width="0" hidden="1" customWidth="1"/></cols><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c></row><row r="2" hidden="1"><c r="A2"><v>4</v></c></row><row r="3" outlineLevel="1" hidden="1"><c r="A3"><v>5</v></c></row><row r="4" collapsed="1"><c r="A4" t="inlineStr"><is><t>結合</t></is></c><c r="B4" t="inlineStr"><is><t>隠れる</t></is></c></row></sheetData><mergeCells count="1"><mergeCell ref="A4:B4"/></mergeCells>'
    & $add (newSheetSpec "book_hidden_rowcol" (newSimpleBook $hiddenRowsXml "隠れ") "read" @("struct.hidden.rowcol", "struct.outline", "struct.merged") "非表示の行と列・アウトライン・結合で隠れたセル" -flags @())
    $specs[$specs.Count - 1]["FindMiss"] = @("隠れ!B4")
    $rtl = '<sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>مرحبا</t></is></c><c r="B1"><v>12.5</v></c></row></sheetData>'
    & $add (newSheetSpec "book_rtl" (newSimpleBook $rtl "右から左") "read" @("struct.rtl") "右から左のシート")
    $zeros = '<sheetViews><sheetView showZeros="0" workbookViewId="0"/></sheetViews><sheetData><row r="1"><c r="A1"><v>0</v></c><c r="B1" s="1"><v>0</v></c><c r="C1"><v>-0</v></c><c r="D1"><f>1-1</f><v>0</v></c><c r="E1" s="1"><v>1E-20</v></c></row></sheetData>'
    & $add (newSheetSpec "book_zero_hidden" @{ Sheets = @(@{ Name = "ゼロ"; Xml = $zeros }); NumFmts = [ordered]@{ 164 = '0.00;-0.00;"ゼロ"' }; Xfs = @(164) } "read" @("struct.zeros") "ゼロを表示しないシート（書式の 3 つ目の区切り・-0・数式の 0・0 に丸まる値）")
    $names = '<definedNames><definedName name="rate">0.08</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">名前!$A$1:$B$2</definedName><definedName name="hiddenName" hidden="1">名前!$A$1</definedName><definedName name="表">名前!$A$1:$B$1</definedName></definedNames>'
    & $add (newSheetSpec "book_defined_names" @{ Sheets = @(@{ Name = "名前"; Xml = '<sheetData><row r="1"><c r="A1"><v>100</v></c><c r="B1"><f>A1*rate</f><v>8</v></c></row><row r="2"><c r="A2"><f>SUM(表)</f><v>108</v></c></row></sheetData>' }); WorkbookExtra = $names } "read" @("struct.names") "定義された名前（印刷範囲・非表示の名前・定数・範囲）")
    $extXml = '<sheetData><row r="1"><c r="A1"><f>[1]Sheet1!A1</f><v>42</v></c><c r="B1" t="str"><f>[1]Sheet1!B1</f><v>外の文字</v></c></row></sheetData>'
    $extLink = $xmlHead + '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell><cell r="B1" t="str"><v>外の文字</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>'
    $extBook = @{ Sheets = @(@{ Name = "外部"; Xml = $extXml }); WorkbookExtra = '<externalReferences><externalReference r:id="rId800"/></externalReferences>'
        ExtraWorkbookRels = "<Relationship Id=""rId800"" Type=""$relBase/externalLink"" Target=""externalLinks/externalLink1.xml""/>"
        Extra = [ordered]@{ "xl/externalLinks/externalLink1.xml" = $extLink; "xl/externalLinks/_rels/externalLink1.xml.rels" = $xmlHead + "<Relationships xmlns=""$nsPkgRel""><Relationship Id=""rId1"" Type=""$relBase/externalLinkPath"" Target=""other.xlsx"" TargetMode=""External""/></Relationships>" }
        ExtraTypes = '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>' }
    & $add (newSheetSpec "book_external_link" $extBook "read" @("struct.externallink") "外部のブックへのリンク（相対パス other.xlsx。保存値で読む）")
    & $add (newSheetSpec "rr_dialog_sheet" @{ Sheets = @(@{ Name = "ダイアログ"; Type = "dialogsheet"; Xml = '<sheetPr/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="18.75"/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' }, @{ Name = "S"; Xml = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }) } "reroute: sheet-type: dialogsheet" @("struct.dialogsheet") "Excel 5.0 のダイアログのシート" @())
    & $add (newSheetSpec "rr_intl_macro_sheet" @{ Sheets = @(@{ Name = "国際マクロ"; Type = "xlIntlMacrosheet"; Xml = '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }) } "reroute: sheet-type: xlIntlMacrosheet" @("struct.macrosheet") "Excel 4.0 の国際マクロのシート" @())
    return $specs.ToArray()
}

function getCorpusZipSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- ZIP と部品の書き方の違い（どれも中身は同じ普通のブック）
    $plain = getZipVariantPlainXml
    $zipBase = { newZipVariantBook }
    $zipCases = @(
        @{ Name = "zip_stored"; Zip = @{ Store = $true }; Dims = @("zip.stored"); Note = "全部を無圧縮（方式 0）" }
        @{ Name = "zip_descriptor"; Zip = @{ Descriptor = $true }; Dims = @("zip.descriptor"); Note = "データ記述子（ローカルヘッダーの大きさが 0）" }
        @{ Name = "zip_descriptor_nosig"; Zip = @{ Descriptor = $true; NoDescriptorSignature = $true }; Dims = @("zip.descriptor"); Note = "印の無いデータ記述子" }
        @{ Name = "zip_zip64"; Zip = @{ Zip64 = $true }; Dims = @("zip.zip64"); Note = "小さいのに ZIP64 の欄と終わりの記録（流しながら書く道具の形）" }
        @{ Name = "zip_utf8_extra"; Zip = @{ Utf8Flag = $true; ExtraTime = $true; Comment = "コメント" }; Dims = @("zip.extra"); Note = "UTF-8 の印・拡張の時刻の欄・ZIP のコメント" }
    )
    foreach ($z in $zipCases) {
        $book = & $zipBase
        $book.Zip = $z.Zip
        & $add (newSheetSpec $z.Name $book "read" $z.Dims $z.Note)
    }
    $book = & $zipBase
    $book.Mutate = {
        param ($entries)
        # [Content_Types].xml を最後に、ディレクトリの項目を足す
        $sorted = [ordered]@{ "xl/" = [byte[]]@(); "xl/worksheets/" = [byte[]]@() }
        [string[]]$keys = @($entries.Keys | Where-Object { $_ -ne "[Content_Types].xml" })
        [System.Array]::Sort($keys, [System.StringComparer]::Ordinal)
        [System.Array]::Reverse($keys)
        foreach ($name in $keys) { $sorted[$name] = $entries[$name] }
        $sorted["[Content_Types].xml"] = $entries["[Content_Types].xml"]
        return $sorted
    }
    & $add (newSheetSpec "zip_order" $book "read" @("zip.order") "部品の順（[Content_Types].xml が最後・逆順）とディレクトリの項目")
    $book = & $zipBase
    $book.WorkbookPart = "xl/main.xml"
    $book.SheetDir = "sheets"
    & $add (newSheetSpec "zip_part_names" $book "read" @("zip.partnames") "部品の名前と場所（xl/main.xml・xl/sheets/sheet1.xml）")
    $book = & $zipBase
    $book.Sheets[0].Part = "/xl/worksheets/sheet1.xml"
    & $add (newSheetSpec "zip_absolute_target" $book "read" @("zip.partnames") "リレーションシップの Target が / で始まる")
    $book = & $zipBase
    $book.NoStyles = $true
    $book.Sheets[0].Xml = $plain.Replace(' s="1"', '')
    & $add (newSheetSpec "zip_no_styles" $book "read" @("zip.nostyles") "styles.xml の無いブック")
    $book = & $zipBase
    $book.App = $null
    $book.Sst = $null
    $book.Sheets[0].Xml = $plain.Replace('<c r="A2" t="s"><v>0</v></c>', '<c r="A2" t="inlineStr"><is><t>共有の文字</t></is></c>')
    & $add (newSheetSpec "zip_no_sst_docprops" $book "read" @("zip.nosst", "zip.nodocprops") "共有文字列と docProps の無いブック" -flags @("foreign"))
    $book = & $zipBase
    $book.Sheets[0].Xml = '<sheetData><row><c t="inlineStr"><is><t>位置なし</t></is></c><c><v>2</v></c></row><row><c><v>3</v></c><c r="C2"><v>4</v></c><c><v>5</v></c></row></sheetData>'
    & $add (newSheetSpec "zip_no_refs" $book "read" @("xml.norefs") "セルと行の位置（r）の無いシート")
    return $specs.ToArray()
}

function getCorpusXmlSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- XML の書き方・知らない部品（どれも中身は同じ普通のブック）
    $zipBase = { newZipVariantBook }
    $book = & $zipBase
    $book.Mutate = {
        param ($entries)
        $sheet = $entries["xl/worksheets/sheet1.xml"]
        $sheet = $sheet.Replace('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', '<?xml version="1.0" encoding="UTF-8"?><!-- コメント --><?pi 処理命令?>')
        $sheet = $sheet.Replace('<t>ZIP の違い</t>', '<t><![CDATA[CDATA の<文字>]]>&#x41;&#66;</t>')
        $sheet = $sheet.Replace('<worksheet xmlns=', '<worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" mc:Ignorable="x14ac" xmlns=')
        $sheet = $sheet.Replace('<row r="1">', '<row r="1" x14ac:dyDescent="0.4">')
        $entries["xl/worksheets/sheet1.xml"] = $sheet
        $book = $entries["xl/workbook.xml"]
        $entries["xl/workbook.xml"] = [byte[]]([System.Text.Encoding]::UTF8.GetPreamble() + [System.Text.Encoding]::UTF8.GetBytes($book))
        return $entries
    }
    & $add (newSheetSpec "xml_variants" $book "read" @("xml.cdata", "xml.charref", "xml.comment", "xml.bom", "xml.ignorable") "XML の書き方（CDATA・文字参照・コメント・処理命令・BOM・mc:Ignorable）")
    $book = & $zipBase
    $book.Mutate = {
        param ($entries)
        # 名前空間の接頭辞を付けた形（x:worksheet。Open XML SDK などが書く）
        $sheet = $entries["xl/worksheets/sheet1.xml"]
        $sheet = [regex]::Replace($sheet, '<(/?)(worksheet|sheetData|row|c|v|is|t)([ >/])', '<$1x:$2$3')
        $sheet = $sheet.Replace('<x:worksheet xmlns=', '<x:worksheet xmlns:x=')
        $entries["xl/worksheets/sheet1.xml"] = $sheet
        return $entries
    }
    & $add (newSheetSpec "xml_prefixed" $book "read" @("xml.prefix") "名前空間に接頭辞を付けたシート（x:worksheet）")
    $book = & $zipBase
    $book.Mutate = {
        param ($entries)
        $entries["xl/worksheets/sheet1.xml"] = [byte[]]([System.Text.Encoding]::Unicode.GetPreamble() + [System.Text.Encoding]::Unicode.GetBytes($entries["xl/worksheets/sheet1.xml"].Replace('encoding="UTF-8"', 'encoding="UTF-16"')))
        return $entries
    }
    & $add (newSheetSpec "xml_utf16" $book "read" @("xml.utf16") "UTF-16 のシートの部品")
    $book = & $zipBase
    # ユーザー設定のプロパティ（docProps\custom.xml）は、公開してはいけない内容の検査（tools\check_commit.ps1）が止めるので入れない
    $book.Extra = [ordered]@{ "customXml/item1.xml" = '<root xmlns="urn:example">データ</root>'; "xl/unknown/part.bin" = [byte[]](1, 2, 3) }
    $book.ExtraTypes = '<Default Extension="bin" ContentType="application/octet-stream"/>'
    & $add (newSheetSpec "zip_unknown_parts" $book "read" @("zip.unknownparts", "struct.customxml") "知らない部品・customXml")
    return $specs.ToArray()
}

function getCorpusToolSpecs {
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($spec) $specs.Add($spec) }
    # --- ほかの道具のブックの形をまねたもの（ZIP を直に書く）
    $xwSst = New-Object System.Collections.Generic.List[string]
    $xwRows = @(@('s:見出し', 's:数値', 's:式'), @('s:a', '1234.5', 'f:B2*2|0'), @('s:b', '2|45658.75', 'fs:A2&A3|'))
    $xw = @{ Sheets = @(@{ Name = "Sheet1"; Xml = '<dimension ref="A1:C3"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>' + (newRowsXml $xwRows $xwSst) + '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' })
        Sst = $xwSst; NumFmts = [ordered]@{ 164 = '#,##0.00' }; Xfs = @(164, 14); CalcPr = '<calcPr calcId="124519" fullCalcOnLoad="1"/>'; App = "Microsoft Excel" }
    # 文字の式の保存値が空（C3）。Excel 以外の道具のブックでは結果を保存しなかったものと見分けられないので、ブックごと Excel に回す
    & $add (newSheetSpec "tool_xlsxwriter_like" $xw "reroute: no-cached-value" @("tool.xlsxwriter", "cell.formula.emptycache.text") "xlsxwriter の形（式の保存値が 0・fullCalcOnLoad。Excel は開くと計算し直す。文字の式の保存値が空なので Excel に回す）")
    $loSst = New-Object System.Collections.Generic.List[string]
    $loRows = @(@('s:LibreOffice', '1|0.5', 'raw:<f aca="false">B1*2</f><v>1</v>'), @('b:1', '2|45658.75', 's:最後'))
    $lo = @{ Sheets = @(@{ Name = "Sheet1"; Xml = '<sheetPr filterMode="false"><pageSetUpPr fitToPage="false"/></sheetPr><dimension ref="A1:C2"/>' + (newRowsXml $loRows $loSst) }); Sst = $loSst
        NumFmts = [ordered]@{ 164 = 'General'; 165 = '0.00%'; 166 = 'YYYY\-MM\-DD' }; Xfs = @(165, 166); CalcPr = '<calcPr iterateCount="100" refMode="A1" iterate="false" iterateDelta="0.001"/>'
        WorkbookPr = ' backupFile="false" showObjects="all"'; App = 'LibreOffice/7.6.4.1$Windows_X86_64 LibreOffice_project/e19e193f88cd6c0525a17fb7a176ed8e6a3e2aa1' }
    & $add (newSheetSpec "tool_libreoffice_like" $lo "read" @("tool.libreoffice") "LibreOffice の形（numFmtId 164 が General・大文字の YYYY・calcId なし）" -flags @("foreign"))
    $gsSst = New-Object System.Collections.Generic.List[string]
    $gsRows = @(@('s:Google', '1|1234.5', '2|45658.75'), @('s:スプレッドシート', 'f:B1+1|1235.5', 'e:#N/A'))
    $gs = @{ Sheets = @(@{ Name = "シート1"; Xml = '<sheetPr><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr><sheetFormatPr customHeight="1" defaultColWidth="12.63" defaultRowHeight="15.75"/>' + (newRowsXml $gsRows $gsSst) + '<drawing r:id="rId1"/>'
                Rels = "<Relationship Id=""rId1"" Type=""$relBase/drawing"" Target=""../drawings/drawing1.xml""/>" }); Sst = $gsSst
        NumFmts = [ordered]@{ 164 = '#,##0.00'; 165 = 'yyyy/m/d' }; Xfs = @(164, 165); CalcPr = ''; App = $null
        Extra = [ordered]@{ "xl/drawings/drawing1.xml" = $xmlHead + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>' }
        ExtraTypes = '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' }
    & $add (newSheetSpec "tool_gsheets_like" $gs "read" @("tool.gsheets") "Google スプレッドシートの形（app.xml・calcPr なし・空の描画）" -flags @("foreign", "objects"))

    # --- ほかの道具で作ったブック（置いてあるファイル。作り方は xlsx-corpus.md）
    & $add @{ Name = "tool_openpyxl"; Ext = ".xlsx"; Maker = "fixed"; Expect = "read"; Flags = @("foreign"); Answers = @("save", "local"); Dims = @("tool.openpyxl"); Note = "openpyxl 3.1.5 で作ったブック（値と書式。式は無い）" }
    & $add @{ Name = "tool_openpyxl_formula"; Ext = ".xlsx"; Maker = "fixed"; Expect = "reroute: no-cached-value"; Answers = @("save", "local"); Dims = @("tool.openpyxl", "cell.formula.nocache"); Note = "openpyxl 3.1.5 の式（保存値を書かない）" }
    & $add @{ Name = "tool_openpyxl_isodate"; Ext = ".xlsx"; Maker = "fixed"; Expect = "reroute: date-cell"; Answers = @("save", "local"); Dims = @("tool.openpyxl", "cell.datecell"); Note = "openpyxl 3.1.5 の iso_dates（t=""d"" のセル）" }
    return $specs.ToArray()
}

function getCorpusBookSpecs {
    # 軸の群ごとの仕様の表を、決まった順に並べる（この順が manifest の行の順になる）。最後は Excel で作るブック（作りの軸と保存の形）
    return @(getCorpusBuiltinSpecs) + @(getCorpusNumberSpecs) + @(getCorpusDateTimeSpecs) + @(getCorpusLocaleSpecs) + @(getCorpusRerouteSpecs) +
        @(getCorpusFamilySpecs1) + @(getCorpusFamilySpecs2) + @(getCorpusValueSpecs) + @(getCorpusCellSpecs) + @(getCorpusStructureSpecs) +
        @(getCorpusZipSpecs) + @(getCorpusXmlSpecs) + @(getCorpusToolSpecs) + @(getExcelBookSpecs)
}
