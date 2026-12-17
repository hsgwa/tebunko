# PoC: セルの生の値と書式コードから、Excel の表示の文字を作る（判断層に当たる。ファイル・COM に触らない）。
# 対応していない部品に当たったら、例外 PocUnsupported を投げる（呼び手はそのブックを「Excel 行き」に数える）。

class PocUnsupported : System.Exception {
    [string]$Part
    PocUnsupported([string]$part, [string]$message) : base($message) { $this.Part = $part }
}

# 組み込みの書式を、テキスト保存（SaveAs の Local 省略 = 英語（米国）の規則）で出る形にしたもの。
# 実機（Excel 16・日本語）のテキスト保存の出力から決めた。27～36・50～58 は出力から逆算した仮の形
$script:pocBuiltinFormats = @{
    0 = "General"; 1 = "0"; 2 = "0.00"; 3 = "#,##0"; 4 = "#,##0.00"
    5 = '$#,##0_);($#,##0)'; 6 = '$#,##0_);[Red]($#,##0)'; 7 = '$#,##0.00_);($#,##0.00)'; 8 = '$#,##0.00_);[Red]($#,##0.00)'
    9 = "0%"; 10 = "0.00%"; 11 = "0.00E+00"; 12 = "# ?/?"; 13 = "# ??/??"
    14 = "m/d/yyyy"; 15 = "d-mmm-yy"; 16 = "d-mmm"; 17 = "mmm-yy"; 18 = "h:mm AM/PM"; 19 = "h:mm:ss AM/PM"
    20 = "h:mm"; 21 = "h:mm:ss"; 22 = "m/d/yyyy h:mm"
    37 = '#,##0_);(#,##0)'; 38 = '#,##0_);[Red](#,##0)'; 39 = '#,##0.00_);(#,##0.00)'; 40 = '#,##0.00_);[Red](#,##0.00)'
    41 = '_(* #,##0_);_(* \(#,##0\);_(* "-"_);_(@_)'; 42 = '_("$"* #,##0_);_("$"* \(#,##0\);_("$"* "-"_);_(@_)'
    43 = '_(* #,##0.00_);_(* \(#,##0.00\);_(* "-"??_);_(@_)'; 44 = '_("$"* #,##0.00_);_("$"* \(#,##0.00\);_("$"* "-"??_);_(@_)'
    45 = "mm:ss"; 46 = "[h]:mm:ss"; 47 = "mm:ss.0"; 48 = "##0.0E+0"; 49 = "@"
    27 = '[$-411]m.d.ge'; 28 = '[$-411]m"月"d"日"ggge"年"'; 29 = '[$-411]m"月"d"日"ggge"年"'; 30 = 'm/d/yy'
    31 = 'm"月"d"日"yyyy"年"'; 32 = 'h"時"mm"分"'; 33 = 'h"時"mm"分"ss"秒"'; 34 = 'yyyy"年"m"月"'; 35 = 'm"月"d"日"'; 36 = '[$-411]m.d.ge'
    50 = '[$-411]m.d.ge'; 51 = '[$-411]m"月"d"日"ggge"年"'; 52 = 'yyyy"年"m"月"'; 53 = 'm"月"d"日"'; 54 = '[$-411]m"月"d"日"ggge"年"'
    55 = 'yyyy"年"m"月"'; 56 = 'm"月"d"日"'; 57 = '[$-411]m.d.ge'; 58 = '[$-411]m"月"d"日"ggge"年"'
}

# 日本語の Excel の組み込みの書式の、ファイルに書かれる形。ユーザー定義の書式コードがこれと同じなら、Excel は組み込みの番号として扱う
# （テキスト保存では上の英語の形で出る）
$script:pocJaBuiltinCodes = @{
    'yyyy/m/d' = 14; 'yyyy/m/d h:mm' = 22
    '"¥"#,##0;"¥"\-#,##0' = 5; '"¥"#,##0;[Red]"¥"\-#,##0' = 6; '"¥"#,##0.00;"¥"\-#,##0.00' = 7; '"¥"#,##0.00;[Red]"¥"\-#,##0.00' = 8
    '#,##0;\-#,##0' = 37; '#,##0;[Red]\-#,##0' = 38; '#,##0.00;\-#,##0.00' = 39; '#,##0.00;[Red]\-#,##0.00' = 40
    '#,##0;-#,##0' = 37; '#,##0;[Red]-#,##0' = 38; '#,##0.00;-#,##0.00' = 39; '#,##0.00;[Red]-#,##0.00' = 40
    '_ * #,##0_ ;_ * \-#,##0_ ;_ * "-"_ ;_ @_ ' = 41; '_ "¥"* #,##0_ ;_ "¥"* \-#,##0_ ;_ "¥"* "-"_ ;_ @_ ' = 42
    '_ * #,##0.00_ ;_ * \-#,##0.00_ ;_ * "-"??_ ;_ @_ ' = 43; '_ "¥"* #,##0.00_ ;_ "¥"* \-#,##0.00_ ;_ "¥"* "-"??_ ;_ @_ ' = 44
    '[$-411]ge.m.d' = 27; '[$-411]ggge"年"m"月"d"日"' = 28; 'yyyy"年"m"月"d"日"' = 31; 'h"時"mm"分"' = 32; 'h"時"mm"分"ss"秒"' = 33
    'yyyy"年"m"月"' = 34; 'm"月"d"日"' = 35
}

$script:pocEras = @(
    @{ Start = [datetime]"2019-05-01"; G = "R"; GG = "令"; GGG = "令和" },
    @{ Start = [datetime]"1989-01-08"; G = "H"; GG = "平"; GGG = "平成" },
    @{ Start = [datetime]"1926-12-25"; G = "S"; GG = "昭"; GGG = "昭和" },
    @{ Start = [datetime]"1912-07-30"; G = "T"; GG = "大"; GGG = "大正" },
    @{ Start = [datetime]"1868-01-01"; G = "M"; GG = "明"; GGG = "明治" }
)
$script:pocMonthsShort = @("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
$script:pocMonthsLong = @("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
$script:pocDaysShort = @("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat")
$script:pocDaysLong = @("Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday")
$script:pocDaysJa = @("日", "月", "火", "水", "木", "金", "土")

$script:pocFormatCache = @{}
$script:pocHashFillLength = 255

function pocDecodeEscapes([string]$text) {
    # OOXML の _xHHHH_ の符号を文字に戻す（_x005F_ は _ そのもの）
    if ($null -eq $text -or $text.IndexOf("_x") -lt 0) { return $text }
    return [regex]::Replace($text, '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) })
}

function pocGetFormatCode([hashtable]$styles, [int]$styleIndex) {
    $id = 0
    if ($styleIndex -ge 0 -and $styleIndex -lt $styles.CellXfNumFmt.Count) { $id = $styles.CellXfNumFmt[$styleIndex] }
    if ($styles.NumFmts.ContainsKey($id)) {
        $code = $styles.NumFmts[$id]
        if ($script:pocJaBuiltinCodes.ContainsKey($code)) { return $script:pocBuiltinFormats[$script:pocJaBuiltinCodes[$code]] }
        return $code
    }
    if ($script:pocBuiltinFormats.ContainsKey($id)) { return $script:pocBuiltinFormats[$id] }
    throw [PocUnsupported]::new("builtin:$id", "組み込みの書式 $id は表に無い")
}

function pocSplitSections([string]$code) {
    $sections = New-Object System.Collections.Generic.List[string]
    $sb = New-Object System.Text.StringBuilder
    $i = 0
    while ($i -lt $code.Length) {
        $c = $code[$i]
        if ($c -eq '"') {
            $j = $code.IndexOf('"', $i + 1); if ($j -lt 0) { $j = $code.Length - 1 }
            [void]$sb.Append($code.Substring($i, $j - $i + 1)); $i = $j + 1; continue
        }
        if ($c -eq '\' -or $c -eq '_' -or $c -eq '*') {
            [void]$sb.Append($code.Substring($i, [math]::Min(2, $code.Length - $i))); $i += 2; continue
        }
        if ($c -eq '[') {
            $j = $code.IndexOf(']', $i); if ($j -lt 0) { $j = $code.Length - 1 }
            [void]$sb.Append($code.Substring($i, $j - $i + 1)); $i = $j + 1; continue
        }
        if ($c -eq ';') { $sections.Add($sb.ToString()); [void]$sb.Clear(); $i++; continue }
        [void]$sb.Append($c); $i++
    }
    $sections.Add($sb.ToString())
    return , $sections.ToArray()
}

function pocTokenize([string]$section) {
    # 区切り 1 つを部品の列にする。部品: @{ K = 種類; X = 文字 }
    #   K: lit（そのまま出す）, digit（0 # ?）, point, comma, pct, exp（E+ E- e+ e-）, slash, at, date（日付・時刻の部品）,
    #      ampm, elapsed（[h] [m] [s]）, general, fill, cond, locale
    $tokens = New-Object System.Collections.Generic.List[object]
    $s = $section
    $i = 0
    $n = $s.Length
    while ($i -lt $n) {
        $c = $s[$i]
        if ($c -eq '"') {
            $j = $s.IndexOf('"', $i + 1); if ($j -lt 0) { $j = $n }
            $quoted = $s.Substring($i + 1, $j - $i - 1)
            # " で囲んだ ¥（U+00A5）だけは、日本語の通貨記号として扱われ、テキスト保存では $ になる（実機）
            if ($quoted -ceq [string][char]0x00A5) { $quoted = '$' }
            $tokens.Add(@{ K = "lit"; X = $quoted }); $i = $j + 1; continue
        }
        if ($c -eq '\') { if ($i + 1 -lt $n) { $tokens.Add(@{ K = "lit"; X = [string]$s[$i + 1] }) }; $i += 2; continue }
        if ($c -eq '_') { $tokens.Add(@{ K = "skip"; X = $(if ($i + 1 -lt $n) { [string]$s[$i + 1] } else { "" }) }); $i += 2; continue }
        if ($c -eq '*') { $tokens.Add(@{ K = "fill"; X = $(if ($i + 1 -lt $n) { [string]$s[$i + 1] } else { "" }) }); $i += 2; continue }
        if ($c -eq '[') {
            $j = $s.IndexOf(']', $i); if ($j -lt 0) { $j = $n - 1 }
            $inner = $s.Substring($i + 1, $j - $i - 1)
            $i = $j + 1
            if ($inner -match '^(?i)(h+|m+|s+)$') { $tokens.Add(@{ K = "elapsed"; X = $inner.ToLowerInvariant() }); continue }
            if ($inner -match '^(<=|>=|<>|<|>|=)\s*(-?[0-9.]+(?:[eE][+-]?\d+)?)$') { $tokens.Add(@{ K = "cond"; Op = $Matches[1]; V = [double]::Parse($Matches[2], [Globalization.CultureInfo]::InvariantCulture) }); continue }
            if ($inner.StartsWith('$')) {
                $dash = $inner.IndexOf('-')
                $sym = if ($dash -ge 0) { $inner.Substring(1, $dash - 1) } else { $inner.Substring(1) }
                $lcid = if ($dash -ge 0) { $inner.Substring($dash + 1) } else { "" }
                if ($sym -ne "") { $tokens.Add(@{ K = "lit"; X = $sym }) }
                $tokens.Add(@{ K = "locale"; X = $lcid.ToUpperInvariant() })
                continue
            }
            if ($inner -match '^(?i)(black|blue|cyan|green|magenta|red|white|yellow|color\s*\d+)$') { continue }
            if ($inner -match '^(?i)dbnum\d$') { $tokens.Add(@{ K = "dbnum"; X = $inner }); continue }
            throw [PocUnsupported]::new("bracket", "未知の [] 部品: [$inner]")
        }
        if ($n - $i -ge 7 -and $s.Substring($i, 7) -match '^(?i)general$') { $tokens.Add(@{ K = "general" }); $i += 7; continue }
        if ($n - $i -ge 5 -and $s.Substring($i, 5) -match '^(?i)am/pm$') { $tokens.Add(@{ K = "ampm"; X = $s.Substring($i, 5) }); $i += 5; continue }
        if ($n - $i -ge 3 -and $s.Substring($i, 3) -match '^(?i)a/p$') { $tokens.Add(@{ K = "ampm"; X = $s.Substring($i, 3) }); $i += 3; continue }
        if ($c -eq '0' -or $c -eq '#' -or $c -eq '?') { $tokens.Add(@{ K = "digit"; X = [string]$c }); $i++; continue }
        if ($c -eq '.') { $tokens.Add(@{ K = "point" }); $i++; continue }
        if ($c -eq ',') { $tokens.Add(@{ K = "comma" }); $i++; continue }
        if ($c -eq '%') { $tokens.Add(@{ K = "pct" }); $i++; continue }
        if (($c -eq 'E' -or $c -eq 'e') -and $i + 1 -lt $n -and ($s[$i + 1] -eq '+' -or $s[$i + 1] -eq '-')) {
            $tokens.Add(@{ K = "exp"; X = [string]$s[$i + 1] }); $i += 2; continue
        }
        if ($c -eq '/') { $tokens.Add(@{ K = "slash" }); $i++; continue }
        if ($c -eq '@') { $tokens.Add(@{ K = "at" }); $i++; continue }
        $lower = [char]::ToLowerInvariant($c)
        if ("ymdhsgea".IndexOf($lower) -ge 0) {
            $j = $i
            while ($j -lt $n -and [char]::ToLowerInvariant($s[$j]) -eq $lower) { $j++ }
            $run = $s.Substring($i, $j - $i).ToLowerInvariant()
            if ($lower -eq 'a' -and $run.Length -lt 3) {
                $tokens.Add(@{ K = "lit"; X = $s.Substring($i, $j - $i) }); $i = $j; continue
            }
            if ($lower -eq 'e' -and $tokens.Count -gt 0 -and $tokens[$tokens.Count - 1].K -eq "digit") {
                throw [PocUnsupported]::new("exp", "E の後に符号が無い")
            }
            $tokens.Add(@{ K = "date"; X = $run }); $i = $j; continue
        }
        $tokens.Add(@{ K = "lit"; X = [string]$c }); $i++
    }
    return , $tokens.ToArray()
}

function pocIsDateSection($tokens) {
    foreach ($t in $tokens) { if ($t.K -eq "date" -or $t.K -eq "elapsed") { return $true } }
    return $false
}

function pocRoundSignificant([double]$v) {
    # Excel は有効数字 15 桁で表示する。17 桁の表現の 16・17 桁目が 50 以下なら切り捨て、51 以上なら切り上げ
    # （実機: 78738176780165.25 → .2、.75 → .7、1234567890123456 → ...460）
    if ($v -eq 0 -or [double]::IsNaN($v) -or [double]::IsInfinity($v)) { return $v }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    # .NET Framework の E16 は 15 桁で丸めてから 0 を足すため、G17（17 桁の正確な表現）から数字と桁の位置を取る
    $g = ([math]::Abs($v)).ToString("G17", $inv)
    if ($g -notmatch '^(\d+)(?:\.(\d+))?(?:E([+-]\d+))?$') { return $v }
    $digits = $Matches[1] + $Matches[2]
    $exp10 = $Matches[1].Length - 1 + $(if ($Matches[3]) { [int]$Matches[3] } else { 0 })
    $lead = $digits.Length - $digits.TrimStart("0").Length
    $digits = $digits.TrimStart("0"); $exp10 -= $lead
    $mant = $digits.PadRight(17, "0").Substring(0, 17)
    $head = [decimal]::Parse($mant.Substring(0, 15), $inv)
    $tail = [int]$mant.Substring(15, 2)
    if ($tail -gt 50) { $head += 1 }
    $shift = $exp10 - 14
    $text = $head.ToString($inv) + "E" + $shift.ToString($inv)
    $result = [double]::Parse($text, [Globalization.NumberStyles]::Float, $inv)
    if ($v -lt 0) { return -$result }
    return $result
}

function pocFormatGeneral([double]$v) {
    # 標準（General）。11 文字に収まるように丸め、収まらなければ指数にする
    if ($v -eq 0) { return "0" }
    $inv = [Globalization.CultureInfo]::InvariantCulture
    $neg = $v -lt 0
    $a = [math]::Abs($v)
    $width = 11
    if ($neg) { $width-- }
    $exp = [math]::Floor([math]::Log10($a))
    # 指数の形（d.ddddE+00）。仮数の桁を幅に収める
    $mant = $a / [math]::Pow(10, $exp)
    $expDigits = if ([math]::Abs($exp) -ge 100) { 3 } else { 2 }
    $avail = $width - (2 + $expDigits) - 2
    if ($avail -lt 0) { $avail = 0 }
    $m = [math]::Round($mant, $avail, [MidpointRounding]::AwayFromZero)
    if ($m -ge 10) { $m = $m / 10; $exp++ }
    $expText = "E" + $(if ($exp -lt 0) { "-" } else { "+" }) + ([math]::Abs($exp)).ToString(("0" * $expDigits), $inv)
    $sci = $m.ToString("0." + ("#" * [math]::Max($avail, 1)), $inv) + $expText
    $sciSig = ($m.ToString("0." + ("#" * [math]::Max($avail, 1)), $inv).Replace(".", "").TrimStart("0").TrimEnd("0")).Length
    # 固定小数点の形。幅に収まり、有効数字が指数の形より少なくならないときだけ使う
    # （実機: 0.000123456 は固定、9.80844E-09 は指数）
    $fixed = $null
    if ($a -lt 1e15) {
        $intLen = if ($exp -ge 0) { [int]$exp + 1 } else { 1 }
        $decimals = $width - $intLen - 1
        if ($decimals -lt 0) { $decimals = 0 }
        if ($decimals -gt 27) { $decimals = 27 }
        $r = [math]::Round([decimal]$a, $decimals, [MidpointRounding]::AwayFromZero)
        $text = $r.ToString("0." + ("#" * [math]::Max($decimals, 1)), $inv)
        # 丸めで値が変わらない（固定で正確に出せる）なら固定。変わるなら、出せる桁の数（小数点の後の先頭の 0 を除いた桁）が
        # 指数の形の桁の数（1 + 小数の桁）以上のときだけ固定（実機: 0.000123456 と 1E-05 は固定、4.3344E-05 は指数）
        $exact = ($r -eq [decimal]$a)
        $leadZeros = 0
        if ($exp -lt 0) { $leadZeros = - [int]$exp - 1 }
        $positions = $intLen + $decimals - $(if ($exp -lt 0) { 1 + $leadZeros } else { 0 })
        if ($text.Length -le $width -and $r -ne 0 -and ($exact -or $positions -ge ($avail + 1))) { $fixed = $text }
    }
    $text = if ($null -ne $fixed) { $fixed } else { $sci }
    return $(if ($neg) { "-" + $text } else { $text })
}

function pocSerialToParts([double]$serial, [bool]$date1904, [int]$fracDigits) {
    # シリアル値を年月日・時分秒・曜日に分ける。秒の下は $fracDigits 桁に丸める
    $scale = [math]::Pow(10, $fracDigits)
    $ticks = [math]::Round($serial * 86400 * $scale, [MidpointRounding]::AwayFromZero)
    $dayUnits = 86400 * $scale
    $days = [math]::Floor($ticks / $dayUnits)
    $rest = $ticks - $days * $dayUnits
    $secFrac = $rest / $scale
    $totalSec = [math]::Floor($secFrac)
    $sub = $rest - $totalSec * $scale
    $p = @{ Days = $days; Hour = [int][math]::Floor($totalSec / 3600); Minute = [int][math]::Floor(($totalSec % 3600) / 60); Second = [int]($totalSec % 60); Sub = [long]$sub; TotalSeconds = $days * 86400 + $totalSec }
    if ($days -gt 2958465) {
        # 経過時間だけの書式で、日付にできないほど大きい値
        $p.Year = 0; $p.Month = 1; $p.Day = 1; $p.Dow = 0; $p.Date = [datetime]::MaxValue
    } elseif ($date1904) {
        $d = ([datetime]"1904-01-01").AddDays($days)
        $p.Year = $d.Year; $p.Month = $d.Month; $p.Day = $d.Day; $p.Dow = [int]$d.DayOfWeek; $p.Date = $d
    } elseif ($days -eq 60) {
        $p.Year = 1900; $p.Month = 2; $p.Day = 29; $p.Dow = 3; $p.Date = [datetime]"1900-02-28"
    } elseif ($days -eq 0) {
        $p.Year = 1900; $p.Month = 1; $p.Day = 0; $p.Dow = 6; $p.Date = [datetime]"1899-12-31"
    } else {
        $d = if ($days -lt 60) { ([datetime]"1899-12-31").AddDays($days) } else { ([datetime]"1899-12-30").AddDays($days) }
        $p.Year = $d.Year; $p.Month = $d.Month; $p.Day = $d.Day; $p.Dow = [int](($days + 6) % 7); $p.Date = $d
    }
    return $p
}

function pocFormatDate([double]$v, $tokens, [bool]$date1904) {
    # 負・範囲外の扱いは呼び手（pocWithSign）が決める
    $inv = [Globalization.CultureInfo]::InvariantCulture
    # 秒の下の桁数（s の直後の .0）
    $frac = 0
    for ($k = 0; $k -lt $tokens.Count; $k++) {
        if ($tokens[$k].K -eq "point") {
            $cnt = 0; $j = $k + 1
            while ($j -lt $tokens.Count -and $tokens[$j].K -eq "digit" -and $tokens[$j].X -eq "0") { $cnt++; $j++ }
            if ($cnt -gt $frac) { $frac = $cnt }
        }
    }
    $p = pocSerialToParts $v $date1904 $frac
    $hasAmPm = $false
    foreach ($t in $tokens) { if ($t.K -eq "ampm") { $hasAmPm = $true } }
    # m を月か分かに決める: 直前の日付の部品が h か、直後の日付の部品が s なら分
    $kinds = New-Object string[] $tokens.Count
    for ($k = 0; $k -lt $tokens.Count; $k++) {
        $t = $tokens[$k]
        if ($t.K -ne "date" -or $t.X[0] -ne 'm') { continue }
        $prev = $null
        for ($j = $k - 1; $j -ge 0; $j--) { if ($tokens[$j].K -eq "date" -or $tokens[$j].K -eq "elapsed") { $prev = $tokens[$j]; break } }
        $next = $null
        for ($j = $k + 1; $j -lt $tokens.Count; $j++) { if ($tokens[$j].K -eq "date" -or $tokens[$j].K -eq "elapsed") { $next = $tokens[$j]; break } }
        $isMinute = ($t.X.Length -le 2) -and (($null -ne $prev -and $prev.X[0] -eq 'h') -or ($null -ne $next -and $next.X[0] -eq 's'))
        $kinds[$k] = if ($isMinute) { "minute" } else { "month" }
    }
    $era = $null
    foreach ($e in $script:pocEras) { if ($p.Date -ge $e.Start) { $era = $e; break } }
    $sb = New-Object System.Text.StringBuilder
    $skipDigits = $false
    for ($k = 0; $k -lt $tokens.Count; $k++) {
        $t = $tokens[$k]
        switch ($t.K) {
            "lit" { [void]$sb.Append($t.X) }
            "skip" { [void]$sb.Append(" ") }
            "fill" { }
            "locale" { }
            "cond" { }
            "point" {
                # 秒の下
                $cnt = 0; $j = $k + 1
                while ($j -lt $tokens.Count -and $tokens[$j].K -eq "digit") { $cnt++; $j++ }
                if ($cnt -gt 0) {
                    $subText = $p.Sub.ToString(("0" * $frac), $inv).Substring(0, $cnt)
                    [void]$sb.Append("." + $subText); $k = $j - 1
                } else { [void]$sb.Append(".") }
            }
            "digit" { throw [PocUnsupported]::new("datedigit", "日付の書式に数字の部品") }
            "comma" { [void]$sb.Append(",") }
            "slash" { [void]$sb.Append("/") }
            "ampm" {
                $pm = $p.Hour -ge 12
                if ($t.X.Length -eq 5) {
                    $am = $t.X.Substring(0, 2); $pmText = $t.X.Substring(3, 2)
                    [void]$sb.Append($(if ($pm) { $pmText } else { $am }))
                } else {
                    [void]$sb.Append($(if ($pm) { $t.X.Substring(2, 1) } else { $t.X.Substring(0, 1) }))
                }
            }
            "elapsed" {
                $len = $t.X.Length
                $val = switch ($t.X[0]) { 'h' { [math]::Floor($p.TotalSeconds / 3600) } 'm' { [math]::Floor($p.TotalSeconds / 60) } 's' { $p.TotalSeconds } }
                [void]$sb.Append(([decimal]$val).ToString(("0" * $len), $inv))
            }
            "date" {
                $x = $t.X
                switch ($x[0]) {
                    'y' { if ($x.Length -le 2) { [void]$sb.Append(($p.Year % 100).ToString("00", $inv)) } else { [void]$sb.Append($p.Year.ToString("0000", $inv)) } }
                    'm' {
                        if ($kinds[$k] -eq "minute") { [void]$sb.Append($p.Minute.ToString(("0" * $x.Length), $inv)) }
                        elseif ($x.Length -le 2) { [void]$sb.Append($p.Month.ToString(("0" * $x.Length), $inv)) }
                        elseif ($x.Length -eq 3) { [void]$sb.Append($script:pocMonthsShort[$p.Month - 1]) }
                        elseif ($x.Length -eq 5) { [void]$sb.Append($script:pocMonthsShort[$p.Month - 1].Substring(0, 1)) }
                        else { [void]$sb.Append($script:pocMonthsLong[$p.Month - 1]) }
                    }
                    'd' {
                        if ($x.Length -le 2) { [void]$sb.Append($p.Day.ToString(("0" * $x.Length), $inv)) }
                        elseif ($x.Length -eq 3) { [void]$sb.Append($script:pocDaysShort[$p.Dow]) }
                        else { [void]$sb.Append($script:pocDaysLong[$p.Dow]) }
                    }
                    'h' {
                        $h = $p.Hour
                        if ($hasAmPm) { $h = $h % 12; if ($h -eq 0) { $h = 12 } }
                        [void]$sb.Append($h.ToString(("0" * [math]::Min($x.Length, 2)), $inv))
                    }
                    's' { [void]$sb.Append($p.Second.ToString(("0" * [math]::Min($x.Length, 2)), $inv)) }
                    'a' { if ($x.Length -eq 3) { [void]$sb.Append($script:pocDaysJa[$p.Dow]) } else { [void]$sb.Append($script:pocDaysJa[$p.Dow] + "曜日") } }
                    'g' {
                        if ($null -eq $era) { throw [PocUnsupported]::new("era", "明治より前の和暦") }
                        if ($x.Length -eq 1) { [void]$sb.Append($era.G) } elseif ($x.Length -eq 2) { [void]$sb.Append($era.GG) } else { [void]$sb.Append($era.GGG) }
                    }
                    'e' {
                        if ($null -eq $era) { throw [PocUnsupported]::new("era", "明治より前の和暦") }
                        $ey = $p.Year - $era.Start.Year + 1
                        [void]$sb.Append($ey.ToString(("0" * [math]::Min($x.Length, 2)), $inv))
                    }
                }
            }
            "general" { throw [PocUnsupported]::new("dategeneral", "日付の書式に General") }
            "at" { throw [PocUnsupported]::new("dateat", "日付の書式に @") }
            "pct" { [void]$sb.Append("%") }
            "exp" { throw [PocUnsupported]::new("dateexp", "日付の書式に E") }
        }
    }
    return $sb.ToString()
}

function pocRenderNumberTokens([double]$a, $tokens) {
    # 符号を除いた値 $a を、数値の部品の列で文字にする
    $inv = [Globalization.CultureInfo]::InvariantCulture
    # 位置を調べる
    $pointAt = -1; $expAt = -1; $slashAt = -1
    $digitIdx = New-Object System.Collections.Generic.List[int]
    $pct = 0
    for ($k = 0; $k -lt $tokens.Count; $k++) {
        $t = $tokens[$k]
        if ($t.K -eq "point" -and $pointAt -lt 0 -and $expAt -lt 0) { $pointAt = $k }
        if ($t.K -eq "exp" -and $expAt -lt 0) { $expAt = $k }
        if ($t.K -eq "slash") { $slashAt = $k }
        if ($t.K -eq "pct") { $pct++ }
        if ($t.K -eq "digit") { $digitIdx.Add($k) }
    }
    if ($slashAt -ge 0) { return (pocRenderFraction $a $tokens $slashAt) }
    $mantEnd = if ($expAt -ge 0) { $expAt } else { $tokens.Count }
    $intEnd = if ($pointAt -ge 0) { $pointAt } else { $mantEnd }
    # 整数の部分の桁の部品と、桁区切り・千単位の , を数える
    $lastIntDigit = -1; $firstIntDigit = -1
    for ($k = 0; $k -lt $intEnd; $k++) { if ($tokens[$k].K -eq "digit") { if ($firstIntDigit -lt 0) { $firstIntDigit = $k }; $lastIntDigit = $k } }
    $grouping = $false; $scaleCommas = 0
    for ($k = 0; $k -lt $mantEnd; $k++) {
        if ($tokens[$k].K -ne "comma") { continue }
        if ($k -gt $firstIntDigit -and $k -lt $lastIntDigit -and $firstIntDigit -ge 0) { $grouping = $true; continue }
        # 桁の部品の直後に続く , は千単位
        $j = $k - 1
        while ($j -ge 0 -and $tokens[$j].K -eq "comma") { $j-- }
        if ($j -ge 0 -and $tokens[$j].K -eq "digit" -and ($k + 1 -ge $mantEnd -or $tokens[$k + 1].K -ne "digit")) { $scaleCommas++ ; continue }
    }
    $fracPlaces = New-Object System.Collections.Generic.List[string]
    if ($pointAt -ge 0) { for ($k = $pointAt + 1; $k -lt $mantEnd; $k++) { if ($tokens[$k].K -eq "digit") { $fracPlaces.Add($tokens[$k].X) } } }
    $intPlaces = 0
    for ($k = 0; $k -lt $intEnd; $k++) { if ($tokens[$k].K -eq "digit") { $intPlaces++ } }

    $v = $a * [math]::Pow(100, $pct) / [math]::Pow(1000, $scaleCommas)
    $expText = $null
    $zeroFillInt = $false
    if ($expAt -ge 0) {
        $e = 0
        $hasHash = $false
        for ($k = 0; $k -lt $intEnd; $k++) { if ($tokens[$k].K -eq "digit" -and $tokens[$k].X -eq "#") { $hasHash = $true } }
        if ($v -eq 0) { $zeroFillInt = $true }
        else {
            for ($pass = 0; $pass -lt 2; $pass++) {
                $e = [int][math]::Floor([math]::Log10($v))
                if ($intPlaces -gt 1 -and $hasHash) { $e = [int]([math]::Floor($e / $intPlaces) * $intPlaces) }
                elseif ($intPlaces -gt 1) { $e = $e - ($intPlaces - 1) }
                $m = $v / [math]::Pow(10, $e)
                $rounded = [math]::Round($m, $fracPlaces.Count, [MidpointRounding]::AwayFromZero)
                $limit = if ($hasHash) { [math]::Pow(10, $intPlaces) } else { [math]::Pow(10, [math]::Max($intPlaces, 1)) }
                if ($rounded -lt $limit) { break }
                $v = $rounded * [math]::Pow(10, $e)
            }
        }
        $v = $v / [math]::Pow(10, $e)
        $expDigits = 0; $expSign = $tokens[$expAt].X
        for ($k = $expAt + 1; $k -lt $tokens.Count; $k++) { if ($tokens[$k].K -eq "digit") { $expDigits++ } }
        $expText = $(if ($e -lt 0) { "-" } elseif ($expSign -eq "+") { "+" } else { "" }) + ([math]::Abs($e)).ToString(("0" * [math]::Max($expDigits, 1)), $inv)
    }
    # 丸め（decimal で。大きすぎる値は double のまま）
    $intDigits = ""; $fracDigits = ""
    if ($v -lt 7.9e27) {
        $r = [math]::Round([decimal]$v, [math]::Min($fracPlaces.Count, 28), [MidpointRounding]::AwayFromZero)
        $text = $r.ToString("F" + $fracPlaces.Count, $inv)
    } else {
        $text = $v.ToString("F" + $fracPlaces.Count, $inv)
    }
    $parts = $text.Split(".")
    $intDigits = $parts[0].TrimStart("0")
    if ($parts.Count -gt 1) { $fracDigits = $parts[1] }

    $sb = New-Object System.Text.StringBuilder
    # 整数の部分: 部品を右から埋める
    $intTokens = @($tokens[0..([math]::Max($intEnd - 1, 0))])
    if ($intEnd -eq 0) { $intTokens = @() }
    $out = New-Object string[] $intTokens.Count
    $di = $intDigits.Length - 1
    $placeSeen = 0
    for ($k = $intTokens.Count - 1; $k -ge 0; $k--) {
        $t = $intTokens[$k]
        if ($t.K -ne "digit") { continue }
        $placeSeen++
        $isFirst = ($k -eq $firstIntDigit)
        $fillChar = if ($zeroFillInt) { "0" } else { switch ($t.X) { "0" { "0" } "?" { " " } default { "" } } }
        if ($isFirst) {
            if ($di -ge 0) { $out[$k] = $intDigits.Substring(0, $di + 1); $di = -1 }
            else { $out[$k] = $fillChar }
        } else {
            if ($di -ge 0) { $out[$k] = [string]$intDigits[$di]; $di-- }
            else { $out[$k] = $fillChar }
        }
    }
    # 桁区切り: 桁の部品の出力をつなげ、数字に 3 桁ごとの , を入れる（間に文字の部品が無い前提）
    $hasLitInside = $false
    for ($k = $firstIntDigit; $k -ge 0 -and $k -le $lastIntDigit; $k++) { if ($intTokens[$k].K -eq "lit") { $hasLitInside = $true } }
    if ($grouping -and $hasLitInside) { throw [PocUnsupported]::new("grouplit", "桁区切りと文字の部品が混ざる") }
    for ($k = 0; $k -lt $intTokens.Count; $k++) {
        $t = $intTokens[$k]
        if ($t.K -eq "digit") {
            if ($grouping -and $k -eq $firstIntDigit) {
                $joined = ""
                for ($j = $firstIntDigit; $j -le $lastIntDigit; $j++) { if ($intTokens[$j].K -eq "digit") { $joined += $out[$j] } }
                $digitsOnly = $joined.TrimStart(" ")
                $pad = $joined.Substring(0, $joined.Length - $digitsOnly.Length)
                $g = New-Object System.Text.StringBuilder
                for ($q = 0; $q -lt $digitsOnly.Length; $q++) {
                    if ($q -gt 0 -and (($digitsOnly.Length - $q) % 3) -eq 0) { [void]$g.Append(",") }
                    [void]$g.Append($digitsOnly[$q])
                }
                [void]$sb.Append($pad + $g.ToString())
                $k = $lastIntDigit
                continue
            }
            [void]$sb.Append($out[$k])
        } else {
            [void]$sb.Append((pocRenderLiteralToken $t))
        }
    }
    # 小数の部分
    if ($pointAt -ge 0) {
        [void]$sb.Append(".")
        $fracOut = New-Object string[] $fracPlaces.Count
        $trailing = $true
        for ($q = $fracPlaces.Count - 1; $q -ge 0; $q--) {
            $d = [string]$fracDigits[$q]
            if ($trailing -and $d -eq "0" -and $fracPlaces[$q] -ne "0") {
                $fracOut[$q] = $(if ($fracPlaces[$q] -eq "?") { " " } else { "" })
            } else { $trailing = $false; $fracOut[$q] = $d }
        }
        $q = 0
        for ($k = $pointAt + 1; $k -lt $mantEnd; $k++) {
            $t = $tokens[$k]
            if ($t.K -eq "digit") { [void]$sb.Append($fracOut[$q]); $q++ } else { [void]$sb.Append((pocRenderLiteralToken $t)) }
        }
    }
    if ($expAt -ge 0) {
        [void]$sb.Append($(if ($tokens[$expAt].X -eq "+" -or $tokens[$expAt].X -eq "-") { "E" } else { "E" }))
        [void]$sb.Append($expText)
        $seenExpDigit = $false
        for ($k = $expAt + 1; $k -lt $tokens.Count; $k++) {
            $t = $tokens[$k]
            if ($t.K -eq "digit") { continue }
            [void]$sb.Append((pocRenderLiteralToken $t))
        }
    }
    return $sb.ToString()
}

function pocRenderFraction([double]$a, $tokens, [int]$slashAt) {
    # 分数。部品の並び: [整数の桁] [文字] [分子の桁] / [分母の桁か数字]
    $inv = [Globalization.CultureInfo]::InvariantCulture
    # 分子の桁: / の直前に連続する桁。分母: / の直後に連続する桁
    $numStart = $slashAt
    while ($numStart -gt 0 -and $tokens[$numStart - 1].K -eq "digit") { $numStart-- }
    $denEnd = $slashAt + 1
    while ($denEnd -lt $tokens.Count -and ($tokens[$denEnd].K -eq "digit" -or ($tokens[$denEnd].K -eq "lit" -and $tokens[$denEnd].X -match '^\d+$'))) { $denEnd++ }
    $numPlaces = @($tokens[$numStart..($slashAt - 1)] | ForEach-Object { $_.X })
    $denPlaces = @(); if ($denEnd -gt $slashAt + 1) { $denPlaces = @($tokens[($slashAt + 1)..($denEnd - 1)] | ForEach-Object { $_.X }) }
    $intIdx = @(); for ($k = 0; $k -lt $numStart; $k++) { if ($tokens[$k].K -eq "digit") { $intIdx += $k } }
    $fixedDen = 0
    if ($denPlaces.Count -gt 0 -and ($denPlaces -join "") -match '^[1-9][0-9]*$') { $fixedDen = [int]($denPlaces -join "") }
    if ($numPlaces.Count -eq 0) { throw [PocUnsupported]::new("fraction", "分子の桁が無い分数") }
    $hasInt = $intIdx.Count -gt 0
    if ($a -ge 7.9e27) { throw [PocUnsupported]::new("fractionlarge", "整数の部分が大きい分数") }
    # 整数の部分は 15 桁に丸めた値の整数、分数の部分は丸める前の小数（実機: 276980780892530.81 → 276980780892531 4/5）
    $whole = if ($hasInt) { [math]::Floor((pocRoundSignificant $a)) } else { 0 }
    $frac = if ($hasInt) { $a - [math]::Floor($a) } else { $a }
    $bestN = 0; $bestD = 1
    if ($fixedDen -gt 0) { $bestD = $fixedDen; $bestN = [math]::Round($frac * $fixedDen, [MidpointRounding]::AwayFromZero) }
    else {
        # 連分数の近似分数（収束子）のうち、分母が桁に収まる最後のもの（実機: 0.098 は 1/9 でなく 0）
        $maxD = [int][math]::Pow(10, $denPlaces.Count) - 1
        $h0 = 0; $h1 = 1; $k0 = 1; $k1 = 0
        $x = $frac
        $bestN = 0; $bestD = 1
        for ($step = 0; $step -lt 64; $step++) {
            $ai = [math]::Floor($x)
            $h2 = $ai * $h1 + $h0; $k2 = $ai * $k1 + $k0
            if ($k2 -gt $maxD) { break }
            $bestN = $h2; $bestD = $k2
            $h0 = $h1; $h1 = $h2; $k0 = $k1; $k1 = $k2
            $rest = $x - $ai
            if ($rest -lt 1e-12) { break }
            $x = 1 / $rest
        }
    }
    if ($hasInt -and $bestN -ge $bestD) { $whole += [math]::Floor($bestN / $bestD); $bestN = $bestN % $bestD }
    # 整数の部品の無い分数で分子が大きいと、Excel は # で埋める（境目は未確認。4938/4 は出て 182635/4 は # だった）
    if (-not $hasInt -and $bestN -ge 100000) { throw [PocUnsupported]::new("fractionlarge", "分子の大きい仮分数") }
    $sb = New-Object System.Text.StringBuilder
    $fracWidth = $numPlaces.Count + 1 + $denPlaces.Count
    $showFraction = ($bestN -ne 0) -or -not $hasInt
    # 整数の部分
    for ($k = 0; $k -lt $numStart; $k++) {
        $t = $tokens[$k]
        if ($t.K -eq "digit") {
            if ($k -eq $intIdx[0]) {
                $text = if ($whole -ne 0) { ([decimal]$whole).ToString($inv) } elseif (-not $showFraction) { "0" } else { switch ($t.X) { "0" { "0" } "?" { " " } default { "" } } }
                [void]$sb.Append($text)
            }
        } else { [void]$sb.Append((pocRenderLiteralToken $t)) }
    }
    if (-not $showFraction) {
        [void]$sb.Append(" " * $fracWidth)
    } else {
        $nText = ([long]$bestN).ToString($inv)
        if ($nText.Length -lt $numPlaces.Count) {
            $padN = ""
            for ($q = 0; $q -lt $numPlaces.Count - $nText.Length; $q++) { $padN += switch ($numPlaces[$q]) { "0" { "0" } "?" { " " } default { "" } } }
            $nText = $padN + $nText
        }
        $dText = ([long]$bestD).ToString($inv)
        if ($fixedDen -eq 0 -and $dText.Length -lt $denPlaces.Count) {
            $padD = ""
            for ($q = $dText.Length; $q -lt $denPlaces.Count; $q++) { $padD += switch ($denPlaces[$q]) { "0" { "0" } "?" { " " } default { "" } } }
            $dText = $dText + $padD
        }
        [void]$sb.Append($nText + "/" + $dText)
    }
    for ($k = $denEnd; $k -lt $tokens.Count; $k++) { [void]$sb.Append((pocRenderLiteralToken $tokens[$k])) }
    return $sb.ToString()
}

function pocRenderLiteralToken($t) {
    switch ($t.K) {
        "lit" { return $t.X }
        "skip" { return " " }
        "fill" { return "" }
        "locale" { return "" }
        "cond" { return "" }
        "pct" { return "%" }
        "comma" { return "" }
        "point" { return "." }
        "general" { throw [PocUnsupported]::new("generalmix", "General と他の部品が混ざる") }
        "at" { return "" }
        "date" { throw [PocUnsupported]::new("datemix", "日付と数値の部品が混ざる") }
        default { return "" }
    }
}

function pocParseFormat([string]$code) {
    if ($script:pocFormatCache.ContainsKey($code)) { return , $script:pocFormatCache[$code] }
    $sections = pocSplitSections $code
    $parsed = New-Object System.Collections.Generic.List[object]
    foreach ($s in $sections) {
        $tokens = pocTokenize $s
        # システムの長い日付（[$-F800]）と時刻（[$-F400]）は、書式の残りを無視し、Windows の地域の設定の形で出る。
        # 実機（日本語の Windows の既定）で yyyy年M月d日 と H:mm:ss だった。PC の設定に依存する
        foreach ($t in $tokens) {
            if ($t.K -eq "locale" -and $t.X -eq "F800") { $tokens = pocTokenize 'yyyy"年"m"月"d"日"'; $script:pocUsedSystemFormat = $true; break }
            if ($t.K -eq "locale" -and $t.X -eq "F400") { $tokens = pocTokenize 'h:mm:ss'; $script:pocUsedSystemFormat = $true; break }
        }
        $cond = $null
        foreach ($t in $tokens) { if ($t.K -eq "cond") { $cond = $t } }
        $hasAt = $false
        foreach ($t in $tokens) { if ($t.K -eq "at") { $hasAt = $true } }
        $parsed.Add(@{ Tokens = $tokens; IsDate = (pocIsDateSection $tokens); Cond = $cond; HasAt = $hasAt; Raw = $s })
    }
    $array = $parsed.ToArray()
    $script:pocFormatCache[$code] = $array
    return , $array
}

function pocTestCond($cond, [double]$v) {
    switch ($cond.Op) {
        "<" { return $v -lt $cond.V } "<=" { return $v -le $cond.V } ">" { return $v -gt $cond.V }
        ">=" { return $v -ge $cond.V } "=" { return $v -eq $cond.V } "<>" { return $v -ne $cond.V }
    }
    return $false
}

$script:pocKanjiDigits = @{
    1 = @("〇", "一", "二", "三", "四", "五", "六", "七", "八", "九")
    2 = @("〇", "壱", "弐", "参", "四", "伍", "六", "七", "八", "九")
    3 = @("０", "１", "２", "３", "４", "５", "６", "７", "８", "９")
}

function pocMapDigits([string]$text, [int]$kind) {
    # 数字を 1 文字ずつ漢数字（全角）にする。符号・区切り・小数点はそのまま
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $text.ToCharArray()) {
        $code = [int]$ch
        if ($code -ge 48 -and $code -le 57) { [void]$sb.Append($script:pocKanjiDigits[$kind][$code - 48]) } else { [void]$sb.Append($ch) }
    }
    return $sb.ToString()
}

function pocKanjiPositional([double]$a, [int]$kind) {
    # [DBNum1～3] の General: 整数の部分を位取り（千百十・万億兆）で、小数の部分を 1 文字ずつ出す。有効数字 15 桁で指数にしない
    $digits = $script:pocKanjiDigits[$kind]
    $small = if ($kind -eq 2) { @("", "拾", "百", "阡") } else { @("", "十", "百", "千") }
    $big = if ($kind -eq 2) { @("", "萬", "億", "兆", "京") } else { @("", "万", "億", "兆", "京") }
    $text = ([decimal](pocRoundSignificant $a)).ToString([Globalization.CultureInfo]::InvariantCulture)
    $parts = $text.Split(".")
    $int = $parts[0].TrimStart("0")
    $sb = New-Object System.Text.StringBuilder
    if ($int -eq "") { [void]$sb.Append($digits[0]) }
    else {
        $groups = [math]::Ceiling($int.Length / 4)
        $int = $int.PadLeft($groups * 4, "0")
        for ($g = 0; $g -lt $groups; $g++) {
            $chunk = $int.Substring($g * 4, 4)
            if ($chunk -eq "0000") { continue }
            for ($q = 0; $q -lt 4; $q++) {
                $d = [int]$chunk[$q] - 48
                if ($d -eq 0) { continue }
                $unit = $small[3 - $q]
                # 一 は 十・百・千 の前では書かない（DBNum1・DBNum3）。DBNum2 は 壱 を書く
                if (-not ($d -eq 1 -and $unit -ne "" -and $kind -ne 2)) { [void]$sb.Append($digits[$d]) }
                [void]$sb.Append($unit)
            }
            [void]$sb.Append($big[$groups - 1 - $g])
        }
    }
    if ($parts.Count -gt 1) { [void]$sb.Append("." + (pocMapDigits $parts[1] $kind)) }
    return $sb.ToString()
}

function pocRenderSectionNumber($section, [double]$a, [bool]$date1904) {
    $tokens = $section.Tokens
    if ($tokens.Count -eq 0) { return "" }
    $dbnum = 0
    foreach ($t in $tokens) { if ($t.K -eq "dbnum") { $dbnum = [int]$t.X.Substring(5) } }
    if ($dbnum -gt 0) {
        if ($dbnum -gt 3) { throw [PocUnsupported]::new("dbnum", "[DBNum$dbnum]") }
        $rest = @($tokens | Where-Object { $_.K -ne "dbnum" -and $_.K -ne "locale" })
        $plain = @{ Tokens = $rest; IsDate = $section.IsDate; Cond = $section.Cond; HasAt = $section.HasAt }
        $isGeneral = ($rest.Count -eq 1 -and $rest[0].K -eq "general")
        if ($isGeneral) { return (pocKanjiPositional $a $dbnum) }
        if ($section.IsDate) {
            # 日付は DBNum3（全角の数字）だけ確かめた。DBNum1・2 は部品ごとに位取りと 1 文字ずつが混ざるため未対応
            if ($dbnum -ne 3) { throw [PocUnsupported]::new("dbnumdate", "[DBNum$dbnum] の日付") }
            return (pocMapDigits (pocRenderSectionNumber $plain $a $date1904) 3)
        }
        foreach ($t in $rest) { if ($t.K -eq "general" -or $t.K -eq "exp" -or $t.K -eq "slash") { throw [PocUnsupported]::new("dbnummix", "[DBNum] と標準・指数・分数") } }
        return (pocMapDigits (pocRenderSectionNumber $plain $a $date1904) $dbnum)
    }
    $isGeneral = $false
    foreach ($t in $tokens) { if ($t.K -eq "general") { $isGeneral = $true } }
    if ($isGeneral) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($t in $tokens) { if ($t.K -eq "general") { [void]$sb.Append((pocFormatGeneral $a)) } else { [void]$sb.Append((pocRenderLiteralToken $t)) } }
        return $sb.ToString()
    }
    if ($section.IsDate) { return (pocFormatDate $a $tokens $date1904) }
    $hasDigit = $false
    foreach ($t in $tokens) { if ($t.K -eq "digit") { $hasDigit = $true } }
    if (-not $hasDigit) {
        $sb = New-Object System.Text.StringBuilder
        foreach ($t in $tokens) { [void]$sb.Append((pocRenderLiteralToken $t)) }
        return $sb.ToString()
    }
    return (pocRenderNumberTokens $a $tokens)
}

function pocFormatNumber([double]$v, [string]$code, [bool]$date1904) {
    $sections = pocParseFormat $code
    # 有効数字 15 桁への丸めは数値だけ。日付・時刻は丸める前の値で計算する（実機: [h]:mm:ss.000 の 1/1000 秒が合う）
    # 分数も丸める前の値で分子・分母を決める（整数の部分だけ 15 桁に丸める。pocRenderFraction）
    $anyDate = $false
    foreach ($s in $sections) { if ($s.IsDate) { $anyDate = $true }; foreach ($t in $s.Tokens) { if ($t.K -eq "slash") { $anyDate = $true } } }
    if (-not $anyDate) { $v = pocRoundSignificant $v }
    $hasCond = $false
    foreach ($s in $sections) { if ($null -ne $s.Cond) { $hasCond = $true } }
    if ($hasCond) {
        # 条件付き: 合う最初の区切り。どれにも合わなければ、条件の無い区切り
        $chosen = $null; $chosenIndex = -1
        for ($q = 0; $q -lt [math]::Min($sections.Count, 3); $q++) {
            $s = $sections[$q]
            if ($null -ne $s.Cond -and (pocTestCond $s.Cond $v)) { $chosen = $s; $chosenIndex = $q; break }
        }
        if ($null -eq $chosen) {
            for ($q = 0; $q -lt [math]::Min($sections.Count, 3); $q++) { if ($null -eq $sections[$q].Cond) { $chosen = $sections[$q]; $chosenIndex = $q; break } }
        }
        if ($null -eq $chosen) { throw [PocUnsupported]::new("condnone", "どの条件にも合わない") }
        # 負号: 選んだ区切りの条件が「< 0 以下の数」「<= 0 以下の数」なら付けない（その区切りが負を受け持つ）。
        # それ以外（条件の無い区切り・[<1] など）は付ける。丸めで 0 になるなら付けない（実機）
        $signed = $v -lt 0
        if ($null -ne $chosen.Cond -and ($chosen.Cond.Op -eq "<" -or $chosen.Cond.Op -eq "<=") -and $chosen.Cond.V -le 0) { $signed = $false }
        return (pocWithSign $chosen $v $signed $date1904)
    }
    $count = $sections.Count
    # 区切りが 1 つで @ を含む書式（文字の書式）は、数値を標準の形で出す
    if ($count -eq 1 -and $sections[0].HasAt) { return (pocFormatGeneral $v) }
    if ($count -ge 4) { $count = 3 }
    if ($count -ge 3 -and $sections[2].HasAt) { $count = 2 }
    $s = $sections[0]
    if ($v -lt 0 -and $count -ge 2) { $s = $sections[1] }
    if ($v -eq 0 -and $count -ge 3) { $s = $sections[2] }
    return (pocWithSign $s $v ($v -lt 0 -and $count -lt 2) $date1904)
}

function pocIsElapsedOnly($section) {
    # 日付・時刻の部品が経過時間（[h] [m] [s]）の 1 つだけの区切り（負の値も大きい値も数として出る）
    $count = 0; $elapsed = 0
    foreach ($t in $section.Tokens) { if ($t.K -eq "date") { $count++ } elseif ($t.K -eq "elapsed") { $elapsed++ } }
    return ($count -eq 0 -and $elapsed -eq 1)
}

function pocWithSign($s, [double]$v, [bool]$signed, [bool]$date1904) {
    # 区切り $s で |v| を文字にし、$signed なら負号を付ける。日付は 1900 年起点では負・9999 年超を # にする
    $a = [math]::Abs($v)
    if ($s.IsDate -and -not (pocIsElapsedOnly $s)) {
        if ($a -ge 2958466 -or ($v -lt 0 -and -not $date1904)) { return ("#" * $script:pocHashFillLength) }
        # 1904 年起点の負の値は、負号＋絶対値の日付（実機）
        $text = pocRenderSectionNumber $s $a $date1904
        if ($v -lt 0) { return "-" + $text }
        return $text
    }
    $text = pocRenderSectionNumber $s $a $date1904
    if (-not $signed) { return $text }
    # 丸めで 0 と同じ表示になるなら負号を付けない。ただし分数は付ける（実機）
    $isFraction = $false; $hasIntBeforeSlash = $false; $seenSlash = $false
    foreach ($t in $s.Tokens) {
        if ($t.K -eq "slash") { $isFraction = $true; $seenSlash = $true }
    }
    if ($isFraction) {
        # 整数の部品があれば負号を付ける（-0 も）。分子だけの分数は、0 なら付けない
        $digitsBeforeNumerator = 0; $k = 0
        while ($k -lt $s.Tokens.Count -and $s.Tokens[$k].K -ne "slash") { $k++ }
        $j = $k - 1; while ($j -ge 0 -and $s.Tokens[$j].K -eq "digit") { $j-- }
        for ($q = 0; $q -le $j; $q++) { if ($s.Tokens[$q].K -eq "digit") { $hasIntBeforeSlash = $true } }
        if (-not $hasIntBeforeSlash -and $text -ceq (pocRenderSectionNumber $s 0 $date1904)) { return $text }
        return "-" + $text
    }
    if ($text -ceq (pocRenderSectionNumber $s 0 $date1904)) { return $text }
    return "-" + $text
}

function pocFormatText([string]$text, [string]$code) {
    $sections = pocParseFormat $code
    $textSection = $null
    if ($sections.Count -ge 4) { $textSection = $sections[3] }
    elseif ($sections.Count -eq 1 -and $sections[0].HasAt) { $textSection = $sections[0] }
    else {
        foreach ($s in $sections) { if ($s.HasAt) { throw [PocUnsupported]::new("atsection", "@ が 4 つ目以外の区切りにある") } }
        return $text
    }
    $sb = New-Object System.Text.StringBuilder
    foreach ($t in $textSection.Tokens) {
        switch ($t.K) {
            "at" { [void]$sb.Append($text) }
            "lit" { [void]$sb.Append($t.X) }
            "skip" { [void]$sb.Append(" ") }
            "fill" { }
            "locale" { }
            "cond" { }
            "dbnum" { }
            "general" { [void]$sb.Append($text) }
            "digit" { [void]$sb.Append($t.X) }
            "point" { [void]$sb.Append(".") }
            "comma" { [void]$sb.Append(",") }
            "pct" { [void]$sb.Append("%") }
            "slash" { [void]$sb.Append("/") }
            default { throw [PocUnsupported]::new("textpart", "文字の区切りに未対応の部品: $($t.K)") }
        }
    }
    return $sb.ToString()
}

function pocFormatCell($cell, [hashtable]$wb, [hashtable]$sheetInfo) {
    # セル 1 つの表示の文字を返す。値が無ければ $null
    $t = $cell.T
    if ($cell.Vm) { throw [PocUnsupported]::new("vm", "値のメタデータ（データ型・セル内の画像）") }
    if ($t -eq "s") {
        $idx = [int]$cell.V
        $text = pocDecodeEscapes $wb.SharedStrings[$idx]
        return (pocFormatText $text (pocGetFormatCode $wb.Styles $cell.S))
    }
    if ($t -eq "inlineStr") { return (pocFormatText (pocDecodeEscapes $cell.Inline) (pocGetFormatCode $wb.Styles $cell.S)) }
    if ($t -eq "str") {
        if ($null -eq $cell.V) { throw [PocUnsupported]::new("nocache", "数式の結果が無い") }
        return (pocFormatText (pocDecodeEscapes $cell.V) (pocGetFormatCode $wb.Styles $cell.S))
    }
    if ($t -eq "b") { return $(if ($cell.V -eq "1") { "TRUE" } else { "FALSE" }) }
    if ($t -eq "e") { return $cell.V }
    if ($t -eq "d") { throw [PocUnsupported]::new("tdate", "t=d のセル") }
    if ($null -eq $cell.V -or $cell.V -eq "") {
        if ($cell.F) { throw [PocUnsupported]::new("nocache", "数式の結果が無い") }
        return $null
    }
    if ($sheetInfo.ShowFormulas) { throw [PocUnsupported]::new("showformulas", "数式を表示するシート") }
    $v = [double]::Parse($cell.V, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture)
    if ($v -eq 0 -and -not $sheetInfo.ShowZeros) { return "" }
    return (pocFormatNumber $v (pocGetFormatCode $wb.Styles $cell.S) $wb.Date1904)
}
