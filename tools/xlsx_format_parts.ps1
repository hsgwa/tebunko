# .xlsx の書式を件数で数える道具（tools\count_xlsx_formats.ps1・tools\compare_xlsx_paths.ps1）が共有する部品。使う側が dot-source する。
# 書式コード・数式は中身を返さず、種類だけを返す（道具の出力に、ブックの中身を書かないため）。

# 揮発性の関数（開くたびに Excel が計算し直す）を使う数式
${volatileFunctionPattern} = '(?i)\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|CELL|INFO|INDIRECT|OFFSET)\s*\('

function getFormatParts {
    # ユーザー定義の書式コードを、部品の種類の一覧にする（中身は返さない）。"…" と \x の中の文字は日付の部品として読まない
    param ([string]$code)

    $parts = New-Object System.Collections.Generic.List[string]
    $plain = [regex]::Replace($code, '"[^"]*"|\\.', ' ')
    $add = { param ([string]$name) if (-not $parts.Contains($name)) { $parts.Add($name) } }
    if ($code -match '"[^"]*"|\\.') { & $add "文字の部品" }
    if ($plain -match '\[\$-F800\]|\[\$-F400\]') { & $add "システムの日付時刻" }
    elseif ($plain -match '\[\$[^\]]*\]') { & $add "言語・通貨の指定" }
    if ($plain -match '(?i)\[DBNum[1-3]\]') { & $add "漢数字" }
    if ($plain -match '\[(<|>|=)[^\]]*\]') { & $add "条件" }
    if ($plain -match '(?i)\[(Red|Black|Blue|Cyan|Green|Magenta|White|Yellow|Color\s*\d+)\]') { & $add "色" }
    if ($plain -match '(?i)\[(h+|m+|s+)\]') { & $add "経過時間" }
    # 標準・指数・午前午後は、日付の部品の文字（e・a・m など）と重なるため、数えてから消す
    $noBrackets = [regex]::Replace($plain, '\[[^\]]*\]', ' ')
    if ($noBrackets -match '(?i)General') { & $add "標準" }
    if ($noBrackets -match '(?i)E[+-]') { & $add "指数" }
    if ($noBrackets -match '(?i)AM/PM|A/P') { & $add "時刻" }
    $noBrackets = $noBrackets -replace '(?i)General|E[+-]|AM/PM|A/P', ' '
    if ($noBrackets -match '(?i)[ge]') { & $add "和暦" }
    if ($noBrackets -match '(?i)(aaa|ddd|mmm)') { & $add "曜日・月名" }
    if ($noBrackets -match '(?i)[yd]' -or ($noBrackets -match '(?i)m' -and $noBrackets -notmatch '(?i)[hs]')) { & $add "日付" }
    if ($noBrackets -match '(?i)[hs]') { & $add "時刻" }
    if ($noBrackets -match '\?/|#/|\d/\d|/\?|/#') { & $add "分数" }
    if ($noBrackets -match '%') { & $add "パーセント" }
    if ($noBrackets -match '@') { & $add "文字(@)" }
    if ($noBrackets -match '\*') { & $add "埋め(*)" }
    if ($noBrackets -match '_') { & $add "空白(_)" }
    if ($noBrackets -match '[¥\$€￥]') { & $add "通貨の記号" }
    if ($noBrackets -match '[0#?],+(;|$|[^0#?,])') { & $add "千単位で割る" }
    if (($noBrackets -split ';').Count -gt 1) { & $add "区切り" }
    if ($parts.Count -eq 0) { & $add "数値だけ" }
    return , $parts.ToArray()
}

function readEntryXml {
    # ZIP のエントリを XmlDocument で読む（DTD は読まない）。無ければ $null
    param ($zip, [string]$name)
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { return $null }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $stream = $entry.Open()
    try {
        $reader = [System.Xml.XmlReader]::Create($stream, $settings)
        $document = New-Object System.Xml.XmlDocument
        $document.Load($reader)
        return $document
    } finally {
        $stream.Dispose()
    }
}
