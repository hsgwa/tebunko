# .xlsx・.xlsm の書式と、Excel に回す見込みの形を、件数だけで数える（書式の棚卸し）。Excel は使わない。
#
#   .\tools\count_xlsx_formats.ps1 -Path <フォルダかブック> [-Out <結果の TSV>]
#
# 現場のブックで、C# の読み手が受け持てる書式がどれだけを占めるかを見積もるための道具。
# 出すのは「項目・ブックの数・セルの数」だけで、セルの値・シート名・ファイル名・書式コードの中身は出さない
# （ユーザー定義の書式コードは、文字の部品（"円" など）に中身が入りうるため、部品の種類に分けて数える）。
# ブックは読み取りだけで開き、書き換えない。
#
# 項目の読み方（セルの数は、書式を当てたセルのうち値のあるもの。数式のセルも数える）:
#   全体 … ブック・読めたブック・セル・数値のセル・文字のセル
#   組み込み:<番号> … 組み込みの書式（numFmtId 0～163）を当てた数値のセル
#   ユーザー定義:<部品> … ユーザー定義の書式を当てた数値のセル（1 つの書式が複数の部品を持てば、それぞれに数える）
#   形:<名前> … Excel に回す見込みの形（ブックの数と、該当するセルの数）
param (
    [Parameter(Mandatory = $true)]
    [string[]]$Path,
    [string]$Out
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression

${volatileFunctionPattern} = '(?i)\b(RAND|RANDBETWEEN|RANDARRAY|NOW|TODAY|CELL|INFO|INDIRECT|OFFSET)\s*\('
# Excel 16 の calcId。これより前の版が保存したブックを開くと、Excel は全部の数式を計算し直す
${currentCalcId} = 191029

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

function getSheetPaths {
    # workbook.xml.rels から、ワークシートの部品のパス（xl/ からの相対を ZIP の名前にしたもの）を返す
    param ($zip)
    $rels = readEntryXml $zip "xl/_rels/workbook.xml.rels"
    if ($null -eq $rels) { return @() }
    $paths = foreach ($rel in @($rels.DocumentElement.ChildNodes)) {
        if ($rel.LocalName -ne "Relationship" -or $rel.GetAttribute("Type") -notmatch '/worksheet$') { continue }
        $target = $rel.GetAttribute("Target")
        if ($target.StartsWith("/")) { $target.TrimStart("/") } else { "xl/" + $target }
    }
    return @($paths)
}

function countBook {
    # 1 冊を数え、項目 → セルの数の hashtable を返す（ブックに当てはまる項目は 0 でも入れる）
    param ([string]$bookPath)

    $counts = @{}
    $add = { param ([string]$key, [int]$cells = 0) $counts[$key] = [int]$counts[$key] + $cells }
    $stream = [System.IO.File]::Open($bookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $head = New-Object byte[] 4
        if ($stream.Read($head, 0, 4) -lt 4 -or $head[0] -ne 0x50 -or $head[1] -ne 0x4B -or $head[2] -ne 3 -or $head[3] -ne 4) {
            & $add "形:ZIP でない（暗号化・旧形式・壊れたもの）"
            return $counts
        }
        [void]$stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        try {
            $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $true)
        } catch {
            & $add "形:ZIP でない（暗号化・旧形式・壊れたもの）"
            return $counts
        }
        try {
            $workbook = readEntryXml $zip "xl/workbook.xml"
            if ($null -eq $workbook) {
                & $add "形:ワークブックが無い"
                return $counts
            }
            if ($workbook.DocumentElement.NamespaceURI -match 'purl\.oclc\.org') { & $add "形:Strict OOXML" }
            $ns = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
            $ns.AddNamespace("x", $workbook.DocumentElement.NamespaceURI)
            $workbookPr = $workbook.SelectSingleNode("/x:workbook/x:workbookPr", $ns)
            if ($null -ne $workbookPr -and $workbookPr.GetAttribute("date1904") -match '^(1|true)$') { & $add "形:1904 年起点" }
            $calcPr = $workbook.SelectSingleNode("/x:workbook/x:calcPr", $ns)
            $calcId = if ($null -ne $calcPr) { $calcPr.GetAttribute("calcId") } else { "" }
            if ($calcId -eq "" -or [int64]$calcId -lt ${currentCalcId}) { & $add "形:calcId が無い・古い（開くと全部を計算し直す）" }
            if ($null -ne $calcPr -and $calcPr.GetAttribute("fullCalcOnLoad") -match '^(1|true)$') { & $add "形:fullCalcOnLoad" }
            & $add "全体:読めたブック"

            # 書式: cellXfs の番号 → numFmtId、numFmtId → ユーザー定義の書式コード
            $xfFormats = New-Object System.Collections.Generic.List[int]
            $customCodes = @{}
            $styles = readEntryXml $zip "xl/styles.xml"
            if ($null -ne $styles) {
                $sns = New-Object System.Xml.XmlNamespaceManager($styles.NameTable)
                $sns.AddNamespace("x", $styles.DocumentElement.NamespaceURI)
                foreach ($format in @($styles.SelectNodes("/x:styleSheet/x:numFmts/x:numFmt", $sns))) {
                    $customCodes[[int]$format.GetAttribute("numFmtId")] = $format.GetAttribute("formatCode")
                }
                foreach ($xf in @($styles.SelectNodes("/x:styleSheet/x:cellXfs/x:xf", $sns))) {
                    $id = $xf.GetAttribute("numFmtId")
                    $xfFormats.Add($(if ($id -eq "") { 0 } else { [int]$id }))
                }
                if (@($styles.SelectNodes("/x:styleSheet/x:dxfs/x:dxf/x:numFmt", $sns)).Count -gt 0) { & $add "形:条件付き書式の表示形式（dxf の numFmt）" }
            }
            $partsCache = @{}

            $settings = New-Object System.Xml.XmlReaderSettings
            $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
            foreach ($sheetPath in @(getSheetPaths $zip)) {
                $entry = $zip.GetEntry($sheetPath)
                if ($null -eq $entry) { continue }
                $sheetStream = $entry.Open()
                try {
                    $reader = [System.Xml.XmlReader]::Create($sheetStream, $settings)
                    $style = 0; $type = ""; $hasFormula = $false; $hasValue = $false; $inCell = $false; $inFormula = $false
                    while ($reader.Read()) {
                        if ($reader.NodeType -eq [System.Xml.XmlNodeType]::Element) {
                            switch ($reader.LocalName) {
                                "sheetView" { if ($reader.GetAttribute("showFormulas") -match '^(1|true)$') { & $add "形:数式を表示するシート" } }
                                "c" {
                                    $s = $reader.GetAttribute("s")
                                    $style = if ($s) { [int]$s } else { 0 }
                                    $type = [string]$reader.GetAttribute("t")
                                    if ($reader.GetAttribute("vm")) { & $add "形:値のメタデータ（vm）" 1 }
                                    if ($type -eq "d") { & $add "形:日付の型のセル（t=d）" 1 }
                                    $hasFormula = $false; $hasValue = $false
                                    $inCell = -not $reader.IsEmptyElement
                                }
                                "f" {
                                    if ($inCell) {
                                        $hasFormula = $true
                                        $inFormula = -not $reader.IsEmptyElement
                                    }
                                }
                                "v" { $hasValue = $true }
                                "is" { $hasValue = $true }
                            }
                        } elseif ($inFormula -and ($reader.NodeType -eq [System.Xml.XmlNodeType]::Text -or $reader.NodeType -eq [System.Xml.XmlNodeType]::CDATA)) {
                            if ($reader.Value -match ${volatileFunctionPattern}) { & $add "形:揮発性の関数" 1 }
                        } elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $reader.LocalName -eq "f") {
                            $inFormula = $false
                        } elseif ($reader.NodeType -eq [System.Xml.XmlNodeType]::EndElement -and $reader.LocalName -eq "c" -and $inCell) {
                            $inCell = $false
                            if ($hasFormula -and -not $hasValue) { & $add "形:数式の結果が無い" 1 }
                            if (-not $hasValue) { continue }
                            & $add "全体:セル" 1
                            if ($type -in @("s", "str", "inlineStr")) { & $add "全体:文字のセル" 1; continue }
                            if ($type -in @("b", "e")) { continue }
                            & $add "全体:数値のセル" 1
                            $formatId = if ($style -lt $xfFormats.Count) { $xfFormats[$style] } else { 0 }
                            if ($customCodes.ContainsKey($formatId)) {
                                if (-not $partsCache.ContainsKey($formatId)) { $partsCache[$formatId] = getFormatParts $customCodes[$formatId] }
                                foreach ($part in $partsCache[$formatId]) { & $add "ユーザー定義:$part" 1 }
                                & $add "全体:ユーザー定義の書式の数値のセル" 1
                            } else {
                                & $add ("組み込み:{0:D3}" -f $formatId) 1
                            }
                        }
                    }
                } finally {
                    $sheetStream.Dispose()
                }
            }
            if ($customCodes.Count -gt 0) { & $add "全体:ユーザー定義の書式（種類）" $customCodes.Count }
            return $counts
        } finally {
            $zip.Dispose()
        }
    } finally {
        $stream.Dispose()
    }
}

$books = foreach ($item in $Path) {
    $resolved = Get-Item -LiteralPath $item
    if ($resolved.PSIsContainer) {
        Get-ChildItem -LiteralPath $resolved.FullName -Recurse -File | Where-Object { $_.Extension -match '^\.(xlsx|xlsm)$' -and -not $_.Name.StartsWith('~$') } | ForEach-Object { $_.FullName }
    } else {
        $resolved.FullName
    }
}

$bookCounts = @{}
$cellCounts = @{}
$total = 0
foreach ($book in @($books)) {
    $total++
    try {
        $counts = countBook $book
    } catch {
        $counts = @{ "形:読めない（読み取りの失敗）" = 0 }
    }
    foreach ($key in $counts.Keys) {
        $bookCounts[$key] = [int]$bookCounts[$key] + 1
        $cellCounts[$key] = [int]$cellCounts[$key] + $counts[$key]
    }
}
$bookCounts["全体:ブック"] = $total
$cellCounts["全体:ブック"] = 0

$rows = foreach ($key in @($bookCounts.Keys | Sort-Object)) {
    [pscustomobject]@{ 項目 = $key; ブック = $bookCounts[$key]; セル = $cellCounts[$key] }
}
if ($Out) {
    $lines = @("項目`tブック`tセル") + @($rows | ForEach-Object { "$($_.項目)`t$($_.ブック)`t$($_.セル)" })
    [System.IO.File]::WriteAllLines($Out, [string[]]$lines, (New-Object System.Text.UTF8Encoding($true)))
}
$rows
