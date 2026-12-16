# .xlsx の合成の試験ブックの山（corpus\）と、Excel の答え（save\・local\）と、全部の試験ブックの期待
# （tests\testdata\xlsx_answers\manifest.tsv）を作り直す。仕様の表は xlsx_corpus_spec.ps1、変える軸と値の一覧は
# docs\design\testing\xlsx-corpus.md。Excel（COM）の入った PC で動かす。
# 山と答えは tebunko-perfdata の xlsx_answers\ に置き、期待の表は tebunko に置く（期待は読み手と一緒に変わるため）。
# 作り直すときは、tebunko-perfdata の作業ツリーの xlsx_answers\ を -OutDir に渡し、tebunko-perfdata の PR を出してから、
# tests\testdata\xlsx_corpus.pin をその PR の最後のコミットに上げる（xlsx-corpus.md の「作り直し」）。
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests\testdata\make_xlsx_corpus.ps1 -OutDir <tebunko-perfdata>\xlsx_answers
#     -OutDir <フォルダ> … 山と答えを置くフォルダ（corpus\・save\・local\ の親）。既定はテストが読む山（getXlsxCorpusDir。環境変数
#                         TEBUNKO_XLSX_CORPUS の xlsx_answers\ か、tools\fetch_xlsx_corpus.ps1 が取ってきた work\xlsx_corpus\xlsx_answers）。
#                         corpus\ が無いフォルダには書かない（ほかの道具で作ったブックが要るため。取ってきた山か tebunko-perfdata を渡す）
#     -Only <名前>   … 名前（ワイルドカード可）に合うブックだけを作る・答えを作る（manifest は全部を書き直す）
#     -Force         … 仕様の印が前と同じでも作り直す（Excel で作るブックは中の時刻などが変わるので、要るときだけ）
#     -NoExcel       … Excel を使わない（ZIP を直に書くブックと manifest だけ。Excel で作るブック・答えは前のまま）
#     -ManifestOnly  … ブックも答えも作らず、manifest だけを書き直す
#
# 作り方:
#   - manifest のうち、前からある試験ブック（make_xlsx_answers.ps1 が作る books\・reroute\）の行は手で書いた期待なので、そのまま写す。
#     このスクリプトが書くのは合成の山（corpus/）の行だけ。
#   - ブックごとに「仕様の印」（ZIP を直に書くブックは書くバイト列、Excel で作るブックは作る手順の文、ほかの道具のブックはファイル）の
#     SHA-256 の先頭 16 桁を manifest に書く。前の manifest と印が同じで、ファイルもあるブックは作り直さない（バイナリの差分を出さない）。
#     印が変わったブックだけ、答えも作り直す。
#   - ZIP を直に書くブックは、時刻を固定し、同じ仕様なら同じバイト列になる（乱数は種を決めたもの）。docProps\core.xml を書かないので、
#     作成者名は入らない。Excel で作るブックは、一時フォルダで作って scrub_personal.ps1 で作成者名・保存先のパス・プリンターの設定・
#     コメントの作成者の表示名を取り除いてから置く（tests\testdata\README.md の「生成」）。
#   - Excel は自分で起こした 1 本だけを使い（PID を控える）、終わりにその Process だけを止める（名前では止めない）。
#     空きメモリが 1 GB を切ったら止める。
#   - Excel を起こす間だけ Office のユーザー名を test にし、止めた後に元に戻す（office_user.ps1。控えは make_xlsx_answers.ps1 と
#     同じ %TEMP%\tebunko_xlsx_answers_office_user.json）。Application.UserName には書かない（レジストリに残るため）。
# Windows PowerShell（.NET Framework）だけで動かす。ZIP の圧縮（DeflateStream）の実装が .NET の版で違い、PowerShell 7 で作ると
# 同じ仕様でもバイト列が変わって、全部のブックの仕様の印が変わってしまうため。
#Requires -PSEdition Desktop
param (
    [string]$OutDir = "",
    [string[]]$Only = @(),
    [switch]$Force,
    [switch]$NoExcel,
    [switch]$ManifestOnly
)

$ErrorActionPreference = "Stop"
Set-StrictMode -Version 2
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
. "$PSScriptRoot\xlsx_answers_lib.ps1"
. "$PSScriptRoot\..\..\tools\fetch_xlsx_corpus.ps1"

if (-not $OutDir) { $OutDir = getXlsxCorpusDir }
$corpusDir = Join-Path $OutDir "corpus"
# 期待の表は、前からある試験ブックの行も含めて tebunko の tests\testdata\xlsx_answers\manifest.tsv に置く
$manifestPath = Join-Path $PSScriptRoot "xlsx_answers\manifest.tsv"
$corpusUtf8 = New-Object System.Text.UTF8Encoding($false)
$corpusInvariant = [System.Globalization.CultureInfo]::InvariantCulture
$nsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$nsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$nsPkgRel = "http://schemas.openxmlformats.org/package/2006/relationships"
$relBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n"
# 作り方を変えたら上げる（全部のブックの印が変わり、作り直される）。Excel で作るブックの印は作る手順の文だけなので、手順が使う
# 共通の関数（getCorpusSalesRows・setCorpusValues・newCorpusExcelBook など）を変えたときも上げる（手順の文は変わらず、作り直されないため）
$corpusMakerVersion = "1"
$corpusMinFreeMB = 1024

# ---------------------------------------------------------------- ZIP を直に書く

function getCrc32 {
    # CRC-32（ZIP の検査値）。ZipArchive に 1 つ書かせて、中央ディレクトリから読む（PowerShell で 1 バイトずつ計算すると遅いため）
    param ([byte[]]$data)
    $memory = New-Object System.IO.MemoryStream
    $zip = New-Object System.IO.Compression.ZipArchive($memory, [System.IO.Compression.ZipArchiveMode]::Create, $true)
    $stream = $zip.CreateEntry("x", [System.IO.Compression.CompressionLevel]::NoCompression).Open()
    $stream.Write($data, 0, $data.Length)
    $stream.Dispose()
    $zip.Dispose()
    $bytes = $memory.ToArray()
    $central = [BitConverter]::ToUInt32($bytes, $bytes.Length - 22 + 16)
    return [BitConverter]::ToUInt32($bytes, [int]$central + 16)
}

function getDeflated {
    param ([byte[]]$data)
    $memory = New-Object System.IO.MemoryStream
    $deflate = New-Object System.IO.Compression.DeflateStream($memory, [System.IO.Compression.CompressionLevel]::Optimal, $true)
    $deflate.Write($data, 0, $data.Length)
    $deflate.Dispose()
    return , $memory.ToArray()
}

function writeLE {
    # 小さい方から並べた整数（$size バイト）を書く
    param ($writer, [uint64]$value, [int]$size)
    for ($i = 0; $i -lt $size; $i++) { $writer.Write([byte](($value -shr (8 * $i)) -band 0xFF)) }
}

function getRawZipBytes {
    # 部品の並び（@{ Name; Data（byte[]）; Store（無圧縮か） }）を ZIP のバイト列にする。$zip の指定:
    #   Store … 全部を無圧縮（方式 0）にする / Descriptor … データ記述子（汎用フラグの 3 ビット目。ローカルヘッダーの CRC と大きさは 0）
    #   NoDescriptorSignature … データ記述子の印（PK 7 8）を書かない / Zip64 … ローカルとセントラルの大きさ・位置を 4294967295 にして ZIP64 の追加の欄と終わりの記録に書く
    #   Utf8Flag … 名前が UTF-8 の印（11 ビット目）/ ExtraTime … 追加の欄に拡張の時刻（0x5455）を付ける / Comment … ZIP のコメント
    param ($entries, [hashtable]$zip)

    $memory = New-Object System.IO.MemoryStream
    $writer = New-Object System.IO.BinaryWriter($memory)
    $records = New-Object System.Collections.Generic.List[object]
    $dosDate = ((2026 - 1980) -shl 9) -bor (1 -shl 5) -bor 1
    $zip64 = [bool]$zip["Zip64"]
    foreach ($entry in $entries) {
        $name = [System.Text.Encoding]::UTF8.GetBytes($entry.Name)
        [byte[]]$data = $entry.Data
        if ($null -eq $data) { $data = New-Object byte[] 0 }
        $method = if ($entry.Store -or $zip["Store"] -or $data.Length -eq 0) { 0 } else { 8 }
        [byte[]]$body = $data
        if ($method -eq 8) { $body = getDeflated $data }
        $crc = getCrc32 $data
        $flags = 0
        if ($zip["Descriptor"]) { $flags = $flags -bor 8 }
        if ($zip["Utf8Flag"]) { $flags = $flags -bor 0x800 }
        $version = if ($zip64) { 45 } else { 20 }
        $extra = New-Object System.IO.MemoryStream
        $extraWriter = New-Object System.IO.BinaryWriter($extra)
        if ($zip64) { writeLE $extraWriter 1 2; writeLE $extraWriter 16 2; writeLE $extraWriter $data.Length 8; writeLE $extraWriter $body.Length 8 }
        if ($zip["ExtraTime"]) { writeLE $extraWriter 0x5455 2; writeLE $extraWriter 5 2; $extraWriter.Write([byte]1); writeLE $extraWriter 1767225600 4 }
        $extraWriter.Flush()
        [byte[]]$localExtra = $extra.ToArray()
        $offset = $memory.Position
        writeLE $writer 0x04034b50 4; writeLE $writer $version 2; writeLE $writer $flags 2; writeLE $writer $method 2
        writeLE $writer 0 2; writeLE $writer $dosDate 2
        if ($zip["Descriptor"]) { writeLE $writer 0 4; writeLE $writer 0 4; writeLE $writer 0 4 }
        elseif ($zip64) { writeLE $writer $crc 4; writeLE $writer 4294967295 4; writeLE $writer 4294967295 4 }
        else { writeLE $writer $crc 4; writeLE $writer $body.Length 4; writeLE $writer $data.Length 4 }
        writeLE $writer $name.Length 2; writeLE $writer $localExtra.Length 2
        $writer.Write($name); $writer.Write($localExtra); $writer.Write($body)
        if ($zip["Descriptor"]) {
            if (-not $zip["NoDescriptorSignature"]) { writeLE $writer 0x08074b50 4 }
            writeLE $writer $crc 4
            $sizeBytes = if ($zip64) { 8 } else { 4 }
            writeLE $writer $body.Length $sizeBytes; writeLE $writer $data.Length $sizeBytes
        }
        $records.Add(@{ Name = $name; Flags = $flags; Method = $method; Crc = $crc; Compressed = $body.Length; Size = $data.Length; Offset = $offset; Version = $version })
    }
    $centralStart = $memory.Position
    foreach ($r in $records) {
        $extra = New-Object System.IO.MemoryStream
        $extraWriter = New-Object System.IO.BinaryWriter($extra)
        if ($zip64) { writeLE $extraWriter 1 2; writeLE $extraWriter 24 2; writeLE $extraWriter $r.Size 8; writeLE $extraWriter $r.Compressed 8; writeLE $extraWriter $r.Offset 8 }
        if ($zip["ExtraTime"]) { writeLE $extraWriter 0x5455 2; writeLE $extraWriter 5 2; $extraWriter.Write([byte]1); writeLE $extraWriter 1767225600 4 }
        $extraWriter.Flush()
        [byte[]]$centralExtra = $extra.ToArray()
        writeLE $writer 0x02014b50 4; writeLE $writer $r.Version 2; writeLE $writer $r.Version 2; writeLE $writer $r.Flags 2; writeLE $writer $r.Method 2
        writeLE $writer 0 2; writeLE $writer $dosDate 2; writeLE $writer $r.Crc 4
        if ($zip64) { writeLE $writer 4294967295 4; writeLE $writer 4294967295 4 } else { writeLE $writer $r.Compressed 4; writeLE $writer $r.Size 4 }
        writeLE $writer $r.Name.Length 2; writeLE $writer $centralExtra.Length 2; writeLE $writer 0 2; writeLE $writer 0 2; writeLE $writer 0 2; writeLE $writer 0 4
        if ($zip64) { writeLE $writer 4294967295 4 } else { writeLE $writer $r.Offset 4 }
        $writer.Write($r.Name); $writer.Write($centralExtra)
    }
    $centralEnd = $memory.Position
    $centralSize = $centralEnd - $centralStart
    if ($zip64) {
        writeLE $writer 0x06064b50 4; writeLE $writer 44 8; writeLE $writer 45 2; writeLE $writer 45 2; writeLE $writer 0 4; writeLE $writer 0 4
        writeLE $writer $records.Count 8; writeLE $writer $records.Count 8; writeLE $writer $centralSize 8; writeLE $writer $centralStart 8
        writeLE $writer 0x07064b50 4; writeLE $writer 0 4; writeLE $writer $centralEnd 8; writeLE $writer 1 4
    }
    [byte[]]$comment = [byte[]]@()
    if ($zip["Comment"]) { $comment = [System.Text.Encoding]::UTF8.GetBytes($zip["Comment"]) }
    writeLE $writer 0x06054b50 4; writeLE $writer 0 2; writeLE $writer 0 2; writeLE $writer $records.Count 2; writeLE $writer $records.Count 2
    if ($zip64) { writeLE $writer 4294967295 4; writeLE $writer 4294967295 4 } else { writeLE $writer $centralSize 4; writeLE $writer $centralStart 4 }
    writeLE $writer $comment.Length 2; $writer.Write($comment)
    $writer.Flush()
    return , $memory.ToArray()
}

# ---------------------------------------------------------------- .xlsx の部品

function escapeCorpusXml([string]$text) { return [System.Security.SecurityElement]::Escape($text) }

function getColumnLetters([int]$column) {
    $letters = ""
    while ($column -gt 0) { $m = ($column - 1) % 26; $letters = [char](65 + $m) + $letters; $column = [int][math]::Floor(($column - 1) / 26) }
    return $letters
}

function newCellXml {
    # 値の書き方: 前に何も付けない数値（<v> にそのまま書く）・t:文字（inlineStr）・s:文字（共有文字列。$sst に足す）・b:1・b:0（真偽）・
    # e:#N/A（エラー）・f:式|値（数値の結果の式）・fs:式|字（文字の結果の式）・empty:（値の無いセル）・raw:<c> の中身
    param ([string]$ref, [string]$value, [int]$style, $sst)
    $s = if ($style -gt 0) { " s=""$style""" } else { "" }
    $colon = $value.IndexOf(":")
    $kind = if ($colon -gt 0 -and $colon -le 5) { $value.Substring(0, $colon) } else { "" }
    $text = if ($kind) { $value.Substring($colon + 1) } else { $value }
    switch ($kind) {
        "t" { return "<c r=""$ref""$s t=""inlineStr""><is><t xml:space=""preserve"">$(escapeCorpusXml $text)</t></is></c>" }
        "s" {
            $index = $sst.IndexOf($text)
            if ($index -lt 0) { $sst.Add($text); $index = $sst.Count - 1 }
            return "<c r=""$ref""$s t=""s""><v>$index</v></c>"
        }
        "b" { return "<c r=""$ref""$s t=""b""><v>$text</v></c>" }
        "e" { return "<c r=""$ref""$s t=""e""><v>$(escapeCorpusXml $text)</v></c>" }
        "f" { $p = $text.Split("|"); return "<c r=""$ref""$s><f>$(escapeCorpusXml $p[0])</f><v>$($p[1])</v></c>" }
        "fs" { $p = $text.Split("|"); return "<c r=""$ref""$s t=""str""><f>$(escapeCorpusXml $p[0])</f><v>$(escapeCorpusXml $p[1])</v></c>" }
        "empty" { return "<c r=""$ref""$s/>" }
        "raw" { return "<c r=""$ref""$s>$text</c>" }
        default { return "<c r=""$ref""$s><v>$text</v></c>" }
    }
}

function newMatrixSheet {
    # 書式 × 値の表のシート。1 行目は値の名前、A 列は書式の名前（文字）。行 i（2 行目から）のセルはスタイル $styles[i]。
    # $values は newCellXml の値の書き方。$cells が渡されたら、書式ごとの値の並び（書式によって値を変える）を使う
    param ([string[]]$labels, [int[]]$styles, [string[]]$values, $sst, $cellsByRow = $null, [string]$corner = "format")
    $xml = New-Object System.Text.StringBuilder
    $width = $values.Count
    if ($null -ne $cellsByRow) { foreach ($row in $cellsByRow) { $width = [Math]::Max($width, @($row).Count) } }
    [void]$xml.Append("<cols><col min=""1"" max=""1"" width=""40"" customWidth=""1""/><col min=""2"" max=""$([Math]::Max(2, $width + 1))"" width=""24"" customWidth=""1""/></cols><sheetData>")
    if ($null -eq $cellsByRow) {
        [void]$xml.Append('<row r="1">' + (newCellXml "A1" "t:$corner" 0 $sst))
        for ($j = 0; $j -lt $values.Count; $j++) {
            $v = $values[$j]
            $label = if ($v -match '^(t|s|b|e):') { $v } else { "t:$v" }
            if ($v -match '^(b|e):') { $label = "t:$v" }
            [void]$xml.Append((newCellXml "$(getColumnLetters ($j + 2))1" $label 0 $sst))
        }
        [void]$xml.Append('</row>')
    }
    for ($i = 0; $i -lt $labels.Count; $i++) {
        $r = if ($null -eq $cellsByRow) { $i + 2 } else { $i + 1 }
        [void]$xml.Append("<row r=""$r"">" + (newCellXml "A$r" "t:$($labels[$i])" 0 $sst))
        $rowValues = @($(if ($null -eq $cellsByRow) { $values } else { $cellsByRow[$i] }))
        for ($j = 0; $j -lt $rowValues.Count; $j++) {
            if ($null -eq $rowValues[$j]) { continue }
            [void]$xml.Append((newCellXml "$(getColumnLetters ($j + 2))$r" $rowValues[$j] $styles[$i] $sst))
        }
        [void]$xml.Append('</row>')
    }
    return $xml.Append('</sheetData>').ToString()
}

function newStylesXml {
    # numFmts（番号 → 書式コード）・cellXfs（numFmtId の並び。0 番目の標準は自動で足す。要素が hashtable なら @{ Id; Extra（xf の追加の属性） }）
    param ($numFmts, $xfs, [string]$dxfs = "", [string]$namespace = $nsMain, [string]$extraXf = "")
    $styles = $xmlHead + "<styleSheet xmlns=""$namespace"">"
    if ($numFmts.Count -gt 0) {
        $styles += "<numFmts count=""$($numFmts.Count)"">"
        foreach ($pair in $numFmts.GetEnumerator()) { $styles += "<numFmt numFmtId=""$($pair.Key)"" formatCode=""$(escapeCorpusXml $pair.Value)""/>" }
        $styles += '</numFmts>'
    }
    $styles += '<fonts count="1"><font><sz val="11"/><name val="游ゴシック"/><family val="2"/><charset val="128"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    $styles += "<cellXfs count=""$(@($xfs).Count + 1)""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0""/>"
    foreach ($xf in $xfs) {
        if ($xf -is [hashtable]) { $styles += "<xf numFmtId=""$($xf.Id)"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""$($xf.Extra)/>" }
        else { $styles += "<xf numFmtId=""$xf"" fontId=""0"" fillId=""0"" borderId=""0"" xfId=""0"" applyNumberFormat=""1""/>" }
    }
    $styles += '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' + $dxfs + '</styleSheet>'
    return $styles
}

function newSstXml {
    # 共有文字列。要素は文字（<t> にする）か、<si> の中身（< で始まる生の XML）
    param ($items, [string]$namespace = $nsMain)
    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append($xmlHead + "<sst xmlns=""$namespace"" count=""$($items.Count)"" uniqueCount=""$($items.Count)"">")
    foreach ($item in $items) {
        if ($item.StartsWith("<")) { [void]$xml.Append("<si>$item</si>") }
        else { [void]$xml.Append("<si><t xml:space=""preserve"">$(escapeCorpusXml $item)</t></si>") }
    }
    return $xml.Append('</sst>').ToString()
}

function getSheetPartTypes {
    # シートの種類から、部品の根の要素の名前（Root が指定されていればそれ）と内容の型を決める
    param ($sheet, [string]$type)
    $root = if ($sheet.ContainsKey("Root")) { $sheet.Root } elseif ($type -eq "chartsheet") { "chartsheet" } elseif ($type -eq "dialogsheet") { "dialogsheet" } else { "worksheet" }
    $contentType = switch -Wildcard ($type) {
        "chartsheet" { "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml" }
        "dialogsheet" { "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml" }
        "xlMacrosheet" { "application/vnd.ms-excel.macrosheet+xml" }
        "xlIntlMacrosheet" { "application/vnd.ms-excel.intlmacrosheet+xml" }
        default { "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" }
    }
    return @{ Root = $root; ContentType = $contentType }
}

function newXlsxEntries {
    # ブックの形（hashtable）を、ZIP の部品の並び（順序つき: 名前 → 文字か byte[]）にする。形の項目:
    #   Sheets（@{ Name; Xml（worksheet の中身）; State; Type（worksheet・chartsheet・xlMacrosheet など）; Part; Rels（シートの関係の XML の中身）; Root（根の要素の名前） }）
    #   NumFmts・Xfs・Dxfs（styles.xml）・Styles（styles.xml の全体を置き換える）・NoStyles・Sst（共有文字列の並び）・Date1904・WorkbookPr・
    #   BookViews（workbookPr の後・sheets の前の XML。既定は書かない＝作業中のシートは先頭）・CalcPr・
    #   WorkbookExtra（sheets の後の XML）・App（docProps\app.xml の Application。$null なら書かない）・Namespace・Extra（追加の部品。名前 → 中身）・
    #   ExtraTypes（追加の Override）・ExtraRootRels・ExtraWorkbookRels・WorkbookPart・SheetDir・ContentTypes（全体を置き換える）・Macro（.xlsm の種類）
    param ([hashtable]$book)

    $get = { param ($key, $default) if ($book.ContainsKey($key)) { $book[$key] } else { $default } }
    $namespace = & $get "Namespace" $nsMain
    $relNs = if ($namespace -eq $nsMain) { $nsRel } else { "http://purl.oclc.org/ooxml/officeDocument/relationships" }
    $relType = if ($namespace -eq $nsMain) { $relBase } else { "http://purl.oclc.org/ooxml/officeDocument/relationships" }
    $workbookPart = & $get "WorkbookPart" "xl/workbook.xml"
    $workbookDir = $workbookPart.Substring(0, $workbookPart.LastIndexOf("/") + 1)
    $workbookRels = $workbookDir + "_rels/" + $workbookPart.Substring($workbookPart.LastIndexOf("/") + 1) + ".rels"
    $sheetDir = & $get "SheetDir" "worksheets"
    # 共有文字列の並びは、パイプラインで開かれないように直に取る
    $sst = $null
    if ($book.ContainsKey("Sst")) { $sst = $book.Sst }
    $entries = [ordered]@{}
    $types = New-Object System.Text.StringBuilder
    $mainType = if (& $get "Macro" $false) { "application/vnd.ms-excel.sheet.macroEnabled.main+xml" } else { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" }
    [void]$types.Append($xmlHead + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>')
    [void]$types.Append("<Override PartName=""/$workbookPart"" ContentType=""$mainType""/>")
    $entries["[Content_Types].xml"] = $null
    $rootRels = $xmlHead + "<Relationships xmlns=""$nsPkgRel""><Relationship Id=""rId1"" Type=""$relType/officeDocument"" Target=""$workbookPart""/>"
    $app = & $get "App" "Microsoft Excel"
    if ($null -ne $app) { $rootRels += "<Relationship Id=""rId2"" Type=""$relBase/extended-properties"" Target=""docProps/app.xml""/>" }
    $rootRels += (& $get "ExtraRootRels" "") + '</Relationships>'
    $entries["_rels/.rels"] = $rootRels
    $wbXml = $xmlHead + "<workbook xmlns=""$namespace"" xmlns:r=""$relNs"">"
    $wbPr = & $get "WorkbookPr" ""
    if (& $get "Date1904" $false) { $wbPr += ' date1904="1"' }
    $wbXml += "<workbookPr$wbPr/>" + (& $get "BookViews" "") + "<sheets>"
    $wbRels = $xmlHead + "<Relationships xmlns=""$nsPkgRel"">"
    $sheets = @(& $get "Sheets" @())
    for ($i = 1; $i -le $sheets.Count; $i++) {
        $sheet = $sheets[$i - 1]
        $state = if ($sheet.ContainsKey("State") -and $sheet.State) { " state=""$($sheet.State)""" } else { "" }
        $wbXml += "<sheet name=""$(escapeCorpusXml $sheet.Name)"" sheetId=""$i""$state r:id=""rId$i""/>"
        $type = if ($sheet.ContainsKey("Type")) { $sheet.Type } else { "worksheet" }
        $part = if ($sheet.ContainsKey("Part")) { $sheet.Part } else { "$sheetDir/sheet$i.xml" }
        $typeUri = if ($type -like "http*") { $type } elseif ($type -like "xl*") { "http://schemas.microsoft.com/office/2006/relationships/$type" } else { "$relType/$type" }
        $wbRels += "<Relationship Id=""rId$i"" Type=""$typeUri"" Target=""$part""/>"
        $partTypes = getSheetPartTypes $sheet $type
        $fullPart = if ($part.StartsWith("/")) { $part.TrimStart("/") } else { $workbookDir + $part }
        [void]$types.Append("<Override PartName=""/$fullPart"" ContentType=""$($partTypes.ContentType)""/>")
        $entries[$fullPart] = $xmlHead + "<$($partTypes.Root) xmlns=""$namespace"" xmlns:r=""$relNs"">" + $sheet.Xml + "</$($partTypes.Root)>"
        if ($sheet.ContainsKey("Rels") -and $sheet.Rels) {
            $leaf = $fullPart.Substring($fullPart.LastIndexOf("/") + 1)
            $entries[$fullPart.Substring(0, $fullPart.LastIndexOf("/") + 1) + "_rels/$leaf.rels"] = $xmlHead + "<Relationships xmlns=""$nsPkgRel"">" + $sheet.Rels + '</Relationships>'
        }
    }
    $wbXml += '</sheets>' + (& $get "WorkbookExtra" "") + (& $get "CalcPr" '<calcPr calcId="191029"/>') + '</workbook>'
    $entries[$workbookPart] = $wbXml
    if (-not (& $get "NoStyles" $false)) {
        $wbRels += "<Relationship Id=""rId900"" Type=""$relType/styles"" Target=""styles.xml""/>"
        [void]$types.Append("<Override PartName=""/${workbookDir}styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>")
        $entries["${workbookDir}styles.xml"] = if ($book.ContainsKey("Styles")) { $book.Styles } else { newStylesXml (& $get "NumFmts" ([ordered]@{})) (& $get "Xfs" @()) (& $get "Dxfs" "") $namespace }
    }
    if ($null -ne $sst -and @($sst).Count -gt 0) {
        $wbRels += "<Relationship Id=""rId901"" Type=""$relType/sharedStrings"" Target=""sharedStrings.xml""/>"
        [void]$types.Append("<Override PartName=""/${workbookDir}sharedStrings.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml""/>")
        $entries["${workbookDir}sharedStrings.xml"] = newSstXml $sst $namespace
    }
    $wbRels += (& $get "ExtraWorkbookRels" "") + '</Relationships>'
    $entries[$workbookRels] = $wbRels
    if ($null -ne $app) {
        [void]$types.Append('<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>')
        $entries["docProps/app.xml"] = $xmlHead + "<Properties xmlns=""http://schemas.openxmlformats.org/officeDocument/2006/extended-properties""><Application>$(escapeCorpusXml $app)</Application></Properties>"
    }
    $extra = & $get "Extra" ([ordered]@{})
    foreach ($name in $extra.Keys) { $entries[$name] = $extra[$name] }
    [void]$types.Append((& $get "ExtraTypes" "") + '</Types>')
    $entries["[Content_Types].xml"] = if ($book.ContainsKey("ContentTypes")) { $book.ContentTypes } else { $types.ToString() }
    return $entries
}

function getBookBytes {
    # ブックの形から ZIP のバイト列を作る。Mutate（部品の並びを書き換える scriptblock）と Zip（getRawZipBytes の指定）を見る
    param ([hashtable]$book)
    $entries = newXlsxEntries $book
    if ($book.ContainsKey("Mutate")) { $entries = & $book.Mutate $entries }
    $list = New-Object System.Collections.Generic.List[object]
    foreach ($name in $entries.Keys) {
        $content = $entries[$name]
        $data = New-Object byte[] 0
        if ($content -is [byte[]]) { $data = [byte[]]$content } else { $data = $corpusUtf8.GetBytes([string]$content) }
        $list.Add(@{ Name = $name; Data = $data; Store = $false })
    }
    $zip = if ($book.ContainsKey("Zip")) { $book.Zip } else { @{} }
    return , (getRawZipBytes $list $zip)
}

function getShortHash([byte[]]$bytes) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($bytes)).Replace("-", "").Substring(0, 16).ToLowerInvariant()) } finally { $sha.Dispose() }
}

# ---------------------------------------------------------------- manifest

function readCorpusManifest {
    # 前の manifest（無ければ空）。ブック → 行（列の名前 → 値）
    $rows = @{}
    if (-not (Test-Path -LiteralPath $manifestPath)) { return $rows }
    $lines = [System.IO.File]::ReadAllLines($manifestPath, [System.Text.Encoding]::UTF8)
    $head = $lines[0] -split "`t"
    foreach ($line in @($lines | Select-Object -Skip 1)) {
        if ($line -eq "" -or $line.StartsWith("#")) { continue }
        $fields = $line -split "`t"
        $row = @{}
        for ($i = 0; $i -lt $head.Count; $i++) { $row[$head[$i]] = if ($i -lt $fields.Count) { $fields[$i] } else { "" } }
        $rows[$row["book"]] = $row
    }
    return $rows
}

function joinField($values) {
    $list = @($values | Where-Object { $_ })
    if ($list.Count -eq 0) { return "-" }
    return ($list -join ",")
}

function writeCorpusManifest {
    # manifest.tsv（BOM 付き UTF-8・CRLF）。列: book（置き場からの相対パス。corpus/ は合成の山、ほかは tests\testdata\xlsx_answers）・expect（read か reroute: <理由>。理由の末尾の * は前方一致）・
    # flags（読み手の印: foreign・volatile・cf-numfmt・objects。pclocale は PC の地域の設定で結果が変わるブック）・answers（ある答え: save・local・display）・
    # except（字が違ってよいセル <シート>!<セル>。同じにできない例外）・findmiss（local の字で Range.Find が当たらないセル <シート>!<セル>。* は確かめない）・
    # maker（作り方）・spec（仕様の印）・dims（軸の値の ID）・note（説明）
    param ($rows)
    $lines = New-Object System.Collections.Generic.List[string]
    $lines.Add("book`texpect`tflags`tanswers`texcept`tfindmiss`tmaker`tspec`tdims`tnote")
    foreach ($row in $rows) {
        $lines.Add((@($row.book, $row.expect, $row.flags, $row.answers, $row.except, $row.findmiss, $row.maker, $row.spec, $row.dims, $row.note) -join "`t"))
    }
    [System.IO.File]::WriteAllText($manifestPath, (($lines -join "`r`n") + "`r`n"), $xlsxAnswersUtf8Bom)
}

function newManifestRow {
    param ([string]$book, $spec, [string]$hash)
    $field = { param ($key) if ($spec.ContainsKey($key)) { $spec[$key] } else { @() } }
    foreach ($value in @(& $field "Except") + @(& $field "FindMiss") + @($spec.Note)) {
        if ([string]$value -match "[`t`r`n]") { throw "manifest に書けない字（タブ・改行）: $book" }
    }
    return [pscustomobject]@{
        book = $book
        expect = $spec.Expect
        flags = joinField (& $field "Flags")
        answers = joinField (& $field "Answers")
        except = joinField (& $field "Except")
        findmiss = joinField (& $field "FindMiss")
        maker = $spec.Maker
        spec = $hash
        dims = joinField (& $field "Dims")
        note = $spec.Note
    }
}

# ---------------------------------------------------------------- Excel で作るブック

function invokeExcelBuild {
    # Excel で 1 冊作る（一時フォルダに保存）。$spec.Build は param ($app, $path) の scriptblock
    param ($excel, $spec, [string]$path)
    if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    try {
        & $spec.Build $excel.App $path
    } finally {
        # 手動計算にしたブックがあっても、次のブックに持ち越さない（計算の方法は開いているブックがあるときだけ変えられる）
        try { if ($excel.App.Workbooks.Count -gt 0) { $excel.App.Calculation = -4105; $excel.App.CalculateBeforeSave = $true } } catch { Write-Verbose "計算の方法を戻せない" }
        try { while ($excel.App.Workbooks.Count -gt 0) { $excel.App.Workbooks.Item(1).Close($false) } } catch { Write-Warning "Excel のブックを閉じられませんでした: $($spec.Name)" }
    }
    if (-not (Test-Path -LiteralPath $path)) { throw "Excel が保存しませんでした: $($spec.Name)" }
}

function getCorpusSpecHash {
    # ブック 1 冊の仕様の印（SHA-256 の先頭 16 桁）。ZIP を直に書くブックは書くバイト列（Bytes にも返す）、ほかの道具のブックは置いてある
    # ファイル、Excel で作るブックは作る手順の文（Excel で保存し直すブックは、元のブックの印も含める。$hashes は名前 → 印）
    param ($spec, [string]$path, [hashtable]$hashes)
    switch ($spec.Maker) {
        "zip" {
            [byte[]]$bytes = getBookBytes $spec.Book
            return @{ Hash = (getShortHash ([byte[]]($corpusUtf8.GetBytes("zip|$corpusMakerVersion|") + $bytes))); Bytes = $bytes }
        }
        "fixed" {
            if (-not (Test-Path -LiteralPath $path)) { throw "ほかの道具で作ったブックがありません（作り方は xlsx-corpus.md）: corpus/$($spec.Name)$($spec.Ext)" }
            return @{ Hash = (getShortHash ([System.IO.File]::ReadAllBytes($path))); Bytes = $null }
        }
        default {
            $text = "$($spec.Maker)|$corpusMakerVersion|$($spec.Ext)|" + $(if ($spec.ContainsKey("Build")) { $spec.Build.ToString() } else { "" }) + "|" + $(if ($spec.ContainsKey("Source")) { $hashes[$spec.Source] } else { "" })
            return @{ Hash = (getShortHash ($corpusUtf8.GetBytes($text))); Bytes = $null }
        }
    }
}

function getFreeMemoryMB {
    return [int]((Get-CimInstance Win32_OperatingSystem).FreePhysicalMemory / 1KB)
}

# ---------------------------------------------------------------- 本体

. "$PSScriptRoot\xlsx_corpus_spec.ps1"
# dot-source したとき（仕様の確かめ）は、関数と仕様の表だけを読み込む
if ($MyInvocation.InvocationName -eq ".") { return }
# 山の無いフォルダに書き始めない（ほかの道具で作ったブックは作れず、途中までの山ができるため）
if (-not (Test-Path -LiteralPath $corpusDir -PathType Container)) {
    throw "合成の試験ブックの山がありません: $corpusDir（.\tools\fetch_xlsx_corpus.ps1 で取ってくるか、-OutDir に tebunko-perfdata の xlsx_answers を渡してください）"
}
$specs = @(getCorpusBookSpecs)
# 前からある試験ブック（make_xlsx_answers.ps1 が作る books\・reroute\）の行は、手で書いた期待なので、前の manifest から順のまま写す
$legacyRows = New-Object System.Collections.Generic.List[object]
if (Test-Path -LiteralPath $manifestPath) {
    $manifestLines = [System.IO.File]::ReadAllLines($manifestPath, [System.Text.Encoding]::UTF8)
    $manifestHead = $manifestLines[0] -split "`t"
    foreach ($line in @($manifestLines | Select-Object -Skip 1)) {
        if ($line -eq "" -or $line.StartsWith("#") -or $line.StartsWith("corpus/")) { continue }
        $fields = $line -split "`t"
        $row = [ordered]@{}
        for ($i = 0; $i -lt $manifestHead.Count; $i++) { $row[$manifestHead[$i]] = if ($i -lt $fields.Count) { $fields[$i] } else { "" } }
        $legacyRows.Add([pscustomobject]$row)
    }
}
# 答えのフォルダはブックの名前（拡張子を除く）なので、前からある試験ブックとも重ならないようにする
$names = @{}
foreach ($row in $legacyRows) { $names[[System.IO.Path]::GetFileNameWithoutExtension($row.book)] = $row.book }
foreach ($spec in $specs) {
    if ($names.ContainsKey($spec.Name)) { throw "ブックの名前（答えのフォルダの名前）が重なっています: $($spec.Name)（$($names[$spec.Name])）" }
    $names[$spec.Name] = "corpus/$($spec.Name)$($spec.Ext)"
}
$previous = readCorpusManifest
[System.IO.Directory]::CreateDirectory($corpusDir) | Out-Null
# -File で渡すと「a,b」が 1 つの文字になるので、, で分ける
$Only = @($Only | ForEach-Object { $_ -split "," } | Where-Object { $_ })
$selected = { param ($name) $Only.Count -eq 0 -or @($Only | Where-Object { $name -like $_ }).Count -gt 0 }
$work = Join-Path ([System.IO.Path]::GetTempPath()) ("tebunko_xlsx_corpus_" + [guid]::NewGuid().ToString("N").Substring(0, 8))
[System.IO.Directory]::CreateDirectory($work) | Out-Null
$excel = $null
$officeUserSet = $false
$items = New-Object System.Collections.Generic.List[object]
try {
    # 1. 仕様の印を数え、ZIP を直に書くブックを書く。印の変わったブック（と -Force）は、作り直しと答えの作り直しの対象にする
    $hashes = @{}
    foreach ($spec in $specs) {
        $relative = "corpus/$($spec.Name)$($spec.Ext)"
        $path = Join-Path $OutDir $relative.Replace("/", "\")
        $old = if ($previous.ContainsKey($relative)) { $previous[$relative].spec } else { "" }
        $specHash = getCorpusSpecHash $spec $path $hashes
        $hash = $specHash.Hash
        $bytes = $specHash.Bytes
        $hashes[$spec.Name] = $hash
        $item = @{ Spec = $spec; Path = $path; Relative = $relative; Hash = $hash; Old = $old; Done = $false }
        $item.Todo = -not $ManifestOnly -and (& $selected $spec.Name) -and ($Force -or $hash -ne $old -or -not (Test-Path -LiteralPath $path))
        if ($item.Todo -and $spec.Maker -eq "zip") {
            [System.IO.File]::WriteAllBytes($path, $bytes)
            Write-Output "書いた: $relative"
        }
        $item.NeedsExcel = $item.Todo -and (@($spec.Answers).Count -gt 0 -or $spec.Maker -eq "excel" -or $spec.Maker -eq "roundtrip")
        if ($item.Todo -and -not $item.NeedsExcel) { $item.Done = $true }
        $items.Add($item)
    }
    # Excel で保存し直すブックを、元のブックの仕様が変わったのに元を作り直さずに作ると、古い元から作ったブックに新しい印が付く（-Only rt_* など）
    foreach ($item in @($items | Where-Object { $_.Todo -and $_.Spec.Maker -eq "roundtrip" })) {
        $source = @($items | Where-Object { $_.Spec.Name -eq $item.Spec.Source })[0]
        if ($source.Hash -ne $source.Old -and -not $source.Todo) {
            throw "$($item.Relative) の元のブック $($source.Relative) の仕様が変わっていますが、作り直していません（-Only に元のブックも入れてください）"
        }
    }

    $excelItems = @($items | Where-Object { $_.NeedsExcel })
    if ($excelItems.Count -gt 0 -and -not $NoExcel) {
        # 作る間だけ Office のユーザー名を test にする（Excel を起こす前に。戻すのは Excel を止めた後の finally）
        $officeUserSet = $true
        setTestOfficeUser $officeUserKey $officeUserBackup
        $excel = startExcel
        Write-Output "Excel を起こした（PID $($excel.Process.Id)）"
        # 2. Excel で作るブック（一時フォルダで作り、個人の情報を取り除いてから置く）
        $stage = Join-Path $work "stage"
        [System.IO.Directory]::CreateDirectory($stage) | Out-Null
        $built = New-Object System.Collections.Generic.List[object]
        foreach ($item in @($excelItems | Where-Object { $_.Spec.Maker -eq "excel" -or $_.Spec.Maker -eq "roundtrip" })) {
            if ((getFreeMemoryMB) -lt $corpusMinFreeMB) { throw "空きメモリが $corpusMinFreeMB MB を切ったので止めます" }
            $spec = $item.Spec
            if ($spec.Maker -eq "roundtrip") { $spec = @{ Name = $spec.Name; Build = (getRoundTripBuild (Join-Path $corpusDir "$($spec.Source).xlsx")) } }
            try {
                invokeExcelBuild $excel $spec (Join-Path $stage ([System.IO.Path]::GetFileName($item.Path)))
            } catch {
                # 作れなかったブックは置かず、答えも作らない（manifest は前の印のまま）
                Write-Warning "Excel で作れませんでした: $($item.Relative): $($_.Exception.Message)"
                $item.NeedsExcel = $false
                continue
            }
            $built.Add($item)
            Write-Output "Excel で作った: $($item.Relative)"
        }
        $excelItems = @($excelItems | Where-Object { $_.NeedsExcel })
        if ($built.Count -gt 0) {
            & "$PSScriptRoot\scrub_personal.ps1" -Path $stage | Out-Null
            foreach ($item in $built) { Copy-Item -LiteralPath (Join-Path $stage ([System.IO.Path]::GetFileName($item.Path))) -Destination $item.Path -Force }
        }
        # 3. 答え（作り直したブックだけ）
        foreach ($item in $excelItems) {
            if ((getFreeMemoryMB) -lt $corpusMinFreeMB) { throw "空きメモリが $corpusMinFreeMB MB を切ったので止めます" }
            $base = $item.Spec.Name
            foreach ($kind in @("save", "local", "display")) {
                $dir = Join-Path $OutDir "$kind\$base"
                if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
            }
            if (@($item.Spec.Answers).Count -gt 0) {
                $copy = Join-Path $work "$base$($item.Spec.Ext)"
                Copy-Item -LiteralPath $item.Path -Destination $copy -Force
                try {
                    if (@($item.Spec.Answers) -contains "save") { writeSaveAnswers $excel.App $copy (Join-Path $OutDir "save\$base") $work }
                    if (@($item.Spec.Answers) -contains "local") { writeSaveAnswers $excel.App $copy (Join-Path $OutDir "local\$base") $work $true }
                    if (@($item.Spec.Answers) -contains "display") { writeDisplayAnswers $excel.App $copy (Join-Path $OutDir "display\$base") }
                } catch {
                    # Excel が開けないブック（仕様の誤り）は、答えを作らずに続ける。manifest は前の印のままにし、終わりに数を出す
                    Write-Warning "答えを作れませんでした（Excel が開けない・保存できない）: $($item.Relative): $($_.Exception.Message)"
                    Remove-Item -LiteralPath $copy -Force -ErrorAction SilentlyContinue
                    continue
                }
                Remove-Item -LiteralPath $copy -Force
                Write-Output "答え: $($item.Relative)"
            }
            $item.Done = $true
        }
    }

    # 4. 仕様から消えたブックと答えを消す（前からある試験ブックの答えは残す）
    if (-not $ManifestOnly -and $Only.Count -eq 0) {
        $keep = @{}
        foreach ($item in $items) { $keep[[System.IO.Path]::GetFileName($item.Path)] = $true }
        foreach ($file in @(Get-ChildItem -LiteralPath $corpusDir -File)) {
            if (-not $keep.ContainsKey($file.Name)) { Remove-Item -LiteralPath $file.FullName -Force; Write-Output "消した: corpus/$($file.Name)" }
        }
        $answered = @{}
        foreach ($row in $legacyRows) { if ($row.answers -ne "-") { $answered[[System.IO.Path]::GetFileNameWithoutExtension($row.book)] = $true } }
        foreach ($item in $items) { if (@($item.Spec.Answers).Count -gt 0) { $answered[$item.Spec.Name] = $true } }
        foreach ($kind in @("save", "local", "display")) {
            $root = Join-Path $OutDir $kind
            if (-not (Test-Path -LiteralPath $root)) { continue }
            foreach ($dir in @(Get-ChildItem -LiteralPath $root -Directory)) {
                if (-not $answered.ContainsKey($dir.Name)) { Remove-Item -LiteralPath $dir.FullName -Recurse -Force; Write-Output "消した: $kind/$($dir.Name)" }
            }
        }
    }

    # 5. manifest（前からある試験ブックの行と、合成のブックの行）。作り終えていないブックは前の印のまま（次に作り直す）
    $all = New-Object System.Collections.Generic.List[object]
    foreach ($row in $legacyRows) { $all.Add($row) }
    foreach ($item in $items) {
        $hash = if ($item.Done -or (-not $item.Todo -and $item.Hash -eq $item.Old)) { $item.Hash } elseif ($item.Old) { $item.Old } else { "pending" }
        $all.Add((newManifestRow $item.Relative $item.Spec $hash))
    }
    writeCorpusManifest $all
    $pending = @($items | Where-Object { $_.Todo -and -not $_.Done }).Count
    Write-Output "manifest: $($all.Count) 冊（作り終えていないブック $pending 冊）"
} finally {
    try {
        if ($null -ne $excel) { stopExcel $excel }
    } finally {
        # Excel を止めてから戻す（控えが無ければ何もしない）
        if ($officeUserSet) { [void](restoreOfficeUser $officeUserKey $officeUserBackup) }
        Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    }
}