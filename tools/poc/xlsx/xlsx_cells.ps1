# PoC: .xlsx を Excel なしで ZIP から読み、シートごとのセル（位置・型・生の値・スタイル番号）を返す。
# 製品には未接続。突き合わせ（compare.ps1）と速さの測定（measure.ps1）から使う。

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:pocNsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
$script:pocNsRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

function pocOpenZip([string]$path) {
    $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite -bor [System.IO.FileShare]::Delete)
    return New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Read, $false)
}

function pocGetEntry($zip, [string]$name) {
    $name = $name.TrimStart("/")
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) {
        # 大文字・小文字の違いを許す
        foreach ($e in $zip.Entries) {
            if ([string]::Equals($e.FullName, $name, [System.StringComparison]::OrdinalIgnoreCase)) { return $e }
        }
    }
    return $entry
}

function pocReadEntryText($zip, [string]$name) {
    $entry = pocGetEntry $zip $name
    if ($null -eq $entry) { return $null }
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8, $true)
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function pocResolveTarget([string]$baseDir, [string]$target) {
    if ($target.StartsWith("/")) { return $target.TrimStart("/") }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($p in ($baseDir.TrimEnd("/") + "/" + $target).Split("/")) {
        if ($p -eq "" -or $p -eq ".") { continue }
        if ($p -eq "..") { if ($parts.Count -gt 0) { $parts.RemoveAt($parts.Count - 1) }; continue }
        $parts.Add($p)
    }
    return ($parts -join "/")
}

function pocReadRels($zip, [string]$partName) {
    $slash = $partName.LastIndexOf("/")
    $dir = if ($slash -ge 0) { $partName.Substring(0, $slash) } else { "" }
    $file = $partName.Substring($slash + 1)
    $relsName = if ($dir) { "$dir/_rels/$file.rels" } else { "_rels/$file.rels" }
    $rels = @{}
    $xml = pocReadEntryText $zip $relsName
    if (-not $xml) { return $rels }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($xml)
    foreach ($r in $doc.DocumentElement.ChildNodes) {
        if ($r.LocalName -ne "Relationship") { continue }
        $target = if ($r.GetAttribute("TargetMode") -eq "External") { $r.GetAttribute("Target") } else { pocResolveTarget $dir $r.GetAttribute("Target") }
        $rels[$r.GetAttribute("Id")] = @{ Type = $r.GetAttribute("Type"); Target = $target }
    }
    return $rels
}

function pocReadSharedStrings($zip, [string]$partName) {
    # 共有文字列を番号の順に返す。読み仮名（rPh）は含めない
    $list = New-Object System.Collections.Generic.List[string]
    $entry = if ($partName) { pocGetEntry $zip $partName } else { $null }
    if ($null -eq $entry) { return , $list.ToArray() }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $stream = $entry.Open()
    $reader = [System.Xml.XmlReader]::Create($stream, $settings)
    try {
        $sb = New-Object System.Text.StringBuilder
        $tb = New-Object System.Text.StringBuilder
        $inT = $false; $inPh = $false; $preserve = $false
        while ($reader.Read()) {
            $nt = $reader.NodeType
            if ($nt -eq [System.Xml.XmlNodeType]::Element) {
                $n = $reader.LocalName
                if ($n -eq "si") { [void]$sb.Clear(); if ($reader.IsEmptyElement) { $list.Add("") } }
                elseif ($n -eq "rPh") { $inPh = -not $reader.IsEmptyElement }
                elseif ($n -eq "t") { $inT = -not $reader.IsEmptyElement; $preserve = ($reader.GetAttribute("xml:space") -eq "preserve"); [void]$tb.Clear() }
            } elseif ($nt -eq [System.Xml.XmlNodeType]::EndElement) {
                $n = $reader.LocalName
                if ($n -eq "si") { $list.Add($sb.ToString()) }
                elseif ($n -eq "rPh") { $inPh = $false }
                elseif ($n -eq "t") {
                    if (-not $inPh) { [void]$sb.Append((pocTrimUnpreserved $tb.ToString() $preserve)) }
                    $inT = $false
                }
            } elseif ($inT -and -not $inPh -and ($nt -eq [System.Xml.XmlNodeType]::Text -or $nt -eq [System.Xml.XmlNodeType]::SignificantWhitespace -or $nt -eq [System.Xml.XmlNodeType]::Whitespace -or $nt -eq [System.Xml.XmlNodeType]::CDATA)) {
                [void]$tb.Append($reader.Value)
            }
        }
    } finally { $reader.Dispose(); $stream.Dispose() }
    return , $list.ToArray()
}

function pocTrimUnpreserved([string]$text, [bool]$preserve) {
    # xml:space="preserve" の無い <t> は、Excel が前後の空白を落とす（実機）
    if ($preserve) { return $text }
    return $text.Trim([char[]]@(' ', "`t", "`r", "`n"))
}

function pocReadStyles($zip, [string]$partName) {
    # numFmts（番号 → 書式コード）と cellXfs（スタイル番号 → 書式番号）を返す
    $result = @{ NumFmts = @{}; CellXfNumFmt = (New-Object System.Collections.Generic.List[int]); DxfNumFmtCount = 0 }
    $xml = if ($partName) { pocReadEntryText $zip $partName } else { $null }
    if (-not $xml) { return $result }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($xml)
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace("m", $script:pocNsMain)
    foreach ($f in $doc.SelectNodes("/m:styleSheet/m:numFmts/m:numFmt", $ns)) {
        $result.NumFmts[[int]$f.GetAttribute("numFmtId")] = $f.GetAttribute("formatCode")
    }
    foreach ($xf in $doc.SelectNodes("/m:styleSheet/m:cellXfs/m:xf", $ns)) {
        $id = $xf.GetAttribute("numFmtId")
        $result.CellXfNumFmt.Add($(if ($id) { [int]$id } else { 0 }))
    }
    $result.DxfNumFmtCount = $doc.SelectNodes("/m:styleSheet/m:dxfs/m:dxf/m:numFmt", $ns).Count
    return $result
}

function pocParseRef([string]$ref) {
    # "AB12" → @(行, 列)
    $col = 0; $i = 0
    while ($i -lt $ref.Length -and [char]::IsLetter($ref[$i])) {
        $col = $col * 26 + ([int][char]::ToUpperInvariant($ref[$i]) - 64)
        $i++
    }
    $row = [int]$ref.Substring($i)
    return @($row, $col)
}

function pocReadWorkbook([string]$path) {
    # ブックの情報（シートの一覧・date1904・スタイル・共有文字列）を返す。$zip は呼び手が閉じる
    $zip = pocOpenZip $path
    $wbPart = "xl/workbook.xml"
    $rootRels = pocReadRels $zip ""
    foreach ($r in $rootRels.Values) { if ($r.Type -like "*/officeDocument") { $wbPart = $r.Target } }
    $wbXml = pocReadEntryText $zip $wbPart
    if (-not $wbXml) { $zip.Dispose(); throw "workbook part が無い" }
    $doc = New-Object System.Xml.XmlDocument
    $doc.XmlResolver = $null
    $doc.LoadXml($wbXml)
    $strict = ($doc.DocumentElement.NamespaceURI -ne $script:pocNsMain)
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace("m", $doc.DocumentElement.NamespaceURI)
    $date1904 = $false
    $pr = $doc.SelectSingleNode("/m:workbook/m:workbookPr", $ns)
    if ($pr) { $v = $pr.GetAttribute("date1904"); $date1904 = ($v -eq "1" -or $v -eq "true") }
    $rels = pocReadRels $zip $wbPart
    $stylesPart = $null; $sstPart = $null
    foreach ($r in $rels.Values) {
        if ($r.Type -like "*/styles") { $stylesPart = $r.Target }
        if ($r.Type -like "*/sharedStrings") { $sstPart = $r.Target }
    }
    $sheets = New-Object System.Collections.Generic.List[object]
    foreach ($s in $doc.SelectNodes("/m:workbook/m:sheets/m:sheet", $ns)) {
        $rid = $s.GetAttribute("id", $doc.DocumentElement.GetNamespaceOfPrefix("r"))
        if (-not $rid) { foreach ($a in $s.Attributes) { if ($a.LocalName -eq "id") { $rid = $a.Value } } }
        $rel = $rels[$rid]
        $sheets.Add(@{
            Name = [regex]::Replace($s.GetAttribute("name"), '_x([0-9A-Fa-f]{4})_', { param($m) [string][char][Convert]::ToInt32($m.Groups[1].Value, 16) }); State = $s.GetAttribute("state")
            Part = $(if ($rel) { $rel.Target } else { $null }); Type = $(if ($rel) { $rel.Type } else { "" })
        })
    }
    return @{
        Zip = $zip; Strict = $strict; Date1904 = $date1904; Sheets = $sheets
        Styles = (pocReadStyles $zip $stylesPart)
        SharedStrings = (pocReadSharedStrings $zip $sstPart)
    }
}

function pocReadSheetCells($zip, [string]$part) {
    # シートの部品を流れで読み、セルの一覧とシートの設定を返す。
    # セル: @{ Row; Col; T; V; S; F（数式があるか）; Inline }
    $entry = pocGetEntry $zip $part
    $cells = New-Object System.Collections.Generic.List[object]
    $info = @{ Cells = $cells; ShowZeros = $true; ShowFormulas = $false; HiddenRows = @{}; HiddenCols = (New-Object System.Collections.Generic.List[object]); Merges = (New-Object System.Collections.Generic.List[string]); HasConditional = $false; HasFilter = $false }
    if ($null -eq $entry) { return $info }
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $stream = $entry.Open()
    $reader = [System.Xml.XmlReader]::Create($stream, $settings)
    try {
        $row = 0; $col = 0
        $cur = $null
        $inV = $false; $inIs = $false; $inT = $false; $inPh = $false
        $vb = New-Object System.Text.StringBuilder
        $ib = New-Object System.Text.StringBuilder
        $tb = New-Object System.Text.StringBuilder
        $tPreserve = $false
        while ($reader.Read()) {
            $nt = $reader.NodeType
            if ($nt -eq [System.Xml.XmlNodeType]::Element) {
                $n = $reader.LocalName
                $empty = $reader.IsEmptyElement
                switch ($n) {
                    "row" {
                        $r = $reader.GetAttribute("r")
                        $row = if ($r) { [int]$r } else { $row + 1 }
                        $col = 0
                        if ($reader.GetAttribute("hidden") -eq "1" -or $reader.GetAttribute("hidden") -eq "true") { $info.HiddenRows[$row] = $true }
                    }
                    "c" {
                        $r = $reader.GetAttribute("r")
                        if ($r) { $rc = pocParseRef $r; $row = $rc[0]; $col = $rc[1] } else { $col++ }
                        $s = $reader.GetAttribute("s")
                        $cur = @{ Row = $row; Col = $col; T = $reader.GetAttribute("t"); V = $null; S = $(if ($s) { [int]$s } else { 0 }); F = $false; Inline = $null; Vm = $reader.GetAttribute("vm"); Cm = $reader.GetAttribute("cm") }
                        [void]$vb.Clear(); [void]$ib.Clear()
                        if ($empty) { $cells.Add($cur); $cur = $null }
                    }
                    "v" { $inV = -not $empty }
                    "f" { if ($cur) { $cur.F = $true } }
                    "is" { $inIs = -not $empty }
                    "rPh" { $inPh = -not $empty }
                    "t" { $inT = -not $empty; $tPreserve = ($reader.GetAttribute("xml:space") -eq "preserve"); [void]$tb.Clear() }
                    "sheetView" {
                        if ($reader.GetAttribute("showZeros") -eq "0" -or $reader.GetAttribute("showZeros") -eq "false") { $info.ShowZeros = $false }
                        if ($reader.GetAttribute("showFormulas") -eq "1" -or $reader.GetAttribute("showFormulas") -eq "true") { $info.ShowFormulas = $true }
                    }
                    "col" {
                        if ($reader.GetAttribute("hidden") -eq "1" -or $reader.GetAttribute("hidden") -eq "true") {
                            $info.HiddenCols.Add(@([int]$reader.GetAttribute("min"), [int]$reader.GetAttribute("max")))
                        }
                    }
                    "mergeCell" { $info.Merges.Add($reader.GetAttribute("ref")) }
                    "conditionalFormatting" { $info.HasConditional = $true }
                    "autoFilter" { $info.HasFilter = $true }
                }
            } elseif ($nt -eq [System.Xml.XmlNodeType]::EndElement) {
                switch ($reader.LocalName) {
                    "v" { $inV = $false }
                    "is" { $inIs = $false }
                    "rPh" { $inPh = $false }
                    "t" {
                        if ($inIs -and -not $inPh) { [void]$ib.Append((pocTrimUnpreserved $tb.ToString() $tPreserve)) }
                        $inT = $false
                    }
                    "c" {
                        if ($cur) {
                            if ($vb.Length -gt 0 -or $null -ne $cur.T) { $cur.V = $vb.ToString() }
                            if ($cur.T -eq "inlineStr") { $cur.Inline = $ib.ToString() }
                            $cells.Add($cur); $cur = $null
                        }
                    }
                }
            } elseif ($nt -eq [System.Xml.XmlNodeType]::Text -or $nt -eq [System.Xml.XmlNodeType]::SignificantWhitespace -or $nt -eq [System.Xml.XmlNodeType]::Whitespace -or $nt -eq [System.Xml.XmlNodeType]::CDATA) {
                if ($inV) { [void]$vb.Append($reader.Value) }
                elseif ($inIs -and $inT -and -not $inPh) { [void]$tb.Append($reader.Value) }
            }
        }
    } finally { $reader.Dispose(); $stream.Dispose() }
    return $info
}
