# PoC: 読んだセルを、Excel のテキスト保存（xlUnicodeText）＋ formatTsv と同じ形の TSV にする。

function pocQuoteField([string]$text) {
    # Excel のテキスト保存が " で囲む条件（仮。実機で確かめて直す）
    if ($text.IndexOfAny([char[]]@('"', "`t", "`r", "`n", ',')) -ge 0) {
        return '"' + $text.Replace('"', '""') + '"'
    }
    return $text
}

function pocBuildSheetTsv([hashtable]$wb, [hashtable]$info, [hashtable]$cellMap = $null, $unsupportedCells = $null) {
    # A1 を左上にした TSV の文字列（formatTsv の前）を返す。$cellMap を渡すと「行,列」→ セルを入れる。
    # $unsupportedCells（List）を渡すと、未対応の部品のセルで止めずに印「«未対応:部品»」を入れて続け、そのセルを足す
    $rows = New-Object 'System.Collections.Generic.SortedDictionary[int,object]'
    foreach ($c in $info.Cells) {
        if ($null -ne $unsupportedCells) {
            try { $text = pocFormatCell $c $wb $info }
            catch [PocUnsupported] { $text = "«未対応:$($_.Exception.Part)»"; $unsupportedCells.Add(@{ Cell = $c; Part = $_.Exception.Part; Message = $_.Exception.Message }) }
            catch { $text = "«未対応:error»"; $unsupportedCells.Add(@{ Cell = $c; Part = "error"; Message = $_.Exception.Message }) }
        } else {
            $text = pocFormatCell $c $wb $info
        }
        if ($null -eq $text) { continue }
        if ($null -ne $cellMap) { $cellMap["$($c.Row),$($c.Col)"] = $c }
        if (-not $rows.ContainsKey($c.Row)) { $rows[$c.Row] = New-Object 'System.Collections.Generic.SortedDictionary[int,string]' }
        $rows[$c.Row][$c.Col] = $text
    }
    $sb = New-Object System.Text.StringBuilder
    $line = 1
    foreach ($r in $rows.Keys) {
        while ($line -lt $r) { [void]$sb.Append("`r`n"); $line++ }
        $col = 1
        foreach ($kv in $rows[$r].GetEnumerator()) {
            while ($col -lt $kv.Key) { [void]$sb.Append("`t"); $col++ }
            [void]$sb.Append((pocQuoteField $kv.Value))
        }
        [void]$sb.Append("`r`n"); $line++
    }
    return $sb.ToString()
}
