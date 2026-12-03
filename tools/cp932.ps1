# Shift_JIS（CP932）で表せない文字を見つける。コミット前と CI の検査（tools\check_commit.ps1）と、
# テスト（tests\meta\encoding.Tests.ps1 の scripts\ の検査・tests\tools\new_single_script.Tests.ps1 の単一 .ps1 の検査）が
# 同じ判定を使うよう、ここにだけ置く。
# best-fit（近い字への置き換え）を使わないので、`〜`（U+301C）のように別の字に化ける字も見つかる。
function findNonCp932Chars {
    # 行ごとに、CP932 で表せない文字を "<行番号>: <文字> (U+XXXX)" の一覧で返す。無ければ空。
    # 符号位置ごとに数える（サロゲートペアの字は 1 個の U+XXXXX にまとめる）
    param ([string[]]$lines)

    $strict = [Text.Encoding]::GetEncoding(932, [Text.EncoderExceptionFallback]::new(), [Text.DecoderExceptionFallback]::new())
    $found = [System.Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        if ($line -notmatch '[^\x00-\x7F]') { continue }
        $k = 0
        while ($k -lt $line.Length) {
            $length = 1
            if ([char]::IsHighSurrogate($line[$k]) -and $k + 1 -lt $line.Length -and [char]::IsLowSurrogate($line[$k + 1])) { $length = 2 }
            $text = $line.Substring($k, $length)
            $k += $length
            if ($length -eq 1 -and [int]$text[0] -lt 0x80) { continue }
            try { [void]$strict.GetBytes($text) }
            catch {
                $code = if ($length -eq 2) { [char]::ConvertToUtf32($text, 0) } else { [int]$text[0] }
                $found.Add(("{0}: {1} (U+{2:X4})" -f ($i + 1), $text, $code))
            }
        }
    }
    return , $found.ToArray()
}
