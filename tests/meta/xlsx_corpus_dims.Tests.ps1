# .xlsx の試験ブックの期待の表（tests\testdata\xlsx_answers\manifest.tsv）の dims（ブックが確かめる軸の値の ID）が、
# 全部 docs\design\testing\xlsx-corpus.md の表に載っていることのテスト。ブックや軸の値を足したときに、軸と値の一覧が古くならないように。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\..\helpers\xlsx_manifest.ps1"
}

Describe ".xlsx の試験ブックの軸と値の一覧" -Tag Meta {
    It "manifest の dims の ID は、全部 xlsx-corpus.md に `ID` の形（` で囲んだ形）で載っている" {
        $doc = [System.IO.File]::ReadAllText("$here\..\docs\design\testing\xlsx-corpus.md", [System.Text.Encoding]::UTF8)
        $ids = @((readXlsxManifest "$testDataDir\xlsx_answers") | ForEach-Object { $_.Dims } | Sort-Object -Unique)
        $ids.Count | Should -BeGreaterThan 0
        (@($ids | Where-Object { -not $doc.Contains("``$_``") }) -join ", ") | Should -Be ""
    }
}
