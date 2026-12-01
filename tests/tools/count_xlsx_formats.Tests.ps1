# 書式の棚卸しの道具（tools/count_xlsx_formats.ps1）のテスト。試験ブック（tests\testdata\xlsx_answers\books）を数える
BeforeAll {
    $tool = "$PSScriptRoot\..\..\tools\count_xlsx_formats.ps1"
    $books = "$PSScriptRoot\..\testdata\xlsx_answers\books"

    function countOf {
        # 1 冊（かフォルダ）を数え、項目 → @{ ブック; セル } の hashtable を返す
        param ([string[]]$path)
        $result = @{}
        foreach ($row in @(& $tool -Path $path)) { $result[$row.項目] = $row }
        return $result
    }
}

Describe "count_xlsx_formats.ps1" -Tag Io {
    It "Excel に回す見込みの形を、ブックごとに見分ける: <book> → <item>" -TestCases @(
        @{ book = "matrix_number_1904.xlsx"; item = "形:1904 年起点" }
        @{ book = "calc_old.xlsx"; item = "形:calcId が無い・古い（開くと全部を計算し直す）" }
        @{ book = "calc_fullload.xlsx"; item = "形:fullCalcOnLoad" }
        @{ book = "cond_format.xlsx"; item = "形:条件付き書式の表示形式（dxf の numFmt）" }
        @{ book = "probe_layout.xlsx"; item = "形:数式を表示するシート" }
        @{ book = "probe_layout.xlsx"; item = "形:数式の結果が無い" }
    ) {
        $counts = countOf (Join-Path $books $book)
        $counts.ContainsKey($item) | Should -Be $true
        $counts[$item].ブック | Should -Be 1
    }

    It "当てはまらない形は出さない（calcId が今の Excel のブック）" {
        $counts = countOf (Join-Path $books "calc_excel.xlsx")
        (@($counts.Keys | Where-Object { $_ -like "形:*" }) -join ", ") | Should -Be ""
    }

    It "書式ごとに数値のセルを数える（組み込みは番号、ユーザー定義は部品の種類）" {
        $counts = countOf (Join-Path $books "matrix_number.xlsx")
        $counts["全体:ブック"].ブック | Should -Be 1
        # 1 行目と A 列は見出しの文字。値の列は 24、書式の行は組み込み 55・ユーザー定義 147
        $counts["全体:数値のセル"].セル | Should -Be (24 * (55 + 147))
        $counts["組み込み:014"].セル | Should -Be 24
        $counts["全体:ユーザー定義の書式の数値のセル"].セル | Should -Be (24 * 147)
        $counts["ユーザー定義:漢数字"].セル | Should -Be (24 * 19)
        $counts["ユーザー定義:システムの日付時刻"].セル | Should -Be (24 * 2)
    }

    It "ZIP でないブックは、ZIP でないと数え、止まらない" {
        $broken = Join-Path $TestDrive "壊れた.xlsx"
        [System.IO.File]::WriteAllText($broken, "zip ではない")
        $counts = countOf $broken
        $counts["形:ZIP でない（暗号化・旧形式・壊れたもの）"].ブック | Should -Be 1
        $counts.ContainsKey("全体:読めたブック") | Should -Be $false
    }

    It "セルの値・シート名・ファイル名・書式コードの中身を出さない" {
        $out = Join-Path $TestDrive "counts.tsv"
        [void](& $tool -Path $books -Out $out)
        $text = [System.IO.File]::ReadAllText($out)
        foreach ($secret in @("matrix", "数値1904", "様", "多", "円", "▲", "yyyy", "abc", "全角")) {
            $text.Contains($secret) | Should -Be $false -Because "「$secret」を出さない"
        }
    }
}
