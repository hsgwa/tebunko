# TSV とセルの文字列（shared\core\text.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "replaceCellNewLine" -Tag Io {
    It "ダブルクォート内の改行（LF・CR・CRLF）をセル内改行の文字に置き換え、外の改行は残す" {
        replaceCellNewLine "`"a`nb`rc`r`nd`"`te`r`n" | Should -Be "`"a${cellNewLine}b${cellNewLine}c${cellNewLine}d`"`te`r`n"
    }
}

Describe "formatTsv" -Tag Io {
    It "行末の空セルと末尾の空行を取り除き、途中の空行は残す" {
        $lines = (formatTsv "a`tb`t`t`r`n`t`r`nc  `r`n`t`r`n") -split "`r`n"
        $lines.Count | Should -Be 3
        $lines[0] | Should -Be "a`tb"
        $lines[1] | Should -Be ""
        $lines[2] | Should -Be "c  "
    }

    It "セル内改行を含む行を1行にまとめる" {
        $lines = (formatTsv "`"x`r`ny`"`tz`r`nw`r`n") -split "`r`n"
        $lines.Count | Should -Be 2
        $lines[0] | Should -Be "`"x${cellNewLine}y`"`tz"
        $lines[1] | Should -Be "w"
    }

    It "出力範囲の左上の位置に合わせて、先頭に空行・空セルを補う（D5 → 5行目の4列目）" {
        $lines = (formatTsv "a`t`tb`r`n`r`nc`r`n" 5 4) -split "`r`n"
        $lines.Count | Should -Be 7
        $lines[0..3] -join "|" | Should -Be "|||"
        $lines[4] | Should -Be "`t`t`ta`t`tb"
        $lines[5] | Should -Be ""
        $lines[6] | Should -Be "`t`t`tc"
    }

    It "空白だけなら空文字を返す" {
        formatTsv "`t `t`r`n`r`n" 3 2 | Should -Be ""
    }
}

Describe "countTsvFields" -Tag Io {
    It "タブ区切りのセル数を返す" {
        countTsvFields "a`t`tb" | Should -Be 3
        countTsvFields "" | Should -Be 1
    }

    It "先頭のセルが空でも数え落とさない" {
        countTsvFields "`tb`tc" | Should -Be 3
        countTsvFields "`t`"b`tc`"" | Should -Be 2
        countTsvFields "`t" | Should -Be 2
    }

    It '" で始まるセル内のタブ・改行は区切りとしない' {
        countTsvFields "a`t`"左`t右`"`t`"`"`"x`"`"`"" | Should -Be 3
        countTsvFields "`"1行目`n2行目`"`tb" | Should -Be 2
    }

    It '" で始まらないセルの " は囲みとしない' {
        countTsvFields "a`"b`tc`"d" | Should -Be 2
    }
}

Describe "toColumnName" -Tag Io {
    It "列番号を列名に変換する" {
        toColumnName 1 | Should -Be "A"
        toColumnName 26 | Should -Be "Z"
        toColumnName 27 | Should -Be "AA"
        toColumnName 702 | Should -Be "ZZ"
        toColumnName 703 | Should -Be "AAA"
        toColumnName 16384 | Should -Be "XFD"
    }
}

Describe "splitTsvCells" -Tag Io {
    It 'ダブルクォートで囲まれたセルはタブを含んでも1セルとし、囲みを外して "" を " に戻す' {
        $cells = splitTsvCells "a`t`"b`tc`"`t`"d`"`"e`"`t"
        $cells.Count | Should -Be 4
        $cells[0] | Should -Be "a"
        $cells[1] | Should -Be "b`tc"
        $cells[2] | Should -Be "d`"e"
        $cells[3] | Should -Be ""
    }

    It "1セルでも配列で返す" {
        (splitTsvCells "a").Count | Should -Be 1
    }

    It "先頭のセルが空でも次のセルを落とさない" {
        $cells = splitTsvCells "`tりんご`t`"x`ty`""
        $cells.Count | Should -Be 3
        $cells[0] | Should -Be ""
        $cells[1] | Should -Be "りんご"
        $cells[2] | Should -Be "x`ty"
    }
}

Describe "testTextTrimmed" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ちょうど入る"; actual = 100.0; required = 100.0; expected = $false }
        @{ name = "入って余る"; actual = 100.0; required = 60.0; expected = $false }
        @{ name = "1px 超えると切れている"; actual = 100.0; required = 101.0; expected = $true }
        @{ name = "誤差の内の超過は切れていない"; actual = 100.0; required = 100.4; expected = $false }
        @{ name = "誤差ちょうどの超過も切れていない"; actual = 100.0; required = 100.5; expected = $false }
        @{ name = "幅 0（まだ配置されていない）は切れていない"; actual = 0.0; required = 80.0; expected = $false }
        @{ name = "文字が空なら切れていない"; actual = 100.0; required = 0.0; expected = $false }
    ) {
        param ($name, $actual, $required, $expected)
        testTextTrimmed $actual $required | Should -Be $expected
    }

    It "誤差を渡せる" {
        testTextTrimmed 100 101 2 | Should -Be $false
        testTextTrimmed 100 103 2 | Should -Be $true
    }
}

Describe "formatTime" -Tag Unit {
    # 当日かどうかで形が変わるため、入力は実行時の今日の日付（Get-Date）から It の中で作る
    It "<name>" -TestCases @(
        @{ name = "空なら空"; daysAgo = $null; expected = { "" } }
        @{ name = "当日は時刻だけ"; daysAgo = 0; expected = { "9:05" } }
        @{ name = "前の日は月日つき"; daysAgo = 1; expected = { "$((Get-Date).Date.AddDays(-1).ToString('M/d')) 9:05" } }
        @{ name = "ずっと前の日は月日つき"; daysAgo = 3650; expected = { "$((Get-Date).Date.AddDays(-3650).ToString('M/d')) 9:05" } }
    ) {
        param ($name, $daysAgo, $expected)

        $time = if ($null -eq $daysAgo) { $null } else { (Get-Date).Date.AddDays(-$daysAgo).AddHours(9).AddMinutes(5) }
        formatTime $time | Should -Be (& $expected)
    }
}

Describe "toSafeFileName" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ファイル名に使えない文字を全角に変換する"; text = 'a<b>c\d*e:f?g|h'; expected = 'a＜b＞c￥d＊e：f？g｜h' }
        @{ name = "スラッシュを全角に変換する"; text = 'a/b'; expected = 'a／b' }
        @{ name = "ダブルクォートを全角に変換する"; text = 'a"b'; expected = 'a”b' }
        @{ name = "使える文字はそのまま返す"; text = 'シート1 (2)'; expected = 'シート1 (2)' }
    ) {
        param($name, $text, $expected)
        toSafeFileName $text | Should -Be $expected
    }
}

Describe "getFolderNameProblemText" -Tag Unit {
    It "「<name>」が使えるか: <usable>" -TestCases @(
        @{ name = "営業部 2025"; usable = $true }
        @{ name = "CONSOLE"; usable = $true }
        @{ name = ("あ" * 255); usable = $true }
        @{ name = ""; usable = $false }
        @{ name = " 営業"; usable = $false }
        @{ name = "営業　"; usable = $false }
        @{ name = ("あ" * 256); usable = $false }
        @{ name = ".."; usable = $false }
        @{ name = "営業."; usable = $false }
        @{ name = "a\b"; usable = $false }
        @{ name = "a/b"; usable = $false }
        @{ name = "a:b"; usable = $false }
        @{ name = "con"; usable = $false }
        @{ name = "NUL.txt"; usable = $false }
        @{ name = "LPT1"; usable = $false }
    ) {
        $problem = getFolderNameProblemText $name
        ($problem -eq "") | Should -Be $usable
    }

    It "予約名を許すとき、「<name>」が使えるか: <usable>（予約名以外は同じ決まり）" -TestCases @(
        @{ name = "aux.backup"; usable = $true }
        @{ name = "CON.txt"; usable = $true }
        @{ name = "con"; usable = $true }
        @{ name = "LPT1"; usable = $true }
        @{ name = "営業部 2025"; usable = $true }
        @{ name = ""; usable = $false }
        @{ name = ".."; usable = $false }
        @{ name = " con"; usable = $false }
        @{ name = "con."; usable = $false }
        @{ name = "a\b"; usable = $false }
        @{ name = "a:b"; usable = $false }
        @{ name = ("あ" * 256); usable = $false }
    ) {
        $problem = getFolderNameProblemText $name $true
        ($problem -eq "") | Should -Be $usable
    }
}

Describe "testPlainFolderName" -Tag Unit {
    It "「<name>」が使えるか: <usable>" -TestCases @(
        @{ name = "営業部"; usable = $true }
        @{ name = "aux.backup"; usable = $true }
        @{ name = "CON"; usable = $true }
        @{ name = "営業."; usable = $true }
        @{ name = "営業 "; usable = $true }
        @{ name = ("あ" * 255); usable = $true }
        @{ name = ""; usable = $false }
        @{ name = "."; usable = $false }
        @{ name = ".."; usable = $false }
        @{ name = ("あ" * 256); usable = $false }
        @{ name = "a\b"; usable = $false }
        @{ name = "a/b"; usable = $false }
        @{ name = "a:b"; usable = $false }
    ) {
        (testPlainFolderName $name) | Should -Be $usable
    }
}

Describe "formatDisplayText" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ふつうの文字はそのまま"; text = "見積 (2)　a-b.xlsx"; keep = $false; expected = "見積 (2)　a-b.xlsx" }
        @{ name = "向きを変える文字（RLO）を U+FFFD にする"; text = "a" + [string][char]0x202E + "b"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" }
        @{ name = "U+061C を U+FFFD にする"; text = "a" + [string][char]0x061C + "b"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" }
        @{ name = "C0 制御文字を U+FFFD にする"; text = "a" + [string][char]1 + "b"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" }
        @{ name = "DEL を U+FFFD にする"; text = "a" + [string][char]0x7F + "b"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" }
        @{ name = "C1 制御文字（U+0085）を U+FFFD にする"; text = "a" + [string][char]0x85 + "b"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" }
        @{ name = "既定では改行・タブも置き換える"; text = "a`tb`n"; keep = $false; expected = "a" + [string][char]0xFFFD + "b" + [string][char]0xFFFD }
        @{ name = "-keepLineBreaks なら、タブと改行は残す"; text = "a`tb`r`nc" + [string][char]1; keep = $true; expected = "a`tb`r`nc" + [string][char]0xFFFD }
    ) {
        param ($name, $text, $keep, $expected)
        if ($keep) { formatDisplayText $text -keepLineBreaks | Should -BeExactly $expected }
        else { formatDisplayText $text | Should -BeExactly $expected }
    }
}

Describe "splitTsvCells（速い道・組み立て済みの正規表現と、元の分け方の突き合わせ）" -Tag Unit {
    BeforeAll {
        # 元の分け方（セルごとに正規表現で囲みを外す）。速くした今の splitTsvCells が、これと同じ結果を返すこと
        function script:splitTsvCellsReference {
            param ([string]$line)
            $cells = New-Object System.Collections.Generic.List[string]
            foreach ($match in [regex]::Matches("`t${line}", '\t(?:"(?:[^"]|"")*"[^\t]*|[^\t]*)')) {
                $cell = $match.Value.Substring(1)
                if ($cell -match '^"(?<inner>(?:[^"]|"")*)"(?<rest>.*)$') {
                    $cell = $Matches.inner.Replace('""', '"') + $Matches.rest
                }
                $cells.Add($cell)
            }
            return , $cells.ToArray()
        }
    }

    It "<name>" -ForEach @(
        @{ name = "囲みが無い"; line = "a`tb`t`tc" }
        @{ name = "空の行"; line = "" }
        @{ name = "タブだけ"; line = "`t`t" }
        @{ name = "囲んだセル（タブ・`"`" を含む）"; line = "a`t`"b`tc`"`t`"d`"`"e`"`tf" }
        @{ name = "桁区切りの数値を囲んだセル"; line = "1`t`"346,965`"`t`"1,234`"" }
        @{ name = "閉じていない囲み"; line = "`"a`tb`tc" }
        @{ name = "閉じた囲みの後ろに文字が続く"; line = "`"a`"b`t`"c`"`"d`"e`"f`tg" }
        @{ name = "囲みが途中にある（セルの先頭ではない）"; line = "a`"b`tc`"d`te" }
        @{ name = "囲みの中の CR・U+2028"; line = "`"a`rb$([char]0x2028)c`"`td" }
        @{ name = "囲みだけのセル・空の囲み"; line = "`"`"`t`"`"`"`"`t`"" }
        @{ name = "閉じた囲みの後ろに LF（セルの末尾の 1 つだけ）"; line = "`"a`"b`n`tc" }
        @{ name = "閉じた囲みの後ろの途中に LF"; line = "`"a`"b`nc`td" }
        @{ name = "閉じた囲みの後ろが LF だけ"; line = "`"a`"`n`tc" }
        @{ name = "閉じた囲みの後ろに LF が 2 つ"; line = "`"a`"b`n`n`tc" }
        @{ name = "囲みの中の LF"; line = "`"a`nb`"`tc" }
        @{ name = "囲まないセルの LF"; line = "a`nb`t`"c`"" }
    ) {
        $expected = splitTsvCellsReference $line
        $actual = splitTsvCells $line
        $actual.Count | Should -Be $expected.Count
        for ($i = 0; $i -lt $expected.Count; $i++) { $actual[$i] | Should -BeExactly $expected[$i] }
    }
}

Describe "testSameName・newNameTable" -Tag Unit {
    It "大文字と小文字だけ違う名前は同じ、ソフトハイフン・ハイフンだけ違う名前は別（<a> と <b>）" -TestCases @(
        @{ a = "ab.xlsx"; b = "AB.xlsx"; same = $true },
        @{ a = "ab.xlsx"; b = "a$([char]0xAD)b.xlsx"; same = $false },
        @{ a = "ab.xlsx"; b = "a-b.xlsx"; same = $false },
        @{ a = "ab.xlsx"; b = "a$([char]0x200D)b.xlsx"; same = $false },
        @{ a = "$([char]0xE9).xlsx"; b = "e$([char]0x301).xlsx"; same = $false },
        @{ a = "strasse.xlsx"; b = "stra$([char]0xDF)e.xlsx"; same = $false }
    ) {
        param ($a, $b, $same)
        testSameName $a $b | Should -Be $same
        $table = newNameTable
        $table[$a] = 1
        $table.ContainsKey($b) | Should -Be $same
        $ordered = newOrderedNameTable
        $ordered[$a] = 1
        $ordered.Contains($b) | Should -Be $same
    }
}

Describe "testSameNameExactly・testNameInList・getUniqueNames" -Tag Unit {
    It "testSameNameExactly は大文字と小文字も、ソフトハイフンも区別する（<a> と <b>）" -TestCases @(
        @{ a = "ab"; b = "ab"; same = $true },
        @{ a = "ab"; b = "AB"; same = $false },
        @{ a = "ab"; b = "a$([char]0xAD)b"; same = $false }
    ) {
        param ($a, $b, $same)
        testSameNameExactly $a $b | Should -Be $same
    }

    It "testNameInList は大文字と小文字を区別せず、ソフトハイフンは区別する" {
        testNameInList "AB" @("x", "ab") | Should -BeTrue
        testNameInList "a$([char]0xAD)b" @("ab") | Should -BeFalse
        testNameInList "ab" @() | Should -BeFalse
    }

    It "getUniqueNames は最初に出た順のまま、大文字と小文字だけ違う名前をまとめ、ソフトハイフンだけ違う名前は残す。空は除く" {
        $unique = getUniqueNames @("b", "ab", "", "AB", "a$([char]0xAD)b", "b")
        convertToCharCodes $unique | Should -Be (convertToCharCodes @("b", "ab", "a$([char]0xAD)b"))
        (getUniqueNames @()).Count | Should -Be 0
    }
}

Describe "getSortedNames" -Tag Unit {
    It "名前の順（sortByCultureThenOrdinal）に並べた配列を返し、元の並びは変えない。空・`$null の要素は除く" {
        $names = @("b", "a$([char]0xAD)b", $null, "ab", "A")

        $sorted = getSortedNames $names

        convertToCharCodes $sorted | Should -Be (convertToCharCodes @("A", "ab", "a$([char]0xAD)b", "b"))
        $names[0] | Should -BeExactly "b"
        (getSortedNames @()).Count | Should -Be 0
    }
}

Describe "sortByCultureThenOrdinal" -Tag Unit {
    It "現在のカルチャ・大文字と小文字を区別しない順に並べ、それで同じになる鍵（<case>）は序数の順にする。入れた順によらず同じ並びになる" -TestCases @(
        @{ case = "ソフトハイフン"; keys = @("ab", "a$([char]0xAD)b", "B", "a"); expected = @("a", "ab", "a$([char]0xAD)b", "B") },
        @{ case = "大文字と小文字"; keys = @("b", "A", "a", "B"); expected = @("A", "a", "B", "b") }
    ) {
        param ($case, $keys, $expected)
        foreach ($order in @($keys), @($keys[($keys.Count - 1)..0])) {
            $keyArray = [string[]]$order
            $items = [object[]]@($order | ForEach-Object { "item:$_" })
            sortByCultureThenOrdinal $keyArray $items
            # -BeExactly はカルチャの比べなので、文字コードの並びで比べる
            convertToCharCodes $keyArray | Should -Be (convertToCharCodes $expected)
            convertToCharCodes $items | Should -Be (convertToCharCodes @($expected | ForEach-Object { "item:$_" }))
        }
    }
}
