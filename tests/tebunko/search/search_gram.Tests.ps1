# 2-gram の決まり（tebunko\search\search_gram.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "addTextGrams" -Tag Unit {
    It "隣り合う 2 文字を uint32 にして集合に足す（英字の大小は小文字にそろえる）" {
        $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
        addTextGrams $set "abCd"
        $set.Count | Should -Be 3
        $set.Contains([uint32]([int][char]"a" + 65536 * [int][char]"b")) | Should -BeTrue
        $set.Contains([uint32]([int][char]"c" + 65536 * [int][char]"d")) | Should -BeTrue
        $set.Contains([uint32]([int][char]"a" + 65536 * [int][char]"c")) | Should -BeFalse
    }

    It "1 文字・空の本文" {
        $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
        addTextGrams $set "a"
        addTextGrams $set ""
        $set.Count | Should -Be 0
    }
}

Describe "getSearchGramValues" -Tag Unit {
    It "隣り合う 2 文字を uint32 にし（先の文字 + 65536 * 後の文字）、小文字にそろえる" {
        $values = getSearchGramValues "AB"
        $values.Count | Should -Be 1
        $values[0] | Should -Be ([uint32]([int][char]"a" + 65536 * [int][char]"b"))
    }

    It "本文の 2-gram（addTextGrams）に、本文に含まれる語の 2-gram がすべて入る" -TestCases @(
        @{ text = "保守サービスの見積"; word = "サービス" }
        @{ text = "Hello World"; word = "LO WO" }
        @{ text = "x ab y"; word = "ab" }
    ) {
        $set = New-Object "System.Collections.Generic.HashSet[uint32]"
        addTextGrams $set $text
        foreach ($gram in (getSearchGramValues $word)) {
            $set.Contains($gram) | Should -BeTrue
        }
    }

    It "空・1 文字は空" {
        (getSearchGramValues "").Count | Should -Be 0
        (getSearchGramValues "a").Count | Should -Be 0
    }

    It "多いときは searchGramMax 個に間引く" {
        $word = -join (0..40 | ForEach-Object { [char](0x4E00 + $_) })
        (getSearchGramValues $word).Count | Should -Be ${searchGramMax}
    }
}

Describe "skipRegexClass・skipRegexGroup" -Tag Unit {
    It "skipRegexClass <pattern> -> <expected>" -TestCases @(
        @{ pattern = '[ab]c'; expected = 4 }
        @{ pattern = '[^]a]c'; expected = 5 }
        @{ pattern = '[a\]b]c'; expected = 6 }
        @{ pattern = '[a-z-[aeiou]]c'; expected = -1 }
        @{ pattern = '[[]a]c'; expected = -1 }
        @{ pattern = '[ab'; expected = -1 }
    ) {
        skipRegexClass $pattern 0 | Should -Be $expected
    }

    It "skipRegexGroup <pattern> -> <expected>" -TestCases @(
        @{ pattern = '(ab)c'; expected = 4 }
        @{ pattern = '(a(b)c)d'; expected = 7 }
        @{ pattern = '(a[)]b)c'; expected = 7 }
        @{ pattern = '(a\)b)c'; expected = 6 }
        @{ pattern = '(a(?:b))c'; expected = 8 }
        @{ pattern = '(a(?=b))c'; expected = -1 }
        @{ pattern = '(ab'; expected = -1 }
    ) {
        skipRegexGroup $pattern 0 | Should -Be $expected
    }
}

Describe "readRegexEscape" -Tag Unit {
    It "<pattern> -> 次 <next>・文字 <literal>" -TestCases @(
        @{ pattern = '\.a'; next = 2; literal = '.' }
        @{ pattern = '\da'; next = 2; literal = $null }
        @{ pattern = '\x41a'; next = 4; literal = $null }
        @{ pattern = '\u0041a'; next = 6; literal = $null }
        @{ pattern = '\k<n>a'; next = 5; literal = $null }
        @{ pattern = '\k'; next = -1; literal = $null }
        @{ pattern = '\12a'; next = 3; literal = $null }
        @{ pattern = '\'; next = -1; literal = $null }
    ) {
        $got = readRegexEscape $pattern 0
        $got.Next | Should -Be $next
        $got.Literal | Should -Be $literal
    }
}

Describe "getRegexRequiredText" -Tag Unit {
    It "<pattern> -> <expected>" -TestCases @(
        @{ pattern = '見積.*書'; expected = '見積 書' }
        @{ pattern = '請求書\d+'; expected = '請求書' }
        @{ pattern = 'ab?c'; expected = 'a c' }
        @{ pattern = 'ab+c'; expected = 'ab c' }
        @{ pattern = 'a{2}bc'; expected = 'bc' }
        @{ pattern = '\(株\)山田'; expected = '(株)山田' }
        @{ pattern = '[見積]書類'; expected = '書類' }
        @{ pattern = '(見積)書類'; expected = '書類' }
        @{ pattern = '(?:見積)書類'; expected = '書類' }
        @{ pattern = '第\d+期 決算'; expected = '第 期 決算' }
        @{ pattern = '見積|請求'; expected = '' }
        @{ pattern = '(?i)abc'; expected = '' }
        @{ pattern = '(?=ab)cd'; expected = '' }
        @{ pattern = '(?x)a b'; expected = '' }
        @{ pattern = '(a(?=b))cd'; expected = '' }
        @{ pattern = '^\d{5}\t'; expected = '' }
        @{ pattern = 'a'; expected = 'a' }
        @{ pattern = '[ab'; expected = '' }
        @{ pattern = 'a\.?b'; expected = 'a b' }
        @{ pattern = '\(株\)+山田'; expected = '(株) 山田' }
        @{ pattern = '(ab)?cd'; expected = 'cd' }
        @{ pattern = '[ab]+cd'; expected = 'cd' }
        @{ pattern = '\d*cd'; expected = 'cd' }
        @{ pattern = 'ab{1,3}?c'; expected = 'a c' }
        @{ pattern = 'ab+?c'; expected = 'ab c' }
        @{ pattern = 'a{x}bc'; expected = '' }
        @{ pattern = 'a{x'; expected = '' }
        @{ pattern = 'ab{c|d}ef'; expected = '' }
        @{ pattern = '{x|y}zw'; expected = '' }
        @{ pattern = 'a{1|(b)}cd'; expected = '' }
        @{ pattern = 'a{,5}bc'; expected = '' }
        @{ pattern = 'a{2,}bc'; expected = 'bc' }
        @{ pattern = 'a{2,3}bc'; expected = 'bc' }
        @{ pattern = '[[]a|b]cd'; expected = '' }
        @{ pattern = '[[]ab]cd'; expected = '' }
        @{ pattern = '[a\-[b]|x]cd'; expected = '' }
        @{ pattern = '[-[b]|x]cd'; expected = '' }
        @{ pattern = '[^-[b]|x]cd'; expected = '' }
        @{ pattern = '[a\-[b]|x]]cd'; expected = '' }
        @{ pattern = '\p{L'; expected = '' }
        @{ pattern = 'ab\'; expected = '' }
        @{ pattern = 'ab)c'; expected = '' }
        @{ pattern = 'ＡＢ.*ｃ'; expected = 'ＡＢ ｃ' }
        @{ pattern = 'a ?bc'; expected = 'a bc' }
        @{ pattern = '\x41bc'; expected = 'bc' }
        @{ pattern = '\u0041bc'; expected = 'bc' }
        @{ pattern = '\012bc'; expected = 'bc' }
        @{ pattern = '\k<n>bc'; expected = 'bc' }
        @{ pattern = '\p{L}bc'; expected = 'bc' }
        @{ pattern = '[a-z-[aeiou]]bc'; expected = '' }
        @{ pattern = '[]a]bc'; expected = 'bc' }
        @{ pattern = '(a[)]b)cd'; expected = 'cd' }
        @{ pattern = '(a(b)c)de'; expected = 'de' }
        @{ pattern = '(ab'; expected = '' }
    ) {
        getRegexRequiredText $pattern | Should -Be $expected
    }

    It "長い式（(a+)+ を 1 万回つないだもの）が数秒以内に返る（式の長さに比例する。指数的に遅くならない）" {
        $long = "(a+)+" * 10000
        $result = $null
        $elapsed = (Measure-Command { $result = getRegexRequiredText ($long + "bc") }).TotalSeconds
        $result | Should -Be "bc"
        $elapsed | Should -BeLessThan 5
    }
}

Describe "getRegexRequiredText と実際の一致" -Tag Unit {
    It "取り出した文字は、正しい式のどの一致にも含まれる（記号多めの乱数の式）" {
        $random = New-Object System.Random 20261101
        $alphabet = [char[]]'ab{}|()[]?*+.^$\-,12:'
        $samples = @('ab', 'abc', 'a{b', 'b}a', '[a]', 'a|b', 'aab', 'abab', 'a1b2', '(a)', 'ba', 'a-b', 'a,b', 'a.b', 'a{1}', 'a{1,2}b', 'b{', '{a}', 'ab)', '[a', 'a]', 'a?b', '-', 'z', 'x]cd', 'a-', '[b', 'zcd', 'a^b', 'a|b]cd')
        $bad = New-Object System.Collections.Generic.List[string]
        for ($n = 0; $n -lt 3000; $n++) {
            $length = $random.Next(2, 13)
            $chars = for ($k = 0; $k -lt $length; $k++) { $alphabet[$random.Next($alphabet.Length)] }
            $pattern = -join $chars
            $regex = $null
            try { $regex = New-Object System.Text.RegularExpressions.Regex($pattern, [System.Text.RegularExpressions.RegexOptions]::CultureInvariant, [TimeSpan]::FromSeconds(1)) } catch { continue }
            $required = getRegexRequiredText $pattern
            if ($required -eq '') { continue }
            $parts = $required -split ' '
            foreach ($sample in $samples) {
                foreach ($m in $regex.Matches($sample)) {
                    foreach ($part in $parts) {
                        if (!$m.Value.Contains($part)) { $bad.Add("$pattern -> $required (一致 $($m.Value))") }
                    }
                }
            }
        }
        ($bad | Select-Object -First 5) -join "`n" | Should -BeNullOrEmpty
    }
}

Describe "getGramSearchText" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "文字どおりは語そのまま"; word = 'a.b'; simple = $true; expected = 'a.b' }
        @{ name = "正規表現は必ず含まれる文字"; word = 'a.b'; simple = $false; expected = 'a b' }
        @{ name = "不正な式（入れ子の量指定）は語そのまま"; word = 'a\.bc**'; simple = $false; expected = 'a\.bc**' }
        @{ name = "不正な式（範囲が逆）は語そのまま"; word = 'a\.b{2,1}'; simple = $false; expected = 'a\.b{2,1}' }
        @{ name = "不正な式（無い後方参照）は語そのまま"; word = '見積\.書\1'; simple = $false; expected = '見積\.書\1' }
        @{ name = "不正な式（閉じすぎ）は語そのまま"; word = 'a\.b)'; simple = $false; expected = 'a\.b)' }
    ) {
        getGramSearchText $word $simple | Should -Be $expected
    }
}

Describe "newSearchFilter（検索語から絞りの条件を作る）" -Tag Unit {
    BeforeAll {
        function formatFilterClauses($filter) {
            # 節を「組,組,…/必要な数」で並べる（組は 2 文字の文字列に戻す）。節が無ければ空
            return (@($filter.Clauses | ForEach-Object {
                $pairs = @($_.Grams | ForEach-Object { [string][char]([long]$_ -band 0xFFFF) + [string][char]([long]$_ -shr 16) }) -join ","
                "$pairs/$($_.Need)"
            }) -join " ; ")
        }
    }

    BeforeDiscovery {
        $cjk = -join (0..40 | ForEach-Object { [char](0x4E00 + $_) })
        $cjkThinned = (@(0..15 | ForEach-Object { [int][Math]::Round($_ * 39 / 15) } | ForEach-Object { $cjk.Substring($_, 2) }) -join ",") + "/16"
    }

    It "<name>" -TestCases @(
        @{ name = "0 件の語も、語の 2-gram を全部要る節 1 つ"; word = "該当無し"; simple = $true; expected = "該当,当無,無し/3" }
        @{ name = "まれな語"; word = "見積書"; simple = $true; expected = "見積,積書/2" }
        @{ name = "散らばる組の語"; word = "契約書"; simple = $true; expected = "契約,約書/2" }
        @{ name = "2 文字の語は 1 組"; word = "注文"; simple = $true; expected = "注文/1" }
        @{ name = "1 文字の語は節なし（絞れない）"; word = "ゑ"; simple = $true; expected = "" }
        @{ name = "空の語は節なし"; word = ""; simple = $true; expected = "" }
        @{ name = "数字"; word = "2024"; simple = $true; expected = "20,02,24/3" }
        @{ name = "英字の大小は小文字にそろえる"; word = "ABc"; simple = $true; expected = "ab,bc/2" }
        @{ name = "全角の英字は全角の小文字にし、全角と半角はそろえない"; word = "ＡＢｱア"; simple = $true; expected = "ａｂ,ｂｱ,ｱア/3" }
        @{ name = "空白で区切った部分の組を、1 つの節に全部入れる"; word = "契約書 東京"; simple = $true; expected = "契約,約書,東京/3" }
        @{ name = "文字どおりのときは記号も文字"; word = "見積.*書"; simple = $true; expected = "見積,積.,.*,*書/4" }
        @{ name = "取り出せる正規表現は、必ず含まれる文字から作る"; word = "見積.*書"; simple = $false; expected = "見積/1" }
        @{ name = "取り出せる正規表現（逃がした記号を含む）"; word = 'v1\.2'; simple = $false; expected = "v1,1.,.2/3" }
        @{ name = "取り出せない正規表現（文字が無い）は節なし"; word = '^\d{5}\t'; simple = $false; expected = "" }
        @{ name = "取り出せない正規表現（外側の または）は節なし"; word = "見積|請求"; simple = $false; expected = "" }
        @{ name = "不正な正規表現は、照合と同じく文字どおりに作る"; word = 'ab**'; simple = $false; expected = "ab,b*,**/3" }
        @{ name = "多い語は 16 個に間引き、必要な数も 16"; word = $cjk; simple = $true; expected = $cjkThinned }
    ) {
        $filter = newSearchFilter $word $simple
        $filter.Field | Should -BeExactly "content"
        $filter.Fold | Should -BeExactly "lower-invariant-v1"
        formatFilterClauses $filter | Should -BeExactly $expected
    }

    It "節の 2-gram は、今の絞り（getSearchGramValues と getGramSearchText）と同じ値・同じ順: <word>" -TestCases @(
        @{ word = "該当無し"; simple = $true }
        @{ word = "見積書"; simple = $true }
        @{ word = "の"; simple = $true }
        @{ word = '^\d{5}\t'; simple = $false }
        @{ word = "見積.*書"; simple = $false }
        @{ word = "契約書"; simple = $true }
        @{ word = "請求明細"; simple = $true }
        @{ word = "注文"; simple = $true }
        @{ word = "納品"; simple = $true }
        @{ word = "ゑ"; simple = $true }
        @{ word = "ゐ"; simple = $true }
    ) {
        $expected = [uint32[]](getSearchGramValues (getGramSearchText $word $simple))
        $grams = @($(newSearchFilter $word $simple).Clauses | ForEach-Object { $_.Grams })
        ($grams -join ",") | Should -BeExactly ($expected -join ",")
    }

    It "条件は広め: 照合が当たる本文は、すべての節を満たす（<name>）" -TestCases @(
        @{ name = "文字どおり"; text = "保守サービスの見積書"; word = "見積書"; simple = $true; caseSensitive = $false }
        @{ name = "英字の大小を区別しない"; text = "Hello World"; word = "LO WO"; simple = $true; caseSensitive = $false }
        @{ name = "英字の大小を区別する"; text = "ABC"; word = "ABC"; simple = $true; caseSensitive = $true }
        @{ name = "正規表現"; text = "見積の請求書"; word = "見積.*書"; simple = $false; caseSensitive = $false }
        @{ name = "正規表現（量指定）"; text = "abbbc"; word = "ab+c"; simple = $false; caseSensitive = $false }
        @{ name = "不正な正規表現（文字どおりに探す）"; text = "xab**y"; word = "ab**"; simple = $false; caseSensitive = $false }
        @{ name = "数字"; text = "令和 2024 年"; word = "2024"; simple = $true; caseSensitive = $false }
    ) {
        (newSearchRegex $word $simple $caseSensitive).TextRegex.IsMatch($text) | Should -BeTrue
        $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
        addTextGrams $set $text
        $filter = newSearchFilter $word $simple
        foreach ($clause in $filter.Clauses) {
            @($clause.Grams | Where-Object { $set.Contains($_) }).Count | Should -BeGreaterOrEqual $clause.Need
        }
    }
}

Describe "testGramFilterUsable" -Tag Unit {
    It "検索語から作った条件: <name>" -TestCases @(
        @{ name = "2-gram があれば使える"; word = "ab"; simple = $true; expected = $true }
        @{ name = "2-gram が作れない語は使えない"; word = "a"; simple = $true; expected = $false }
        @{ name = "正規表現から取り出した文字に 2-gram があれば使える"; word = "見積.*書"; simple = $false; expected = $true }
        @{ name = "取り出せない正規表現は使えない"; word = '^\d{5}\t'; simple = $false; expected = $false }
    ) {
        testGramFilterUsable (newSearchFilter $word $simple) | Should -Be $expected
    }

    It "今の索引で引けない条件は使えない: <name>" -TestCases @(
        @{ name = "条件が無い"; change = "null" }
        @{ name = "欄がファイル名"; change = "field" }
        @{ name = "文字のそろえ方の名前が違う"; change = "fold" }
        @{ name = "そろえ方の名前の大小が違う"; change = "foldCase" }
        @{ name = "いくつ以上を数える節（必要な数が集まりより少ない）"; change = "need" }
        @{ name = "2-gram の無い節"; change = "empty" }
        @{ name = "節の並びが空"; change = "noClause" }
    ) {
        $filter = newSearchFilter "見積書" $true
        switch ($change) {
            "null" { $filter = $null }
            "field" { $filter.Field = "name" }
            "fold" { $filter.Fold = "lower-invariant-v2" }
            "foldCase" { $filter.Fold = "Lower-Invariant-V1" }
            "need" { $filter.Clauses[0].Need = 1 }
            "empty" { $filter.Clauses = @(@{ Grams = [uint32[]]@(); Need = 0 }) }
            "noClause" { $filter.Clauses = @() }
        }
        testGramFilterUsable $filter | Should -BeFalse
    }

    It "節が 2 つでも、どれも全部を含む節なら使える" {
        $filter = newSearchFilter "見積書" $true
        $filter.Clauses = @($filter.Clauses[0], (newSearchFilter "東京" $true).Clauses[0])
        testGramFilterUsable $filter | Should -BeTrue
    }
}

Describe "文字のそろえ方（lower-invariant-v1。docs/design/index-data/gram-index.md）" -Tag Unit {
    # 表の行は、設計書の決まり（N1〜N7）を 1 つずつ確かめる。組は「2 文字の文字列」で書き、値（先 + 65536 × 後）に直して比べる
    BeforeAll {
        function convertToGramValue([string]$pair) {
            return [uint32]([long][int]$pair[0] + 65536L * [long][int]$pair[1])
        }

        function formatGramValues($values) {
            # 失敗したときに読めるよう、組を「先の単位+後の単位」の 16 進で並べる
            if ($null -eq $values) { return "" }
            return (@($values | ForEach-Object { '{0:X4}+{1:X4}' -f ([long]$_ -band 0xFFFF), ([long]$_ -shr 16) }) -join ',')
        }

        function getIndexGramValues([string]$text) {
            # 書く側（getFileGramValues と同じ。メタ情報の行を除き、2-gram を数えて昇順に並べる）
            $set = New-Object 'System.Collections.Generic.HashSet[uint32]'
            addTextGrams $set (getContentIndexBodyText $text)
            $values = New-Object 'uint32[]' $set.Count
            $set.CopyTo($values)
            [System.Array]::Sort($values)
            return , $values
        }

        function getExpectedIndexValues([string[]]$pairs) {
            $values = @(@($pairs) | Where-Object { $_ } | ForEach-Object { convertToGramValue $_ } | Sort-Object -Unique)
            return , [uint32[]]$values
        }
    }

    BeforeDiscovery {
        $rs = [string][char]0x1E
        $surrogate = [char]::ConvertFromUtf32(0x20BB7)            # 𠮷（D842 DFB7）
        $high = [string]$surrogate[0]
        $low = [string]$surrogate[1]
        $deseretUpper = [char]::ConvertFromUtf32(0x10400)         # 𐐀（D801 DC00）
        $deseretLower = [char]::ConvertFromUtf32(0x10428)         # 𐐨（D801 DC28）
        $kana = [string][char]0x304B                              # か
        $voiced = [string][char]0x3099                            # 結合用の濁点
        # 間引き: 18 文字（重なりなしの 17 組）から 16 個を取ると、round(k × 16 / 15) で 9 番目（位置 8）だけが落ちる
        $cjk = -join (0..17 | ForEach-Object { [char](0x4E00 + $_) })
        $thinned = @(0..16 | Where-Object { $_ -ne 8 } | ForEach-Object { $cjk.Substring($_, 2) })
    }

    It "書く側 <rule>" -TestCases @(
        @{ rule = "N2 ASCII の英字は小文字"; text = "aB"; pairs = @("ab") }
        @{ rule = "N2 全角の英字は全角の小文字"; text = "ＡＢ"; pairs = @("ａｂ") }
        @{ rule = "N2 Σ は σ、語末の ς はそのまま"; text = "ΣΑς"; pairs = @("σα", "ας") }
        @{ rule = "N2 サロゲートペアの大文字は文字として小文字"; text = $deseretUpper; pairs = @($deseretLower) }
        @{ rule = "N3 全角と半角はそろえない"; text = "ｱア"; pairs = @("ｱア") }
        @{ rule = "N3 ひらがなとカタカナはそろえない"; text = "あア"; pairs = @("あア") }
        @{ rule = "N3 結合文字は合成しない"; text = $kana + $voiced; pairs = @($kana + $voiced) }
        @{ rule = "N4 サロゲートペアは単位で切る"; text = "a" + $surrogate + "野"; pairs = @(("a" + $high), $surrogate, ($low + "野")) }
        @{ rule = "N4 1 文字は組なし"; text = "a"; pairs = @() }
        @{ rule = "N4 空は組なし"; text = ""; pairs = @() }
        @{ rule = "N5 空白をまたぐ組も入る"; text = "a b"; pairs = @("a ", " b") }
        @{ rule = "N5 タブ（セルの境目）をまたぐ組も入る"; text = "a`tb"; pairs = @("a`t", "`tb") }
        @{ rule = "N5 改行（行の境目）をまたぐ組も入る"; text = "a`nb`n"; pairs = @("a`n", "`nb", "b`n") }
        @{ rule = "N5 U+2028 をまたぐ組も入る"; text = "a$([char]0x2028)b"; pairs = @("a$([char]0x2028)", "$([char]0x2028)b") }
        @{ rule = "N1 メタ情報の行は除き、前後の行をまたぐ組は入る"; text = "ab`n$rs ファイル名=x`ncd`n"; pairs = @("ab", "b`n", "`nc", "cd", "d`n") }
        @{ rule = "N1 先頭のメタ情報の行も除く"; text = "$rs 場所=Sheet1`nab`n"; pairs = @("ab", "b`n") }
        @{ rule = "N1 行頭でない RS は除かない"; text = "a$($rs)b"; pairs = @("a$rs", "$($rs)b") }
        @{ rule = "N6 重なりは 1 つ"; text = "abab"; pairs = @("ab", "ba") }
    ) {
        formatGramValues (getIndexGramValues $text) | Should -BeExactly (formatGramValues (getExpectedIndexValues $pairs))
    }

    It "読む側 <rule>" -TestCases @(
        @{ rule = "N2 ASCII の英字は小文字"; word = "AB"; pairs = @("ab") }
        @{ rule = "N2 全角の英字は全角の小文字"; word = "ＡＢ"; pairs = @("ａｂ") }
        @{ rule = "N2 Σ は σ、語末の ς はそのまま"; word = "ΣΑς"; pairs = @("σα", "ας") }
        @{ rule = "N2 サロゲートペアの大文字は文字として小文字"; word = $deseretUpper; pairs = @($deseretLower) }
        @{ rule = "N3 全角と半角はそろえない"; word = "ｱア"; pairs = @("ｱア") }
        @{ rule = "N3 結合文字は合成しない"; word = $kana + $voiced; pairs = @($kana + $voiced) }
        @{ rule = "N4 サロゲートペアは単位で切る"; word = "a" + $surrogate + "野"; pairs = @(("a" + $high), $surrogate, ($low + "野")) }
        @{ rule = "N5 空白で区切る"; word = "ab cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 タブで区切る"; word = "ab`tcd"; pairs = @("ab", "cd") }
        @{ rule = "N5 改行で区切る"; word = "ab`r`ncd"; pairs = @("ab", "cd") }
        @{ rule = "N5 U+2028 で区切る"; word = "ab$([char]0x2028)cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 U+2029 で区切る"; word = "ab$([char]0x2029)cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 全角の空白 U+3000 で区切る"; word = "ab$([char]0x3000)cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 U+00A0 で区切る"; word = "ab$([char]0xA0)cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 U+0085 で区切る"; word = "ab$([char]0x85)cd"; pairs = @("ab", "cd") }
        @{ rule = "N5 U+200B では区切らない"; word = "a$([char]0x200B)b"; pairs = @("a$([char]0x200B)", "$([char]0x200B)b") }
        @{ rule = "N5 前後の空白・続く空白は組を作らない"; word = " ab  `t c "; pairs = @("ab") }
        @{ rule = "N5 区切った 1 文字は組なし"; word = "a b"; pairs = @() }
        @{ rule = "N6 重なりを除き、初めて出た順"; word = "cdab cd"; pairs = @("cd", "da", "ab") }
        @{ rule = "N6 小文字にしてから重なりを除く"; word = "AbaB"; pairs = @("ab", "ba") }
        @{ rule = "N7 16 個を超えたら round(k × (n − 1) / 15) 番目を取る"; word = $cjk; pairs = $thinned }
        @{ rule = "N7 重なりを除いた後の数で間引く（16 個なら間引かない）"; word = $cjk.Substring(0, 17) + " " + $cjk.Substring(0, 17); pairs = @(0..15 | ForEach-Object { $cjk.Substring($_, 2) }) }
    ) {
        $expected = @(@($pairs) | Where-Object { $_ } | ForEach-Object { convertToGramValue $_ })
        formatGramValues (getSearchGramValues $word) | Should -BeExactly (formatGramValues $expected)
    }

    It "N2 の細かい所（.NET Framework 4.x の表）: <rule>" -Skip:($PSVersionTable.PSEdition -eq 'Core') -TestCases @(
        @{ rule = "I は i、İ（U+0130）・ı（U+0131）はそのまま"; text = "İIı"; pairs = @("İi", "iı") }
        @{ rule = "ß・ẞ（U+1E9E）はそのまま"; text = "ßẞ"; pairs = @("ßẞ") }
        @{ rule = "ケルビンの記号（U+212A）・オームの記号（U+2126）はそのまま"; text = "$([char]0x212A)$([char]0x2126)"; pairs = @("$([char]0x212A)$([char]0x2126)") }
    ) {
        $expected = @(@($pairs) | Where-Object { $_ } | ForEach-Object { convertToGramValue $_ })
        formatGramValues (getIndexGramValues $text) | Should -BeExactly (formatGramValues (getExpectedIndexValues $pairs))
        formatGramValues (getSearchGramValues $text) | Should -BeExactly (formatGramValues $expected)
    }

    It "照合が一致する所があれば、語の組は全部索引に入っている: <name>" -TestCases @(
        @{ name = "英字の大小"; text = "Hello World"; word = "LO WO"; caseSensitive = $false }
        @{ name = "全角の英字の大小"; text = "ＴＥＳＴ用"; word = "ｔｅｓｔ用"; caseSensitive = $false }
        @{ name = "ギリシャ文字の大小"; text = "ΑΒΓ"; word = "αβγ"; caseSensitive = $false }
        @{ name = "大文字と小文字を区別するとき"; text = "ABC"; word = "ABC"; caseSensitive = $true }
        @{ name = "サロゲートペア"; text = "x" + $surrogate + "野家"; word = $surrogate + "野"; caseSensitive = $false }
        @{ name = "結合文字"; text = "で" + $kana + $voiced + "く"; word = $kana + $voiced + "く"; caseSensitive = $false }
        @{ name = "空白をはさむ語（区切った部分の組だけを使う）"; text = "保守 サービス`t見積"; word = "保守 サービス"; caseSensitive = $false }
        @{ name = "メタ情報の行の後ろの行"; text = "$rs ファイル名=見積.xlsx`n見積書`n"; word = "見積書"; caseSensitive = $false }
    ) {
        $regex = (newSearchRegex $word $true $caseSensitive).TextRegex
        $body = getContentIndexBodyText $text
        $regex.IsMatch($body) | Should -BeTrue
        $index = getIndexGramValues $text
        (getSearchGramValues $word).Count | Should -BeGreaterThan 0
        foreach ($gram in (getSearchGramValues $word)) {
            $index -contains $gram | Should -BeTrue
        }
    }

    It "照合（IgnoreCase・CultureInvariant）が同じと見なす 2 文字は、ToLowerInvariant で同じ（大文字・小文字を持つ BMP の文字の全部）" -Skip:($PSVersionTable.PSEdition -eq 'Core') {
        $cased = New-Object 'System.Collections.Generic.HashSet[int]'
        for ($code = 0; $code -lt 0x10000; $code++) {
            if ($code -ge 0xD800 -and $code -le 0xDFFF) { continue }
            $c = [char]$code
            foreach ($other in @([char]::ToLowerInvariant($c), [char]::ToUpperInvariant($c))) {
                if ([int]$other -ne $code) {
                    [void]$cased.Add($code)
                    [void]$cased.Add([int]$other)
                }
            }
        }
        $all = -join @($cased | ForEach-Object { [char]$_ })
        $options = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase -bor [System.Text.RegularExpressions.RegexOptions]::CultureInvariant
        $bad = New-Object System.Collections.Generic.List[string]
        foreach ($code in $cased) {
            $c = [string][char]$code
            $lower = $c.ToLowerInvariant()
            foreach ($m in [regex]::Matches($all, [regex]::Escape($c), $options)) {
                if ($m.Value.ToLowerInvariant() -cne $lower) { $bad.Add(('U+{0:X4} ~ U+{1:X4}' -f $code, [int]$m.Value[0])) }
            }
        }
        $cased.Count | Should -BeGreaterThan 1000
        ($bad | Select-Object -First 5) -join ", " | Should -BeNullOrEmpty
    }

    It "乱数の本文と語で、照合が一致するなら語の組は全部索引に入っている" {
        # 大文字と小文字・全角と半角・かな・結合文字・サロゲートペア・区切りの文字を混ぜた本文から語を切り出し、大小を変えて探す
        $random = New-Object System.Random 20261201
        $kana = [string][char]0x304B
        $voiced = [string][char]0x3099
        $surrogate = [char]::ConvertFromUtf32(0x20BB7)
        $deseretUpper = [char]::ConvertFromUtf32(0x10400)
        $deseretLower = [char]::ConvertFromUtf32(0x10428)
        $pool = @("A", "a", "I", "i", [string][char]0x130, [string][char]0x131, "ß", [string][char]0x1E9E, [string][char]0x212A, "k", "K",
            "Σ", "σ", "ς", "Ａ", "ａ", "ア", "あ", "ｱ", $kana, $voiced, " ", "`t", "`n", [string][char]0x2028, [string][char]0x3000,
            $surrogate, $deseretUpper, $deseretLower, "見", "積")
        $bad = New-Object System.Collections.Generic.List[string]
        $hits = 0
        for ($n = 0; $n -lt 400; $n++) {
            $count = $random.Next(2, 20)
            $units = @(for ($k = 0; $k -lt $count; $k++) { $pool[$random.Next($pool.Count)] })
            $text = -join $units
            $start = $random.Next($units.Count - 1)
            $length = $random.Next(2, $units.Count - $start + 1)
            $word = -join @($units[$start..($start + $length - 1)] | ForEach-Object {
                    $unit = [string]$_
                    switch ($random.Next(3)) { 0 { $unit.ToUpperInvariant() } 1 { $unit.ToLowerInvariant() } default { $unit } }
                })
            $caseSensitive = $random.Next(2) -eq 0
            if (!(newSearchRegex $word $true $caseSensitive).TextRegex.IsMatch((getContentIndexBodyText $text))) { continue }
            $hits++
            $index = getIndexGramValues $text
            foreach ($gram in (getSearchGramValues $word)) {
                if ($index -notcontains $gram) { $bad.Add("本文 [$text] 語 [$word]") }
            }
        }
        $hits | Should -BeGreaterThan 100
        ($bad | Select-Object -First 5) -join "`n" | Should -BeNullOrEmpty
    }
}
