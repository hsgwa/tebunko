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

Describe "getGramPositionClasses" -Tag Unit {
    BeforeAll {
        function script:gramOf {
            param ([string]$pair)
            return [uint32]([int][char]$pair[0] + 65536 * [int][char]$pair[1])
        }
    }

    It "3 文字以上の部分が無ければ `$null（2 文字・空・空白で区切って全部 2 文字以下）" -TestCases @(
        @{ Word = "" }
        @{ Word = "ab" }
        @{ Word = "ab cd" }
        @{ Word = "a b c" }
    ) {
        param ($Word)
        getGramPositionClasses $Word | Should -BeNullOrEmpty
    }

    It "3 文字は、偶数と奇数に 1 組ずつ" {
        $result = getGramPositionClasses "abc"
        $result.Part | Should -Be "abc"
        $result.Classes.Count | Should -Be 2
        $result.Classes[0].Parity | Should -Be 0
        $result.Classes[0].Pairs.Count | Should -Be 1
        $result.Classes[0].Pairs[0].K | Should -Be 0
        $result.Classes[0].Pairs[0].Gram | Should -Be (gramOf "ab")
        $result.Classes[1].Parity | Should -Be 1
        $result.Classes[1].Pairs.Count | Should -Be 1
        $result.Classes[1].Pairs[0].K | Should -Be 1
        $result.Classes[1].Pairs[0].Gram | Should -Be (gramOf "bc")
    }

    It "4 文字は、K の偶奇で分ける（偶数 = K 0・2、奇数 = K 1）" {
        $result = getGramPositionClasses "abcd"
        @($result.Classes[0].Pairs | ForEach-Object { $_.K }) -join "," | Should -Be "0,2"
        @($result.Classes[0].Pairs | ForEach-Object { $_.Gram }) -join "," | Should -Be ((gramOf "ab"), (gramOf "cd") -join ",")
        @($result.Classes[1].Pairs | ForEach-Object { $_.K }) -join "," | Should -Be "1"
        $result.Classes[1].Pairs[0].Gram | Should -Be (gramOf "bc")
    }

    It "空白を含む語は、3 文字以上で最長（同じなら最初）の部分だけを使い、K はその部分の中の位置" {
        $result = getGramPositionClasses "ab cdef gh"
        $result.Part | Should -Be "cdef"
        @($result.Classes[0].Pairs | ForEach-Object { $_.K }) -join "," | Should -Be "0,2"
        $result.Classes[0].Pairs[1].Gram | Should -Be (gramOf "ef")
        $result.Classes[1].Pairs[0].Gram | Should -Be (gramOf "de")
        (getGramPositionClasses "abc def").Part | Should -Be "abc"
        (getGramPositionClasses ("ab" + [string][char]0x2028 + "cde")).Part | Should -Be "cde"
    }

    It "値は小文字の 2 文字（検索語の大小を区別しない）" {
        $result = getGramPositionClasses "ABC"
        $result.Classes[0].Pairs[0].Gram | Should -Be (gramOf "ab")
    }

    It "1 つの偶奇が上限を超えるときは、先頭と末尾を含めて均等に間引く" {
        $word = -join (1..40 | ForEach-Object { [char](0x4E00 + $_) })
        $result = getGramPositionClasses $word
        $even = $result.Classes[0].Pairs
        $even.Count | Should -Be ${searchGramMax}
        $even[0].K | Should -Be 0
        $even[$even.Count - 1].K | Should -Be 38
        $odd = $result.Classes[1].Pairs
        $odd.Count | Should -Be ${searchGramMax}
        $odd[0].K | Should -Be 1
        $odd[$odd.Count - 1].K | Should -Be 37
        foreach ($pair in $even) { ($pair.K % 2) | Should -Be 0 }
        @($even | ForEach-Object { $_.K } | Select-Object -Unique).Count | Should -Be ${searchGramMax}
    }

    It "上限ちょうどなら間引かない" {
        $word = -join (1..33 | ForEach-Object { [char](0x4E00 + $_) })
        $result = getGramPositionClasses $word
        $result.Classes[0].Pairs.Count | Should -Be 16
        $result.Classes[1].Pairs.Count | Should -Be 16
    }
}

Describe "selectGramAxes" -Tag Unit {
    BeforeAll {
        function script:gramOf {
            param ([string]$pair)
            return [uint32]([int][char]$pair[0] + 65536 * [int][char]$pair[1])
        }
        function script:pairOf {
            param ([int]$k, [uint32]$gram)
            return @{ K = $k; Gram = $gram }
        }
        function script:entriesOf {
            # 2-gram の値 → @{ Count; HasPos } の表。items は @(@(値, 出現数, 位置を持つか)...)
            param ([object[]]$items)
            $table = @{}
            foreach ($item in $items) {
                $table[[uint32]$item[0]] = @{ Count = [int]$item[1]; HasPos = [bool]$item[2] }
            }
            return $table
        }
        function script:classesOf {
            # 偶奇ごとの組 @(@(K, 値)...) の 2 つから、getGramPositionClasses の Classes と同じ形を作る
            param ([object[]]$even, [object[]]$odd)
            return @(
                @{ Parity = 0; Pairs = @($even | ForEach-Object { pairOf $_[0] ([uint32]$_[1]) }) },
                @{ Parity = 1; Pairs = @($odd | ForEach-Object { pairOf $_[0] ([uint32]$_[1]) }) }
            )
        }
    }

    It "偶奇ごとに、位置を持つ組のうち出現数が最小のものを軸にし、軸の出現数を足し合わせる" {
        $classes = classesOf @(@(0, 10), @(2, 11)) @(, @(1, 12))
        $entries = entriesOf @(@(10, 50, $true), @(11, 20, $true), @(12, 70, $true))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be "Position"
        $result.AxisTotal | Should -Be 90
        $result.Classes.Count | Should -Be 2
        $result.Classes[0].Parity | Should -Be 0
        $result.Classes[0].Axis.K | Should -Be 2
        $result.Classes[0].Axis.Gram | Should -Be 11
        $result.Classes[0].Axis.Count | Should -Be 20
        @($result.Classes[0].Others).Count | Should -Be 1
        $result.Classes[0].Others[0].K | Should -Be 0
        $result.Classes[0].Others[0].Gram | Should -Be 10
        $result.Classes[1].Axis.K | Should -Be 1
        @($result.Classes[1].Others).Count | Should -Be 0
    }

    It "Others は軸以外で出現数の小さい順に最大 gramPositionMaxOthers 個" {
        $even = @(@(0, 10), @(2, 11), @(4, 12), @(6, 13), @(8, 14), @(10, 15))
        $classes = classesOf $even @(, @(1, 20))
        $entries = entriesOf @(@(10, 60, $true), @(11, 10, $true), @(12, 50, $true), @(13, 20, $true), @(14, 40, $true), @(15, 30, $true), @(20, 5, $true))
        $result = selectGramAxes $classes $entries
        $result.Classes[0].Axis.Gram | Should -Be 11
        @($result.Classes[0].Others | ForEach-Object { $_.Gram }) -join "," | Should -Be "13,15,14,12"
        @($result.Classes[0].Others).Count | Should -Be ${gramPositionMaxOthers}
        $result.AxisTotal | Should -Be 15
    }

    It "頻出の組（HasPos が偽）は軸にも Others にもならない" {
        $classes = classesOf @(@(0, 10), @(2, 11), @(4, 12)) @(, @(1, 20))
        $entries = entriesOf @(@(10, 9000, $false), @(11, 40, $true), @(12, 30, $true), @(20, 5, $true))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be "Position"
        $result.Classes[0].Axis.Gram | Should -Be 12
        @($result.Classes[0].Others | ForEach-Object { $_.Gram }) -join "," | Should -Be "11"
    }

    It "組が 1 つでも entries に無い偶奇は、語が入りえないので Classes に入れない（AxisTotal にも足さない）" {
        $classes = classesOf @(@(0, 10), @(2, 11)) @(, @(1, 12))
        $entries = entriesOf @(@(10, 50, $true), @(12, 70, $true))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be "Position"
        $result.Classes.Count | Should -Be 1
        $result.Classes[0].Parity | Should -Be 1
        $result.AxisTotal | Should -Be 70
    }

    It "両方の偶奇が入らなければ、Mode は Position で Classes は空（候補が無い）" {
        $classes = classesOf @(, @(0, 10)) @(, @(1, 12))
        $result = selectGramAxes $classes @{}
        $result.Mode | Should -Be "Position"
        @($result.Classes).Count | Should -Be 0
        $result.AxisTotal | Should -Be 0
    }

    It "片方の偶奇の組が全部頻出なら、Mode は Full（位置では絞れない）" {
        $classes = classesOf @(@(0, 10), @(2, 11)) @(, @(1, 12))
        $entries = entriesOf @(@(10, 9000, $false), @(11, 8000, $false), @(12, 70, $true))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be "Full"
    }

    It "片方が頻出だけなら、もう一方が entries に無くて入らなくても Full（Classes は空）" {
        $classes = classesOf @(, @(0, 10)) @(, @(1, 12))
        $entries = entriesOf @(, @(10, 9000, $false))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be "Full"
        @($result.Classes).Count | Should -Be 0
    }

    It "軸の出現数の合計が gramPositionAxisLimit を超えたら Full、ちょうどなら Position" -TestCases @(
        @{ Even = 250000; Odd = 250000; Mode = "Position" }
        @{ Even = 250000; Odd = 250001; Mode = "Full" }
        @{ Even = 500001; Odd = 1; Mode = "Full" }
    ) {
        param ($Even, $Odd, $Mode)
        $classes = classesOf @(, @(0, 10)) @(, @(1, 12))
        $entries = entriesOf @(@(10, $Even, $true), @(12, $Odd, $true))
        $result = selectGramAxes $classes $entries
        $result.Mode | Should -Be $Mode
        $result.AxisTotal | Should -Be ($Even + $Odd)
    }

    It "getGramPositionClasses の結果をそのまま渡せる" {
        $word = getGramPositionClasses "abcd"
        $entries = entriesOf @(@((gramOf "ab"), 3, $true), @((gramOf "cd"), 4, $true), @((gramOf "bc"), 5, $true))
        $result = selectGramAxes $word.Classes $entries
        $result.Mode | Should -Be "Position"
        $result.AxisTotal | Should -Be 8
    }
}
