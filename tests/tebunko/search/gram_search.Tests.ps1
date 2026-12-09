# gram 索引で絞った、照合する本文インデックスのファイルの集め方（tebunko\search\gram_search.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "getGramContentIndexFiles" -Tag Io {
    It "gram 索引の置き場が無いときは絞らず、null を返す（呼び出し側が全部を集める）" {
        $root = Join-Path $TestDrive "gram_none_idx"
        [void][System.IO.Directory]::CreateDirectory($root)
        getGramContentIndexFiles "見積書" $true @($root) -indexRoot $root -gramRoot (Join-Path $TestDrive "gram_none_gram") | Should -BeNullOrEmpty
    }
}

Describe "dropGramIndexFiles（候補の行の道しるべ）" -Tag Unit {
    BeforeAll {
        function newRanges([string]$value) {
            # 区画の Ranges（文書の番号 → 道しるべ）。$null は道しるべを持たない区画
            if ($null -eq $value -or $value -eq "") { return $null }
            $map = New-Object 'System.Collections.Generic.Dictionary[int,object]'
            $map[0] = $value
            return , $map
        }
    }

    It "<name>" -TestCases @(
        @{ Name = "どの区画も道しるべを持たなければ、ranges は空のまま"; Ranges = @("", ""); Expected = "" }
        @{ Name = "一部の区画だけが持つときも、その区画で決まったファイルには道しるべを足す"; Ranges = @("R0", ""); Expected = "a.tsv=R0" }
        @{ Name = "全部の区画が持てば、どのファイルにも足す"; Ranges = @("R0", "R1"); Expected = "a.tsv=R0,b.tsv=R1" }
    ) {
        param ($Ranges, $Expected)
        # 区画 0 で a.tsv、区画 1 で b.tsv を候補に決め、c.tsv は外す（区画を開く・候補を引く・選ぶ所は差し替える）
        $script:testSegments = @(@{ Ranges = (newRanges $Ranges[0]) }, @{ Ranges = (newRanges $Ranges[1]) })
        Mock openGramIndexSegments { param ($dir, $segments) foreach ($s in $script:testSegments) { $segments.Add($s) }; return $true }
        Mock getGramQueryCandidates { return $null }
        Mock selectGramFiles { return @{ Files = @(@{ Path = "a.tsv" }, @{ Path = "b.tsv" }); Segments = @(0, 1); Positions = @(0, 0) } }
        $items = New-Object System.Collections.Generic.List[object]
        foreach ($path in "a.tsv", "b.tsv", "c.tsv") { $items.Add(@{ Path = $path }) }
        $dropped = New-Object 'System.Collections.Generic.HashSet[string]'
        $ranges = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        [void](dropGramIndexFiles "gram" $items $null $null $null $dropped $ranges)
        (@($ranges.Keys | Sort-Object | ForEach-Object { "$_=$($ranges[$_])" }) -join ",") | Should -Be $Expected
        @($dropped) | Should -Be @("c.tsv")
    }
}
