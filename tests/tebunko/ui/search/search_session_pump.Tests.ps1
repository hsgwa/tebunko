# 検索の結果の取り込み（tebunko\ui\search\search_session.ps1 の pumpSearch）のテスト。
# 関数だけをファイルから取り出し、表への反映・進み具合の表示は何もしない偽物にする（ファイルは画面を作る処理を含むため、そのままは読み込まない）。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_session.ps1", [ref]$tokens, [ref]$errors)
    foreach ($name in @("pumpSearch", "afterPumpSearch", "addFileNameRun")) {
        $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }.GetNewClosure(), $true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }

    function flushResults {}
    function showSearchProgress { param ($s) }
    function finishSearch {}
    function markTrace { param ($a, $b) }
    function getFlushTraceCounts { return "" }
    function addFileGroupLocation { param ($group, $book, $location) }
    function newFileGroup {
        # 元のファイルの見出しの偽物（pumpSearch が使う項目だけ）を作って覚える
        param ([string]$key, [string]$relDir, [string]$book)
        $group = [pscustomobject]@{
            Key = $key; Book = $book; HitCount = 0; IngestFailed = $false
            Runs = New-Object 'System.Collections.Generic.List[object]'
            RunStarts = New-Object 'System.Collections.Generic.List[int]'
        }
        $group | Add-Member -MemberType ScriptMethod -Name AddLocation -Value { param ($location) return $true }
        $script:fileGroups[$key] = $group
        return $group
    }

    function newTestHit {
        param ([string]$book, [string]$location, [int]$lineNumber)
        return [pscustomobject]@{
            Root = "C:\索引"; RelDir = "営業"; RelPath = "営業\content_index.xlsx.001.tsv"; FileName = $book
            Book = $book; Location = $location; LineNumber = $lineNumber; Line = "$book $location $lineNumber"
        }
    }
}

Describe "pumpSearch" -Tag Unit {
    BeforeEach {
        $script:searchPumpMilliseconds = 60000
        $script:fileGroups = New-Object 'System.Collections.Generic.Dictionary[string,object]' ([System.StringComparer]::OrdinalIgnoreCase)
        $script:dirtyGroups = New-Object 'System.Collections.Generic.HashSet[object]'
        $script:hitCount = 0
        $script:fileNameHitCount = 0
        $queue = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
        $script:search = @{ Shared = @{ Queue = $queue; Finished = $true; Total = 0 }; TraceFirstRow = $true }
    }

    It "名前がソフトハイフンだけ違う元のファイル・場所のヒットは、直前のまとまりに足さず、それぞれの見出しに入れる" {
        $soft = [string][char]0xAD
        foreach ($hit in @(
                (newTestHit "ab.xlsx" "S" 1),
                (newTestHit "ab.xlsx" "S" 2),
                (newTestHit "a${soft}b.xlsx" "S" 1),
                (newTestHit "a${soft}b.xlsx" "S${soft}" 3))) {
            $script:search.Shared.Queue.Enqueue($hit)
        }

        pumpSearch

        $script:hitCount | Should -Be 4
        $script:fileGroups.Count | Should -Be 2
        $plain = $script:fileGroups["C:\索引\営業\ab.xlsx"]
        $plain.HitCount | Should -Be 2
        $plain.Runs.Count | Should -Be 1
        $plain.Runs[0].LineNumbers.ToArray() | Should -Be @(1, 2)
        $other = $script:fileGroups["C:\索引\営業\a${soft}b.xlsx"]
        $other.HitCount | Should -Be 2
        $other.Runs.Count | Should -Be 2
        # -BeExactly はカルチャの比べなので、文字コードの並びで比べる
        convertToCharCodes @($other.Runs[0].Location, $other.Runs[1].Location) | Should -Be (convertToCharCodes @("S", "S${soft}"))
    }

    It "ファイル名検索のヒットは、同じファイルの本文のヒットと同じ見出しに入れ、見出しの場所の要約には数えない" {
        Mock addFileGroupLocation { }
        $name = newTestHit "見積.xlsx" "" 0
        $name.RelPath = ""
        $script:search.Shared.Queue.Enqueue($name)
        $script:search.Shared.Queue.Enqueue((newTestHit "見積.xlsx" "S" 3))

        pumpSearch

        $script:fileGroups.Count | Should -Be 1
        $group = $script:fileGroups["C:\索引\営業\見積.xlsx"]
        $group.HitCount | Should -Be 2
        $group.Runs.Count | Should -Be 2
        $group.Runs[0].LineNumbers.ToArray() | Should -Be @(0)
        Should -Invoke addFileGroupLocation -Times 1 -Exactly -Scope It -ParameterFilter { $location -eq "S" }
        $script:fileNameHitCount | Should -Be 1
        $group.IngestFailed | Should -Be $false
    }

    It "ファイル名検索のヒットの、フォルダ名だけに一致したか・取り込みの失敗をまとまりと見出しに渡す" {
        $name = newTestHit "パスワード付き.xlsx" "" 0
        $name.RelPath = ""
        $name | Add-Member FolderMatch $true
        $name | Add-Member IngestFailed $true
        $name | Add-Member IngestError "開けません"
        $script:search.Shared.Queue.Enqueue($name)

        pumpSearch

        $group = $script:fileGroups["C:\索引\営業\パスワード付き.xlsx"]
        $group.IngestFailed | Should -Be $true
        $group.Runs[0].FolderMatch | Should -Be $true
        $group.Runs[0].IngestError | Should -Be "開けません"
        $script:fileNameHitCount | Should -Be 1
    }
}