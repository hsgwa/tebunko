# PR のタイトルの型からラベルを決める判定（tools\commit_message_rules.ps1 の getTitleLabels・getLabelChanges）と、
# 付け外しを出すスクリプト（tools\apply_pr_labels.ps1）のテスト。gh は呼ばない（-Number を渡さない）
BeforeAll {
    . "$PSScriptRoot\..\..\tools\commit_message_rules.ps1"
    $apply = "$PSScriptRoot\..\..\tools\apply_pr_labels.ps1"

    # 足す・外すラベルを、名前の順に並べた 1 つの文字列にする（比べやすくするため）
    function formatChanges($changes) {
        return "add=" + ((@($changes.Add) | Sort-Object) -join ",") + " remove=" + ((@($changes.Remove) | Sort-Object) -join ",")
    }
}

Describe "型とラベルの対応" -Tag Unit {
    It "型 <type> のラベルは <label>" -TestCases @(
        @{ type = "feat"; label = "enhancement" }
        @{ type = "fix"; label = "bug" }
        @{ type = "docs"; label = "documentation" }
        @{ type = "refactor"; label = "internal" }
        @{ type = "perf"; label = "enhancement" }
        @{ type = "test"; label = "internal" }
        @{ type = "style"; label = "internal" }
        @{ type = "build"; label = "internal" }
        @{ type = "ci"; label = "internal" }
        @{ type = "chore"; label = "internal" }
        @{ type = "revert"; label = $null }
    ) {
        param($type, $label)
        (getTitleLabels "${type}: 説明").Type | Should -Be $label
    }

    It "表にある型は、使える型と同じ" {
        @($types.Keys) -join "," | Should -Be (@($typeRules.Keys) -join ",")
    }

    It "自動で付け外しするラベルは、リリースノートの分類のうち dependencies を除いたもの" {
        (@($managedLabels) | Sort-Object) -join "," | Should -Be "breaking,bug,documentation,enhancement,internal"
        $release = [System.IO.File]::ReadAllText("$PSScriptRoot\..\..\.github\release.yml")
        foreach ($label in $managedLabels) {
            $release | Should -Match "labels: \[$label\]"
        }
    }

    It "型の説明に、その型のラベルが出る" {
        $types["feat"] | Should -Match "ラベル enhancement"
        $types["revert"] | Should -Not -Match "ラベル "
    }
}

Describe "getTitleLabels" -Tag Unit {
    It "<title> → 型のラベル <type>・breaking <breaking>" -TestCases @(
        @{ title = "feat: 足す"; type = "enhancement"; breaking = $false }
        @{ title = "feat!: 形式を変える"; type = "enhancement"; breaking = $true }
        @{ title = "fix(gui)!: 直す"; type = "bug"; breaking = $true }
        @{ title = "build(deps): bump x from 1 to 2"; type = "internal"; breaking = $false }
        @{ title = "revert!: 戻す"; type = $null; breaking = $true }
    ) {
        param($title, $type, $breaking)
        $labels = getTitleLabels $title
        $labels.Type | Should -Be $type
        $labels.Breaking | Should -Be $breaking
    }

    It "形が違う・git が自動で作るタイトルでは何も決めない: <title>" -TestCases @(
        @{ title = "" }
        @{ title = "機能を足す" }
        @{ title = "feature: 型が違う" }
        @{ title = "Feat: 大文字" }
        @{ title = "feat:空白が無い" }
        @{ title = 'Revert "feat: 足す"' }
        @{ title = "Merge branch 'main'" }
    ) {
        param($title)
        getTitleLabels $title | Should -BeNullOrEmpty
    }
}

Describe "getLabelChanges" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ラベルが無い PR に型のラベルを付ける"; title = "feat: 足す"; current = @(); expected = "add=enhancement remove=" }
        @{ name = "付いていれば何もしない"; title = "fix: 直す"; current = @("bug"); expected = "add= remove=" }
        @{ name = "! で breaking も付ける"; title = "feat!: 変える"; current = @(); expected = "add=breaking,enhancement remove=" }
        @{ name = "型を変えたら古い型のラベルを外す"; title = "docs: 書く"; current = @("bug"); expected = "add=documentation remove=bug" }
        @{ name = "! を外したら breaking を外す"; title = "feat: 足す"; current = @("enhancement", "breaking"); expected = "add= remove=breaking" }
        @{ name = "型のラベルが 2 つあれば、型に合わないほうを外す"; title = "ci: 道具"; current = @("internal", "enhancement"); expected = "add= remove=enhancement" }
        @{ name = "自動で扱わないラベルには触らない"; title = "test: 足す"; current = @("dependencies", "perf-check", "needs-windows", "windows-ok", "windows-ng"); expected = "add=internal remove=" }
        @{ name = "revert は型のラベルに触らない"; title = "revert: 戻す"; current = @("bug", "breaking"); expected = "add= remove=breaking" }
        @{ name = "revert! は breaking だけ付ける"; title = "revert!: 戻す"; current = @("enhancement"); expected = "add=breaking remove=" }
        @{ name = "形が違うタイトルでは何もしない"; title = "足す"; current = @("bug", "breaking"); expected = "add= remove=" }
        @{ name = "GitHub が作る取り消しの PR のタイトルでは何もしない"; title = 'Revert "feat: 足す"'; current = @("enhancement"); expected = "add= remove=" }
        @{ name = "ラベルの名前は大文字・小文字を区別する"; title = "fix: 直す"; current = @("Bug"); expected = "add=bug remove=" }
    ) {
        param($title, $current, $expected)
        formatChanges (getLabelChanges $title $current) | Should -Be $expected
    }
}

Describe "apply_pr_labels.ps1" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "足す・外すラベルを 1 行ずつ出す"; title = "feat!: 変える"; json = '["bug","perf-check"]'; expected = @("add: enhancement", "add: breaking", "remove: bug") }
        @{ name = "今のラベルが空の配列"; title = "docs: 書く"; json = "[]"; expected = @("add: documentation") }
        @{ name = "今のラベルが 1 つ"; title = "docs: 書く"; json = '["documentation"]'; expected = @() }
        @{ name = "形が違うタイトルでは何も出さない"; title = "書く"; json = '["bug"]'; expected = @() }
    ) {
        param($title, $json, $expected)
        $out = @(& $apply -Title $title -LabelsJson $json)
        $LASTEXITCODE | Should -Be 0
        ($out -join "|") | Should -Be ($expected -join "|")
    }
}
