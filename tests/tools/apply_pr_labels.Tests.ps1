# PR のタイトルの型からラベルを決める判定（tools\commit_message_rules.ps1 の getTitleLabels・getLabelChanges）と、
# 付け外しを出すスクリプト（tools\apply_pr_labels.ps1）、gh を呼ぶ部品（tools\pr_labels_gh.ps1）のテスト。本物の gh は呼ばない（Mock する）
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
        @{ name = "ラベルの名前は大文字・小文字を区別しない（付いていれば足さない）"; title = "fix: 直す"; current = @("Bug"); expected = "add= remove=" }
        @{ name = "外すときは付いている名前のまま返す"; title = "docs: 書く"; current = @("Bug", "Breaking"); expected = "add=documentation remove=Breaking,Bug" }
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

Describe "pr_labels_gh.ps1（gh を Mock する）" -Tag Unit {
    BeforeAll {
        . "$PSScriptRoot\..\..\tools\pr_labels_gh.ps1"
        # gh が入っていない PC でも Mock できるよう、先に同じ名前の関数を置く
        function gh { throw "本物の gh は呼ばない" }
    }

    BeforeEach {
        $calls = New-Object System.Collections.ArrayList
    }

    It "今のラベルは GET の口から読む" {
        Mock gh { $null = $calls.Add($args -join " "); $global:LASTEXITCODE = 0; "enhancement"; "perf-check" }
        $labels = getPrLabels "owner/repo" 12
        ($labels -join ",") | Should -Be "enhancement,perf-check"
        $calls.Count | Should -Be 1
        $calls[0] | Should -Be "api repos/owner/repo/issues/12/labels --paginate --jq .[].name"
    }

    It "今のラベルを読めなければ止める" {
        Mock gh { $global:LASTEXITCODE = 1; "gh: Not Found (HTTP 404)" }
        { getPrLabels "owner/repo" 12 } | Should -Throw "*PR のラベルを読めませんでした*"
    }

    It "足すラベルを 1 回の POST でまとめて付け、外すラベルを 1 つずつ DELETE する" {
        Mock gh { $null = $calls.Add($args -join " "); $global:LASTEXITCODE = 0 }
        setPrLabels "owner/repo" 12 @("enhancement", "breaking") @("bug")
        $calls.Count | Should -Be 2
        $calls[0] | Should -Be "api --method POST repos/owner/repo/issues/12/labels -f labels[]=enhancement -f labels[]=breaking --silent"
        $calls[1] | Should -Be "api --method DELETE repos/owner/repo/issues/12/labels/bug --silent"
    }

    It "足す・外すものが無ければ gh を呼ばない" {
        Mock gh { $null = $calls.Add($args -join " "); $global:LASTEXITCODE = 0 }
        setPrLabels "owner/repo" 12 @() @()
        $calls.Count | Should -Be 0
    }

    It "付けられなければ止める" {
        Mock gh { $global:LASTEXITCODE = 1; "gh: Validation Failed (HTTP 422)" }
        { setPrLabels "owner/repo" 12 @("enhancement") @() } | Should -Throw "*ラベルを付けられませんでした*"
    }

    It "外すラベルが既に無い（404）なら注意を出して続ける" {
        Mock gh { $null = $calls.Add($args -join " "); $global:LASTEXITCODE = 1; "gh: Label does not exist (HTTP 404)" }
        $warnings = @(setPrLabels "owner/repo" 12 @() @("bug", "breaking") 3>&1)
        $calls.Count | Should -Be 2
        $warnings.Count | Should -Be 2
        "$($warnings[0])" | Should -Match "bug"
    }

    It "外せない（404 以外）なら止める" {
        Mock gh { $global:LASTEXITCODE = 1; "gh: Forbidden (HTTP 403)" }
        { setPrLabels "owner/repo" 12 @() @("bug") } | Should -Throw "*ラベル bug を外せませんでした*"
    }
}

Describe "apply_pr_labels.ps1 -Number（gh を Mock する）" -Tag Unit {
    BeforeAll {
        function gh { throw "本物の gh は呼ばない" }
        $savedRepo = $env:GITHUB_REPOSITORY
    }

    AfterAll {
        $env:GITHUB_REPOSITORY = $savedRepo
    }

    It "イベントの時点のラベルではなく、gh で読み直した今のラベルから付け外しする" {
        $calls = New-Object System.Collections.ArrayList
        # GET では前の実行が付けた enhancement を返す
        Mock gh { $null = $calls.Add($args -join " "); $global:LASTEXITCODE = 0; if ($args -contains "--jq") { "enhancement" } }
        $env:GITHUB_REPOSITORY = "owner/repo"
        $out = @(& $apply -Title "fix: 直す" -LabelsJson "[]" -Number 7)
        ($out -join "|") | Should -Be "add: bug|remove: enhancement"
        $calls.Count | Should -Be 3
        $calls[0] | Should -Match "^api repos/owner/repo/issues/7/labels "
        $calls[1] | Should -Match "labels\[\]=bug"
        $calls[2] | Should -Match "labels/enhancement"
    }
}

Describe "label.yml とワークフローの動かし方" -Tag Meta {
    BeforeAll {
        $workflowDir = Join-Path (Resolve-Path "$PSScriptRoot\..\..") ".github\workflows"
        $labelYml = [System.IO.File]::ReadAllText((Join-Path $workflowDir "label.yml")) -replace "`r`n", "`n"
    }

    # 公開リポジトリでは GitHub が pull_request_target を既定で止め、ワークフローは起動に失敗する。必須チェックでないと気付けない
    It "どのワークフローも pull_request_target で動かさない" {
        $files = @(Get-ChildItem -LiteralPath $workflowDir -Filter *.yml)
        $files.Count | Should -BeGreaterThan 5
        $found = @($files | Where-Object {
            $lines = [System.IO.File]::ReadAllLines($_.FullName)
            @($lines | Where-Object { ($_ -replace "#.*$", "") -match "\bpull_request_target\b" }).Count -gt 0
        } | ForEach-Object { $_.Name })
        ($found -join ", ") | Should -Be ""
    }

    It "label.yml は pull_request で動き、書き込めないフォークの PR と Dependabot の PR を外す" {
        $labelYml | Should -Match "(?m)^on:\n  pull_request:\n    types: \[opened, edited, reopened\]$"
        $labelYml | Should -Match ([regex]::Escape("github.event.pull_request.head.repo.full_name == github.repository &&"))
        $labelYml | Should -Match ([regex]::Escape("github.event.pull_request.user.login != 'dependabot[bot]' &&"))
    }
}
