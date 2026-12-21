# PR のタイトルの型から、リリースノートの分類のラベル（.github/release.yml）を付け外しする（.github/workflows/label.yml が使う）。
#
#   .\tools\apply_pr_labels.ps1 -Title "feat!: ..." -LabelsJson '["bug"]'               足す・外すラベルを出すだけ
#   .\tools\apply_pr_labels.ps1 -Title "feat!: ..." -LabelsJson '["bug"]' -Number 12    gh で PR 12 のラベルを付け外しする（CI）
#
# 型とラベルの対応・付け外しの決め方は tools/commit_message_rules.ps1 の $typeRules と getLabelChanges にある（ここには書かない）。
# 触るのは自動で付け外しするラベル（$managedLabels）だけで、ほかのラベル（dependencies・perf-check など）には触らない。
# タイトルとラベルは信頼できない入力として引数で受け取り、式として評価しない。
# Windows PowerShell 5.1 と PowerShell 7（CI の ubuntu）の両方で動かす。
param (
    [Parameter(Mandatory = $true)]
    [AllowEmptyString()]
    [string]$Title,
    # PR の今のラベルの名前の JSON の配列（Actions の toJSON(github.event.pull_request.labels.*.name)）
    [string]$LabelsJson = "[]",
    # PR の番号。0 なら gh を呼ばず、足す・外すラベルを出すだけ
    [int]$Number = 0
)

$ErrorActionPreference = "Stop"

. ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "commit_message_rules.ps1").Replace('`', '``')))

# 5.1 の ConvertFrom-Json は配列を 1 つのオブジェクトのまま返すため、変数に受けてから並べ直す
$parsed = ConvertFrom-Json $LabelsJson
$current = @($parsed | ForEach-Object { [string]$_ })
$changes = getLabelChanges $Title $current

foreach ($label in $changes.Add) { Write-Output "add: $label" }
foreach ($label in $changes.Remove) { Write-Output "remove: $label" }
if ($Number -le 0) { exit 0 }

# 付け外しは REST の issues のラベルの口で行う（PR も issue の番号でラベルを持つ）。リポジトリは GITHUB_REPOSITORY（owner/name）
$repo = $env:GITHUB_REPOSITORY
if (!$repo) { throw "GITHUB_REPOSITORY が空です。" }
if ($changes.Add.Count -gt 0) {
    $fields = @()
    foreach ($label in $changes.Add) { $fields += @("-f", "labels[]=$label") }
    gh api --method POST "repos/$repo/issues/$Number/labels" @fields --silent
    if ($LASTEXITCODE -ne 0) { throw "ラベルを付けられませんでした（gh api の終了コード $LASTEXITCODE）。" }
}
foreach ($label in $changes.Remove) {
    gh api --method DELETE "repos/$repo/issues/$Number/labels/$([uri]::EscapeDataString($label))" --silent
    if ($LASTEXITCODE -ne 0) { throw "ラベル $label を外せませんでした（gh api の終了コード $LASTEXITCODE）。" }
}
exit 0
