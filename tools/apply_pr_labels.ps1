# PR のタイトルの型から、リリースノートの分類のラベル（.github/release.yml）を付け外しする（.github/workflows/label.yml が使う）。
#
#   .\tools\apply_pr_labels.ps1 -Title "feat!: ..." -LabelsJson '["bug"]'               足す・外すラベルを出すだけ
#   .\tools\apply_pr_labels.ps1 -Title "feat!: ..." -Number 12                          gh で PR 12 の今のラベルを読み、付け外しする（CI）
#
# 型とラベルの対応・付け外しの決め方は tools/commit_message_rules.ps1 の $typeRules と getLabelChanges にある（ここには書かない）。
# 触るのは自動で付け外しするラベル（$managedLabels）だけで、ほかのラベル（dependencies・perf-check など）には触らない。
# gh を呼ぶところは tools/pr_labels_gh.ps1 にある。タイトルとラベルは信頼できない入力として引数で受け取り、式として評価しない。
# Windows PowerShell 5.1 と PowerShell 7（CI の ubuntu）の両方で動かす。
param (
    [Parameter(Mandatory = $true)]
    [AllowEmptyString()]
    [string]$Title,
    # PR の今のラベルの名前の JSON の配列。-Number が 0 のときだけ使う（-Number を渡したときは gh で今のラベルを読み直す）
    [string]$LabelsJson = "[]",
    # PR の番号。0 なら gh を呼ばず、-LabelsJson から足す・外すラベルを出すだけ
    [int]$Number = 0
)

$ErrorActionPreference = "Stop"

. ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "commit_message_rules.ps1").Replace('`', '``')))
. ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "pr_labels_gh.ps1").Replace('`', '``')))

if ($Number -gt 0) {
    $repo = $env:GITHUB_REPOSITORY
    if (!$repo) { throw "GITHUB_REPOSITORY が空です。" }
    # イベントの時点のラベルではなく、今のラベルを読む（前の実行が付けたラベルを見落とさないため）
    $current = getPrLabels $repo $Number
} else {
    # 5.1 の ConvertFrom-Json は配列を 1 つのオブジェクトのまま返すため、変数に受けてから並べ直す
    $parsed = ConvertFrom-Json $LabelsJson
    $current = @($parsed | ForEach-Object { [string]$_ })
}
$changes = getLabelChanges $Title $current

foreach ($label in $changes.Add) { Write-Output "add: $label" }
foreach ($label in $changes.Remove) { Write-Output "remove: $label" }
if ($Number -gt 0) { setPrLabels $repo $Number $changes.Add $changes.Remove }
exit 0
