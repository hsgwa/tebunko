# コミットメッセージの 1 行目・PR や Issue のタイトルが Conventional Commits の形かどうかの判定（AGENTS.md「GitHub の運用」）。
# 副作用（exit・Write-Host など）を持たない部品だけを置く。tools/check_commit_message.ps1・tools/check_compat_golden.ps1・
# tools/apply_pr_labels.ps1 から dot-source して使う（型(範囲)!: 説明 を読み取る正規表現を 2 か所以上に書かない）。

# 使える型と使い分け、PR に自動で付けるラベル（.github/release.yml がリリースノートの分類に使う）。
# 型とラベルの対応はこの表だけに書く（tools/apply_pr_labels.ps1・.github/workflows/label.yml も、この表から決める）。
# label が $null の型は、型のラベルを自動で付けも外しもしない。note はラベルについて利用者に添える説明
$typeRules = [ordered]@{
    feat     = @{ text = "機能の追加・変更"; label = "enhancement" }
    fix      = @{ text = "不具合の修正"; label = "bug" }
    docs     = @{ text = "文書だけの変更"; label = "documentation" }
    refactor = @{ text = "動きを変えない書き直し"; label = "internal" }
    perf     = @{ text = "速さの改善"; label = "enhancement" }
    test     = @{ text = "テストだけの追加・修正"; label = "internal" }
    style    = @{ text = "書式だけの変更（空白・改行など）"; label = "internal" }
    build    = @{ text = "配布物の作り方・依存の更新"; label = "internal"; note = "Dependabot の依存の更新は Dependabot が dependencies を付ける" }
    ci       = @{ text = "CI・git のフック・開発用の道具"; label = "internal" }
    chore    = @{ text = "上のどれにも当たらないもの"; label = "internal" }
    revert   = @{ text = "前の変更の取り消し"; label = $null; note = "自動では付けない。取り消した PR と同じラベルをメンテナが付ける" }
}

# 型に ! が付いたとき（前の版と互換が無くなる変更）に足すラベル
$breakingLabel = "breaking"

# 自動で付け外しするラベル（表の型のラベルと breaking）。ほかのラベル（dependencies・perf-check など）には触らない
$managedLabels = @(@($typeRules.Values | ForEach-Object { $_.label } | Where-Object { $_ }) + $breakingLabel | Select-Object -Unique)

# 型ごとの説明（型の一覧として利用者に出す。tools/check_commit_message.ps1）。上の表から作り、別に書かない
$types = [ordered]@{}
foreach ($name in $typeRules.Keys) {
    $rule = $typeRules[$name]
    $about = @()
    if ($rule.label) { $about += "ラベル $($rule.label)" }
    if ($rule.note) { $about += $rule.note }
    $types[$name] = "$($rule.text)（$($about -join '。')）"
}

# git が自動で作るメッセージ
$generated = '^(Merge |Revert "|fixup! |squash! |amend! )'

# 「<型>(<範囲>)!: <説明>」の形。! は前の版と互換が無くなる変更（breaking）の印
$titlePattern = '^(?<type>[^(!:\s]+)(\((?<scope>[^()]*)\))?(?<breaking>!)?: (?<subject>.*)$'

# 1 行目を調べ、問題があれば理由を返す（問題が無ければ $null）。git が自動で作るメッセージは調べない
function findProblem([string]$line) {
    if ($line -match $generated) { return $null }
    if ($line -cnotmatch $titlePattern) {
        return "「<型>: <説明>」の形になっていません（型の後ろに半角のコロンと空白が 1 つ要ります）"
    }
    # 後の -match で $Matches が上書きされるため、先に取り出す
    $type = $Matches.type
    $scope = $Matches.scope
    $subject = $Matches.subject
    # [ordered] のキーは大文字・小文字を区別しないため、小文字であることは別に確かめる
    if (!$types.Contains($type) -or $type -cne $type.ToLowerInvariant()) {
        return "型「$type」は使えません"
    }
    if ($null -ne $scope -and $scope -notmatch '^\S+$') {
        return "範囲「($scope)」は空白を含まない 1 語にしてください"
    }
    if ($subject -notmatch '^\S') {
        return "説明がありません（コロンの後ろの空白は 1 つにしてください）"
    }
    return $null
}

# タイトルの型に ! が付いているか（前の版と互換が無くなる変更かどうか）。
# 形が違う・git が自動で作るメッセージのときは $false（check_commit_message.ps1 が別に形を止めるため、ここでは問わない）
function testBreakingTitle([string]$line) {
    if ($line -match $generated) { return $false }
    if ($line -cmatch $titlePattern) {
        return [bool]$Matches.breaking
    }
    return $false
}

# PR のタイトルから、付けるべきラベル（$managedLabels のうち）を返す。
# 形が違う・git が自動で作るメッセージのときは $null（何も決めない。ラベルに触らない）。
# 返すのは Type（型のラベル。revert のように自動で付けない型は $null）と Breaking（! があるか）
function getTitleLabels([string]$line) {
    if ($line -match $generated) { return $null }
    if (findProblem $line) { return $null }
    $null = $line -cmatch $titlePattern
    return @{ Type = $typeRules[$Matches.type].label; Breaking = [bool]$Matches.breaking }
}

# PR のタイトルと今のラベルから、足すラベルと外すラベルを決める（Add・Remove。どちらも名前の配列）。
# 触るのは $managedLabels だけ。型を変えたら古い型のラベルを外し、! を外したら breaking を外す。
# タイトルの形が違う・git が自動で作るメッセージのときは何もしない。revert のように型のラベルを自動で付けない型では、
# 型のラベルには触らず breaking だけを決める（メンテナが付けたラベルを外さないため）。
# GitHub のラベルの名前は大文字・小文字を区別しないため、比べるときも区別しない（-contains・-eq）。外すときは付いている名前のまま返す
function getLabelChanges([string]$title, [string[]]$current) {
    $add = @()
    $remove = @()
    $have = @($current | Where-Object { $_ })
    $wanted = getTitleLabels $title
    if ($null -eq $wanted) { return @{ Add = $add; Remove = $remove } }

    $keep = @()
    if ($wanted.Type) {
        $keep += $wanted.Type
        if ($have -notcontains $wanted.Type) { $add += $wanted.Type }
    }
    if ($wanted.Breaking) {
        $keep += $breakingLabel
        if ($have -notcontains $breakingLabel) { $add += $breakingLabel }
    }
    # 外してよいのは、型のラベルを決めた型なら $managedLabels の全部、決めない型（revert）なら breaking だけ
    $removable = if ($wanted.Type) { $managedLabels } else { @($breakingLabel) }
    foreach ($label in $have) {
        if ($removable -contains $label -and $keep -notcontains $label) { $remove += $label }
    }
    return @{ Add = $add; Remove = $remove }
}
