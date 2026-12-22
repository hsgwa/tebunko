# PR のラベルを gh（GitHub の REST の issues のラベルの口）で読み書きする部品（tools/apply_pr_labels.ps1 が dot-source する）。
# PR も issue の番号でラベルを持つ。repo は owner/name。テストは gh を Mock して確かめる（tests/tools/apply_pr_labels.Tests.ps1）。
# Windows PowerShell 5.1 と PowerShell 7（CI の ubuntu）の両方で動かす

# gh api を呼び、終了コードと出力（標準エラーを含む）を返す。
# 5.1 は $ErrorActionPreference が Stop のまま外部コマンドの標準エラーを 2>&1 で受けると止まるため、ここだけ Continue にする
function invokeGhApi([string[]]$arguments) {
    $ErrorActionPreference = "Continue"
    $global:LASTEXITCODE = 0
    $output = @(gh api @arguments 2>&1 | ForEach-Object { "$_" })
    return @{ ExitCode = $LASTEXITCODE; Output = $output }
}

# PR に今付いているラベルの名前を読む（イベントの時点のラベルは、取り消された前の実行が付けたものを含まないため、付け外しの直前に読み直す）
function getPrLabels([string]$repo, [int]$number) {
    $result = invokeGhApi @("repos/$repo/issues/$number/labels", "--paginate", "--jq", ".[].name")
    if ($result.ExitCode -ne 0) { throw "PR のラベルを読めませんでした（gh api の終了コード $($result.ExitCode)）: $($result.Output -join ' ')" }
    return @($result.Output | Where-Object { $_ })
}

# ラベルを足して外す。外すラベルが既に無い（404）ときは、注意を出して続ける（ほかの実行・メンテナが先に外したとき）
function setPrLabels([string]$repo, [int]$number, [string[]]$add, [string[]]$remove) {
    $add = @($add | Where-Object { $_ })
    if ($add.Count -gt 0) {
        $arguments = @("--method", "POST", "repos/$repo/issues/$number/labels")
        foreach ($label in $add) { $arguments += @("-f", "labels[]=$label") }
        $result = invokeGhApi ($arguments + "--silent")
        if ($result.ExitCode -ne 0) { throw "ラベルを付けられませんでした（gh api の終了コード $($result.ExitCode)）: $($result.Output -join ' ')" }
    }
    foreach ($label in @($remove | Where-Object { $_ })) {
        $result = invokeGhApi @("--method", "DELETE", "repos/$repo/issues/$number/labels/$([uri]::EscapeDataString($label))", "--silent")
        if ($result.ExitCode -eq 0) { continue }
        if (($result.Output -join " ") -match "HTTP 404") {
            Write-Warning "ラベル $label は既に外れていました。"
            continue
        }
        throw "ラベル $label を外せませんでした（gh api の終了コード $($result.ExitCode)）: $($result.Output -join ' ')"
    }
}
