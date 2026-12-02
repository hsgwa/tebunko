# tools\ の道具で、C# のソースを実行時にコンパイルする（Add-Type -TypeDefinition）・Windows の API を直接呼ぶ（DllImport）のは、
# 冷えた 1 回目の計測で OS のファイルキャッシュを空にする tools\perf\cold_cache.ps1 だけであることを確かめる。
# 製品（scripts\）の決まりは tests\meta\safety.Tests.ps1 が確かめる（docs/safety/checks.md の 5 番。範囲は scripts\）。
BeforeAll {
    $script:repo = (Resolve-Path "$PSScriptRoot\..\..").ProviderPath
    . (Join-Path $script:repo "tools\script_rules.ps1")
    # tools\poc\export\export_native.ps1 は全件の出力の PoC（ブランチ poc/export-native だけ。マージしない）
    $script:allowed = @("tools\perf\cold_cache.ps1", "tools\poc\export\export_native.ps1")

    function script:findNative([string]$pattern) {
        # コメントを除いた行で、パターンに当たる tools\ のファイル（リポジトリからの相対パス）
        $hits = New-Object System.Collections.Generic.List[string]
        foreach ($file in Get-ChildItem -LiteralPath (Join-Path $script:repo "tools") -Recurse -File -Include "*.ps1", "*.psm1") {
            $rel = $file.FullName.Substring($script:repo.Length + 1)
            foreach ($text in [System.IO.File]::ReadAllLines($file.FullName)) {
                if ((stripLineComment $text) -match $pattern) { $hits.Add($rel); break }
            }
        }
        return , @($hits | Sort-Object -Unique)
    }
}

Describe "tools\ の C# の実行時コンパイルと Windows の API の直接呼び出し" -Tag Meta {
    It "<name> を使うのは tools\perf\cold_cache.ps1 だけ" -TestCases @(
        @{ name = "Add-Type -TypeDefinition"; pattern = 'Add-Type\s+-TypeDefinition' }
        @{ name = "[DllImport(...)]"; pattern = '\[\s*DllImport\s*\(' }
    ) {
        param ($name, $pattern)
        $found = findNative $pattern
        @($found | Where-Object { $script:allowed -notcontains $_ }) -join ", " | Should -BeExactly ""
        $found | Should -Contain "tools\perf\cold_cache.ps1" -Because "検査が効いていること（当たるはずのファイルを見つける）"
    }
}
