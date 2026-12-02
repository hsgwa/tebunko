# 部品（lib・indexerLib）のクラスの静的メソッドを呼ばない決まりのテスト。
# 部品は画面・司令・取り込みや検索のワーカーなど、いくつものランスペースが読み込む。PowerShell 5.1 のクラスの静的メソッドは、
# 同じクラスを後から読み込んだランスペースで動き、そこが別の仕事をしている間は空くまで待つ（司令が呼ぶと、ワーカーの取り込みに引きずられる）。
# 決まりは docs/design/structure/classes.md「クラスと関数の使い分け」。画面のクラス（ui\ 配下）は画面のスレッドだけが読むので対象外
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
}

Describe "部品のクラスの静的メソッド" -Tag Meta {
    It "ui\ の外で定義したクラスの静的メソッドを、どこからも呼ばない（コンストラクタ ::new は呼んでよい）" {
        $files = @(Get-ChildItem "${scriptsDir}" -Recurse -Filter *.ps1)
        $asts = @{}
        $classes = @{}
        foreach ($file in $files) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $asts[$file.FullName] = $ast
            if ($file.FullName -match "\\ui\\") { continue }
            foreach ($type in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.TypeDefinitionAst] }, $true)) {
                if ($type.IsClass) { $classes[$type.Name] = $true }
            }
        }
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($path in $asts.Keys) {
            $calls = $asts[$path].FindAll({
                    param($node)
                    $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $node.Static -and
                    $node.Expression -is [System.Management.Automation.Language.TypeExpressionAst] -and
                    $node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $node.Member.Value -ne "new"
                }, $true)
            foreach ($call in $calls) {
                if ($classes.ContainsKey($call.Expression.TypeName.Name)) {
                    $found.Add("$($path.Substring($scriptsDir.Length + 1)):$($call.Extent.StartLineNumber): $($call.Extent.Text)")
                }
            }
        }
        $found -join "`n" | Should -BeNullOrEmpty
    }
}
