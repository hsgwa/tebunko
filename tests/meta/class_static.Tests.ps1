# 部品（lib・indexerLib）のクラスに静的メソッドを作らない・呼ばない決まりのテスト。
# 部品は画面・司令・取り込みや検索のワーカーなど、いくつものランスペースが読み込む。PowerShell 5.1 のクラスの静的メソッドの本体は、
# 同じクラスを最後に読み込んだランスペース（ワーカー）のセッション状態で動き、ワーカーが .NET・COM の呼び出しの中（列の待ちなど）にいる間は
# 1 回約 250〜285 ms 待つ（司令が呼ぶと、ワーカーに引きずられる）。$script:・$global: もワーカーの値になる。
# 決まりは docs/design/structure/classes.md「クラスと関数の使い分け」。画面のクラス（ui\ 配下）は画面のスレッドだけが読むので対象外。
# 呼び方は書き方がいくつもある（$t = [Foo]; $t::Kind()・[Foo]::$m()・AddScript の文字列の中など）ので、定義を落として塞ぎ、呼び出しは分かりやすい形を見つけて落とす
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"

    function getPartClassAsts {
        # scripts の全ファイルの AST と、ui\ の外で定義したクラス（TypeDefinitionAst）
        $asts = @{}
        $classes = New-Object System.Collections.Generic.List[object]
        foreach ($file in @(Get-ChildItem "${scriptsDir}" -Recurse -Filter *.ps1)) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $asts[$file.FullName] = $ast
            # 置き場所のパスに \ui\ があっても外さないよう、scripts からの相対パスで見る
            if ((getRelativeScriptPath $file.FullName) -match "(^|[\\/])ui[\\/]") { continue }
            foreach ($type in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.TypeDefinitionAst] }, $true)) {
                if ($type.IsClass) { $classes.Add([pscustomobject]@{ Path = $file.FullName; Type = $type }) }
            }
        }
        return @{ Asts = $asts; Classes = $classes }
    }

    function getRelativeScriptPath([string]$path) {
        return $path.Substring($scriptsDir.Length + 1)
    }
}

Describe "部品のクラスの静的メソッド" -Tag Meta {
    BeforeAll {
        $script:parts = getPartClassAsts
    }

    It "ui\ の外のクラスに、静的メソッドを定義しない（コンストラクタ・静的プロパティはよい）" {
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($entry in $script:parts.Classes) {
            foreach ($member in $entry.Type.Members) {
                if ($member -is [System.Management.Automation.Language.FunctionMemberAst] -and $member.IsStatic -and !$member.IsConstructor) {
                    $found.Add("$(getRelativeScriptPath $entry.Path):$($member.Extent.StartLineNumber): $($entry.Type.Name)::$($member.Name)")
                }
            }
        }
        $found -join "`n" | Should -BeNullOrEmpty
    }

    It "ui\ の外で定義したクラスの静的メソッドを、どこからも呼ばない（コンストラクタ ::new は呼んでよい）" {
        $names = @{}
        foreach ($entry in $script:parts.Classes) { $names[$entry.Type.Name] = $true }
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($path in $script:parts.Asts.Keys) {
            $calls = $script:parts.Asts[$path].FindAll({
                    param($node)
                    $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $node.Static -and
                    $node.Expression -is [System.Management.Automation.Language.TypeExpressionAst] -and
                    !($node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $node.Member.Value -eq "new")
                }, $true)
            foreach ($call in $calls) {
                if ($names.ContainsKey($call.Expression.TypeName.Name)) {
                    $found.Add("$(getRelativeScriptPath $path):$($call.Extent.StartLineNumber): $($call.Extent.Text)")
                }
            }
        }
        $found -join "`n" | Should -BeNullOrEmpty
    }
}
