# 画面のタイマー（DispatcherTimer）は、shell.ps1 の newTimer だけで作ることを確かめるテスト。
# 全部のタイマーを 1 か所で作ると、止まったまま戻らないとき（docs/design/gui/responsiveness.md「タイマーが止まったときの張り直し」）の
# 張り直しや調べの手を、1 か所に入れれば全部に効く。直接 New-Object で作ると、それが漏れる。
# 構文の木で、scripts\ の .ps1 から DispatcherTimer を作る式（New-Object の型・[...DispatcherTimer]::new）を探す。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"

    function getDispatcherTimerCreations {
        # DispatcherTimer を作る式を、"<scripts からの相対パス>:<囲む関数（無ければ空）>" の並びで返す
        $found = New-Object System.Collections.Generic.List[string]
        $root = [System.IO.Path]::GetFullPath(${scriptsDir}).TrimEnd("\")
        foreach ($file in Get-ChildItem -LiteralPath ${scriptsDir} -Recurse -Filter *.ps1) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $nodes = $ast.FindAll({
                    param ($n)
                    if ($n -is [System.Management.Automation.Language.CommandAst] -and "$($n.GetCommandName())" -eq "New-Object") {
                        return [bool]($n.CommandElements | Select-Object -Skip 1 | Where-Object { $_.Extent.Text -match "DispatcherTimer" })
                    }
                    if ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Static -and "$($n.Member.Value)" -eq "new") {
                        return $n.Expression.Extent.Text -match "DispatcherTimer"
                    }
                    return $false
                }, $true)
            foreach ($node in $nodes) {
                $owner = ""
                $parent = $node.Parent
                while ($null -ne $parent) {
                    if ($parent -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $owner = $parent.Name; break }
                    $parent = $parent.Parent
                }
                $found.Add("$($file.FullName.Substring($root.Length + 1)):$owner")
            }
        }
        return @($found)
    }
}

Describe "画面のタイマーを作る所" -Tag Meta {
    It "DispatcherTimer を作るのは shell.ps1 の newTimer だけ" {
        $creations = @(getDispatcherTimerCreations)
        $creations | Should -Be @("shared\ui\shell.ps1:newTimer") -Because "タイマーは newTimer で作る（止まったときの張り直しが全部に効くように）"
    }
}