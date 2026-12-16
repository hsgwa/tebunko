# 画面のタイマー（DispatcherTimer）は、shell.ps1 の newTimer だけで作ることを確かめるテスト。
# 全部のタイマーを 1 か所で作ると、優先度や調べの手（docs/design/gui/responsiveness.md「タイマーが止まったときの見張り」など）を
# 1 か所で入れられる。直接 New-Object で作ると、それが漏れる。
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

Describe "ツールチップの表示時間" -Tag Meta {
    It "ツールチップの表示時間（ShowDuration）に 2^30 ms を超える値を書かない" {
        # 超えると、ツールチップが開いたときに WPF が作るタイマーの期限が桁あふれし、画面のタイマーが全部止まる
        # （docs/design/gui/responsiveness.md「ツールチップの表示時間」）
        $over = New-Object System.Collections.Generic.List[string]
        $root = [System.IO.Path]::GetFullPath(${scriptsDir}).TrimEnd("\")
        foreach ($file in Get-ChildItem -LiteralPath ${scriptsDir} -Recurse -File | Where-Object { $_.Extension -in @(".ps1", ".xaml") }) {
            $text = [System.IO.File]::ReadAllText($file.FullName)
            foreach ($m in [regex]::Matches($text, '(?i)ShowDuration\s*=\s*"(\d+)"|SetShowDuration\([^,]+,\s*(\d+)\s*\)')) {
                $value = if ($m.Groups[1].Success) { $m.Groups[1].Value } else { $m.Groups[2].Value }
                if ([long]$value -gt 1073741824) {
                    $over.Add("$($file.FullName.Substring($root.Length + 1)): $($m.Value)")
                }
            }
        }
        @($over) | Should -BeNullOrEmpty
    }
}

Describe "画面のタイマーを作る所" -Tag Meta {
    It "DispatcherTimer を作るのは shell.ps1 の newTimer だけ" {
        $creations = @(getDispatcherTimerCreations)
        $creations | Should -Be @("shared\ui\shell.ps1:newTimer") -Because "タイマーは newTimer で作る（優先度や調べの手を 1 か所で入れられるように）"
    }
}