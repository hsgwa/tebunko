# 窓を閉じる所と、閉じる状態の持ち主を確かめるテスト（docs/design/structure/closing.md「閉じるときの順番」）。
# 窓を閉じるのは tebunko\ui\shell\app_flags.ps1 の requestWindowClose だけで、呼ぶ所ごとに Ready を立てるか・その場で閉じるかが決まっている。
# 付け間違いは、閉じる処理の記録（TEBUNKO_CLOSE_TRACE）の段の並びでは見分けられない（記録は Ready を見る前に書く）ので、ここで止める。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"

    function getScriptAsts {
        # scripts\ の .ps1 を、"<scripts からの相対パス>" と構文の木の組で返す
        $root = [System.IO.Path]::GetFullPath(${scriptsDir}).TrimEnd("\")
        foreach ($file in Get-ChildItem -LiteralPath ${scriptsDir} -Recurse -File -Filter *.ps1) {
            [pscustomobject]@{
                Path = $file.FullName.Substring($root.Length + 1)
                Ast  = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            }
        }
    }
}

Describe "窓を閉じる所" -Tag Meta {
    It "`$window.Close() を書くのは shell\app_flags.ps1 だけ" {
        $found = foreach ($script in @(getScriptAsts)) {
            $calls = $script.Ast.FindAll({
                    param ($n)
                    $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member.Value)" -eq "Close" -and $n.Expression.Extent.Text -eq '$window'
                }, $true)
            if (@($calls).Count -gt 0) { $script.Path }
        }
        @($found | Sort-Object -Unique) | Should -Be @("tebunko\ui\shell\app_flags.ps1")
    }

    It "閉じる状態の入れ物（`$script:appFlags）に触るのは shell\app_flags.ps1 だけ" {
        $found = foreach ($script in @(getScriptAsts)) {
            $refs = $script.Ast.FindAll({
                    param ($n)
                    $n -is [System.Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -match '^(script:)?appFlags$'
                }, $true)
            if (@($refs).Count -gt 0) { $script.Path }
        }
        @($found | Sort-Object -Unique) | Should -Be @("tebunko\ui\shell\app_flags.ps1")
    }

    It "requestWindowClose を呼ぶ所は 6 か所で、スイッチの組が決めた表のとおり" {
        # closeTimer の 2 か所: 直前に setCloseState で Ready を立ててから、その場で閉じる（-Now）
        # Closing の中の 2 か所: Ready を立てて次の順番で閉じる（-Ready。Closing を聞かずに通す）
        # 仕事の終わりの 2 か所（削除・名前の変更、ワークスペースの移動）: Ready を立てずに次の順番で閉じる（Closing がふつうの道を通る）
        $found = foreach ($script in @(getScriptAsts)) {
            $calls = $script.Ast.FindAll({
                    param ($n)
                    $n -is [System.Management.Automation.Language.CommandAst] -and "$($n.GetCommandName())" -eq "requestWindowClose"
                }, $true)
            foreach ($call in $calls) {
                $switches = @($call.CommandElements | Select-Object -Skip 1 | ForEach-Object { $_.Extent.Text }) -join " "
                "$($script.Path):$switches"
            }
        }
        @($found | Sort-Object) | Should -Be @(
            "tebunko\ui\index\index_store.ps1:"
            "tebunko\ui\settings\settings.ps1:"
            "tebunko\ui\shell\closing.ps1:-Now"
            "tebunko\ui\shell\closing.ps1:-Now"
            "tebunko\ui\shell\closing.ps1:-Ready"
            "tebunko\ui\shell\closing.ps1:-Ready"
        )
    }

    It "closeTimer の -Now の 2 か所は、どれも同じブロックの中で先に Ready を立てている" {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\shell\closing.ps1", [ref]$null, [ref]$null)
        $nowCalls = @($ast.FindAll({
                    param ($n)
                    $n -is [System.Management.Automation.Language.CommandAst] -and "$($n.GetCommandName())" -eq "requestWindowClose" -and $n.Extent.Text -match "-Now"
                }, $true))
        $nowCalls.Count | Should -Be 2
        foreach ($call in $nowCalls) {
            $block = $call.Parent
            while ($null -ne $block -and $block -isnot [System.Management.Automation.Language.StatementBlockAst]) { $block = $block.Parent }
            $before = $block.Extent.Text.Substring(0, $call.Extent.StartOffset - $block.Extent.StartOffset)
            $before | Should -Match 'setCloseState @\{ Ready = \$true \}' -Because "行 $($call.Extent.StartLineNumber) の前で Ready を立てる"
        }
    }
}
