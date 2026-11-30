# 画面のスモークテスト: UI オートメーションの問い合わせを大量に出して画面のタイマー（DispatcherTimer）を止めても、
# 問い合わせが止んだあとに検索が最後まで進む（タイマーの張り直し。docs/design/gui/responsiveness.md「タイマーが止まったときの張り直し」）。
# 流すのは Gui タグ（gui.yml）。共通の関数は gui_helpers.ps1。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"

    function startGuiQueryFlood {
        # 別のスレッド（MTA）から、窓の子孫を全部たどる問い合わせを Seconds 秒のあいだ出し続ける。返すのは止めるときに使う控え
        param ([int]$Handle, [int]$Seconds)

        $shell = [powershell]::Create()
        [void]$shell.AddScript({
                param ($handle, $seconds)
                Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
                $element = [Windows.Automation.AutomationElement]::FromHandle([IntPtr]$handle)
                $clock = [Diagnostics.Stopwatch]::StartNew()
                $count = 0
                while ($clock.Elapsed.TotalSeconds -lt $seconds) {
                    try { [void]$element.FindAll([Windows.Automation.TreeScope]::Descendants, [Windows.Automation.Condition]::TrueCondition) } catch { Write-Verbose "問い合わせが失敗した: $($_.Exception.Message)" }
                    try { [void]$element.FindFirst([Windows.Automation.TreeScope]::Descendants, (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::AutomationIdProperty, "SummaryText"))) } catch { Write-Verbose "問い合わせが失敗した: $($_.Exception.Message)" }
                    $count++
                }
                return $count
            }).AddArgument($Handle).AddArgument($Seconds)
        return @{ Shell = $shell; Result = $shell.BeginInvoke() }
    }
}

Describe "S14 問い合わせの洪水のあとも、検索が最後まで進む" -Tag Gui {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
        $script:indexCount = 500
        $script:perIndex = 19
        $script:hitTotal = $script:indexCount * $script:perIndex
        $script:tool = newGuiTool $TestDrive
        $tsvRoot = Join-Path $TestDrive "tsv"
        foreach ($i in 1..$script:indexCount) {
            foreach ($j in 1..$script:perIndex) {
                $file = "見積{0:000}{1:000}" -f $i, $j
                newTsv "$tsvRoot\インデックス$("{0:000}" -f $i)\$file.xlsx\$(toIndexFileName "Sheet1")" @("品名`t数", "試験の語`t1")
            }
        }
        [void](newContentIndexFiles $tsvRoot "$($script:tool.Work)\store\content")
        $folders = foreach ($i in 1..$script:indexCount) {
            @{ name = ("インデックス{0:000}" -f $i); path = (Join-Path $TestDrive ("元のフォルダ\{0:000}" -f $i)); enabled = $true }
        }
        $config = readGuiConfig $script:tool
        $config | Add-Member -NotePropertyName targetFolders -NotePropertyValue @($folders) -Force
        writeGuiConfig $script:tool.Dir $config
    }

    It "検索の始めに問い合わせを 3 本で 30 秒出し続けても、止んだあと検索が終わる" {
        $S = startGui $script:tool "S14"
        invokeGuiScene $S {
            selectGuiTab $S "SearchTab" "WordBox"
            setGuiText $S (findGui $S.Window -Id "WordBox") "試験の語"
            waitGuiEnabled $S (findGui $S.Window -Id "SearchButton") "検索"
            $summary = findGui $S.Window -Id "SummaryText"
            $floods = @(1..3 | ForEach-Object { startGuiQueryFlood ([int]$S.Window.Current.NativeWindowHandle) 30 })
            try {
                clickGui $S $S.Window "SearchButton" "検索"
                setGuiStep $S "問い合わせを出し続ける"
                $queries = 0
                foreach ($flood in $floods) { $queries += [int](@($flood.Shell.EndInvoke($flood.Result))[0]) }
            } finally {
                foreach ($flood in $floods) { $flood.Shell.Dispose() }
            }
            setGuiStep $S "問い合わせが止んだあと、検索が終わる"
            $hits = $script:hitTotal.ToString("N0")
            $clock = [Diagnostics.Stopwatch]::StartNew()
            $text = ""
            while ($clock.Elapsed.TotalSeconds -lt 120) {
                $text = getGuiText $summary
                if ($text -like "一致 $hits 件（$hits ファイル）*") { break }
                Start-Sleep -Milliseconds 500
            }
            $finished = [Math]::Round($clock.Elapsed.TotalSeconds, 1)
            closeGui $S
            $rearms = @(getGuiTimerRearms $S).Count
            Write-Host ("S14: 問い合わせ {0} 回・止んでから {1} 秒・張り直し {2} 回・最後の文「{3}」" -f $queries, $finished, $rearms, $text)
            $text | Should -BeLike "一致 $hits 件（$hits ファイル）*"
        }
    }

    It "利用者の環境に触っていない（Office のプロセスの数も変わらない）" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}