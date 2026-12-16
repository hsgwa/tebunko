# ツールチップの表示時間の既定（scripts/shared/ui/tooltip_duration.ps1）のテスト。
# .NET Framework 4.8.1 以降は既定が Int32.MaxValue で、ツールチップを開くと WPF が作るタイマーの期限が桁あふれし、
# 画面の DispatcherTimer が全部止まる（docs/design/gui/responsiveness.md「ツールチップの表示時間」）。
# 本物のディスパッチャーを使う。上書きは型ごとに 1 回きりで戻せないので、BeforeAll で 1 回だけ呼ぶ。
Describe "tooltip_duration.ps1" -Tag Unit {
    BeforeAll {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

        $scriptsDir = (Resolve-Path "$PSScriptRoot\..\..\..\scripts").Path
        . "$scriptsDir\shared\ui\tooltip_duration.ps1"
        . "$scriptsDir\shared\ui\trimmed_tooltip.ps1"

        $limit = 1073741824   # 2^30 ms
        $before = [System.Windows.Controls.ToolTipService]::ShowDurationProperty.GetMetadata([System.Windows.FrameworkElement]).DefaultValue
        $overridden = $before -gt $limit
        $failure = setToolTipShowDurationDefault

        # 期限切れのタイマーが残っているところに、間隔 interval の Normal のタイマーを足したとき、
        # 10 ms のタイマーが約 1 秒の間に何回来たかを返す。退出は別のスレッドが Send で入れる（止まったタイマーに頼らない）
        function measureTicksAfterLongTimer {
            param ([int]$interval)

            $dispatcher = [System.Windows.Threading.Dispatcher]::CurrentDispatcher
            $count = @{ Ticks = 0 }
            $short = New-Object System.Windows.Threading.DispatcherTimer([System.Windows.Threading.DispatcherPriority]::Background)
            $short.Interval = [TimeSpan]::FromMilliseconds(10)
            $short.Add_Tick({ $count.Ticks++ }.GetNewClosure())
            $long = New-Object System.Windows.Threading.DispatcherTimer([System.Windows.Threading.DispatcherPriority]::Normal)
            $long.Interval = [TimeSpan]::FromMilliseconds($interval)
            $frame = New-Object System.Windows.Threading.DispatcherFrame
            $exit = [System.Action]{ $frame.Continue = $false }.GetNewClosure()

            $runspace = [runspacefactory]::CreateRunspace()
            $runspace.Open()
            $shell = [powershell]::Create()
            $shell.Runspace = $runspace
            try {
                # (1) 10 ms のタイマーを始める (2) ディスパッチャーを回す前に、期限を過ぎさせる (3) 長いタイマーを始める (4) 回す
                $short.Start()
                [System.Threading.Thread]::Sleep(50)
                $long.Start()
                [void]$shell.AddScript({
                        param ($dispatcher, $exit)
                        [System.Threading.Thread]::Sleep(1000)
                        [void]$dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Send, $exit)
                    }).AddArgument($dispatcher).AddArgument($exit)
                $async = $shell.BeginInvoke()
                [System.Windows.Threading.Dispatcher]::PushFrame($frame)
                [void]$async.AsyncWaitHandle.WaitOne(5000)
            } finally {
                $short.Stop()
                $long.Stop()
                $shell.Dispose()
                $runspace.Dispose()
            }
            return $count.Ticks
        }
    }

    It "再現: 期限切れのタイマーが残っているとき、Int32.MaxValue の間隔の Normal のタイマーを足すと、期限切れのタイマーが止まる" {
        # 直す理由の記録（上書きの前も後も同じ。部品の既定を読まず、値を直に使う）
        measureTicksAfterLongTimer ([int]::MaxValue) | Should -Be 0
    }

    It "既定の表示時間の間隔でタイマーを足しても、期限切れのタイマーが止まらない" {
        $interval = [System.Windows.Controls.ToolTipService]::GetShowDuration((New-Object System.Windows.Controls.TextBlock))

        measureTicksAfterLongTimer $interval | Should -BeGreaterOrEqual 10
    }

    It "上書きのあと、部品（<Label>）の表示時間は 2^30 ms 以下。上書きの前の既定が 2^30 ms を超えていたなら 1 時間" -TestCases @(
        @{ Label = "TextBlock"; Build = { New-Object System.Windows.Controls.TextBlock } }
        @{ Label = "Button"; Build = { New-Object System.Windows.Controls.Button } }
        @{ Label = "ContextMenu の MenuItem"; Build = {
                $menu = New-Object System.Windows.Controls.ContextMenu
                $item = New-Object System.Windows.Controls.MenuItem
                [void]$menu.Items.Add($item)
                $item
            } }
        @{ Label = "DataGridCell"; Build = { New-Object System.Windows.Controls.DataGridCell } }
        @{ Label = "Hyperlink（FrameworkContentElement）"; Build = { New-Object System.Windows.Documents.Hyperlink } }
        @{ Label = "別の窓の中の TextBlock"; Build = {
                $window = New-Object System.Windows.Window
                $text = New-Object System.Windows.Controls.TextBlock
                $window.Content = $text
                $text
            } }
        @{ Label = "コードで付けたツールチップ（addTrimmedToolTip）"; Build = {
                $text = New-Object System.Windows.Controls.TextBlock
                addTrimmedToolTip $text
                $text
            } }
    ) {
        param ($Label, $Build)
        $duration = [System.Windows.Controls.ToolTipService]::GetShowDuration((& $Build))

        $duration | Should -BeLessOrEqual $limit
        if ($overridden) {
            $duration | Should -Be 3600000
        }
    }

    It "明示した値は上書きしない" {
        $text = New-Object System.Windows.Controls.TextBlock
        [System.Windows.Controls.ToolTipService]::SetShowDuration($text, 60000)

        [System.Windows.Controls.ToolTipService]::GetShowDuration($text) | Should -Be 60000
    }

    It "上書きは失敗せず、何度呼んでも例外にならない" {
        $failure | Should -BeNullOrEmpty
        setToolTipShowDurationDefault | Should -BeNullOrEmpty
        setToolTipShowDurationDefault | Should -BeNullOrEmpty
    }

    It "今の既定が <Current> なら、上書きするかは <Expected>" -TestCases @(
        @{ Current = 5000; Expected = $false }
        @{ Current = 1073741824; Expected = $false }
        @{ Current = 2147483647; Expected = $true }
        @{ Current = 3600000; Expected = $false }
    ) {
        param ($Current, $Expected)
        testToolTipShowDurationOverride $Current | Should -Be $Expected
    }

    It "ツール全体の既定は 1 以上・2^30 ms 以下" {
        $value = getToolTipShowDurationMilliseconds

        $value | Should -BeGreaterOrEqual 1
        $value | Should -BeLessOrEqual $limit
    }
}
