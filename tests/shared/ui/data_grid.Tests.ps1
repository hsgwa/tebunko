# DataGrid の共通の部品（shared\ui\data_grid.ps1）のテスト。WPF の要素は STA のスレッドでしか作れない。
BeforeDiscovery {
    $sta = [System.Threading.Thread]::CurrentThread.GetApartmentState() -eq "STA"
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\app_host.ps1"
    . "${scriptsDir}\shared\ui\data_grid.ps1"
}

Describe "getDataGridRowAt" -Tag Unit {
    It "行そのものなら、その行を返す" -Skip:(!$sta) {
        $row = New-Object System.Windows.Controls.DataGridRow
        [object]::ReferenceEquals((getDataGridRowAt $row), $row) | Should -Be $true
    }

    It "<name>では `$null" -TestCases @(
        @{ name = "未指定"; make = { $null } }
        @{ name = "列見出し"; make = { New-Object System.Windows.Controls.Primitives.DataGridColumnHeader } }
        @{ name = "スクロールバー"; make = { New-Object System.Windows.Controls.Primitives.ScrollBar } }
        @{ name = "行に着かない要素"; make = { New-Object System.Windows.Controls.TextBlock } }
        @{ name = "表示する要素でないもの"; make = { "文字列" } }
    ) -Skip:(!$sta) {
        getDataGridRowAt (& $make) | Should -BeNullOrEmpty
    }
}

Describe "列見出しの並べ替えの印（theme.xaml の DataGridColumnHeader）" -Tag Unit {
    BeforeAll {
        function getHeaderMarks($root, $grid) {
            # 見出しごとに、出ている印（▲・▼）と文字の色を「<見出し> <印> <色>」で返す。
            # 折りたたまれた親の中では見出しが作られないので、測るあいだだけ表に出す
            for ($x = $grid; $x; $x = [System.Windows.LogicalTreeHelper]::GetParent($x)) {
                if ($x -is [System.Windows.UIElement]) { $x.Visibility = "Visible" }
            }
            $root.Measure((New-Object System.Windows.Size(900, 600)))
            $root.Arrange((New-Object System.Windows.Rect(0, 0, 900, 600)))
            $root.UpdateLayout()
            $queue = New-Object System.Collections.Queue
            $queue.Enqueue($grid)
            while ($queue.Count) {
                $element = $queue.Dequeue()
                if ($element -is [System.Windows.Controls.Primitives.DataGridColumnHeader] -and $element.Column) {
                    $parts = foreach ($name in "SortUp", "SortDown") { $element.Template.FindName($name, $element) }
                    $area = $element.Template.FindName("SortMark", $element)
                    $marks = if ($area.Visibility -ne "Visible") { "" } else {
                        (@("▲", "▼") | Where-Object { $parts[@("▲", "▼").IndexOf($_)].Visibility -eq "Visible" }) -join ""
                    }
                    "$($element.Content) $marks $($element.Foreground.Color)"
                    continue
                }
                for ($i = 0; $i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($element); $i++) {
                    $queue.Enqueue([System.Windows.Media.VisualTreeHelper]::GetChild($element, $i))
                }
            }
        }
    }

    It "結果の表: いつも ▲▼ を出し、並べ替えた列だけ、向きの 1 つにして濃くする" -Skip:(!$sta) {
        $root = loadXaml "${scriptsDir}\tebunko\xaml\search\result_list.xaml"
        $grid = $root.FindName("ResultGrid")
        $muted = $root.FindResource("Ink.Muted").Color
        $value = $root.FindResource("Ink.Value").Color

        getHeaderMarks $root $grid | Should -Be @("場所 ▲▼ $muted", "種別 ▲▼ $muted", "該当行 ▲▼ $muted")
        $grid.Columns[0].SortDirection = "Ascending"
        getHeaderMarks $root $grid | Should -Be @("場所 ▲ $value", "種別 ▲▼ $muted", "該当行 ▲▼ $muted")
        $grid.Columns[0].SortDirection = "Descending"
        getHeaderMarks $root $grid | Should -Be @("場所 ▼ $value", "種別 ▲▼ $muted", "該当行 ▲▼ $muted")
        $grid.Columns[0].SortDirection = $null
        getHeaderMarks $root $grid | Should -Be @("場所 ▲▼ $muted", "種別 ▲▼ $muted", "該当行 ▲▼ $muted")
    }

    It "並べ替えられない表（インデックス一覧）には印を出さない" -Skip:(!$sta) {
        $root = loadXaml "${scriptsDir}\tebunko\xaml\index\index_list.xaml"
        $grid = $root.FindName("IndexGrid")
        $marks = @(getHeaderMarks $root $grid)
        $marks.Count | Should -Be $grid.Columns.Count
        $marks | Where-Object { $_ -match "[▲▼]" } | Should -BeNullOrEmpty
    }
}
