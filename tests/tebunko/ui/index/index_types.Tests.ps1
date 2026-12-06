# ［インデックス管理］の一覧・詳細・失敗した行の型（tebunko\ui\index\index_types.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\shared\ui\types.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_types.ps1"

    # PropertyChanged で通知されたプロパティ名を集める
    function watchChanges($target) {
        $names = New-Object System.Collections.Generic.List[string]
        $target.add_PropertyChanged([System.ComponentModel.PropertyChangedEventHandler]{ param($sender, $e) $names.Add($e.PropertyName) }.GetNewClosure())
        , $names
    }
}

Describe "FolderItem" -Tag Unit {
    It "有効・名前・パスは変わったときだけ通知する" {
        $item = [FolderItem]::new()
        $names = watchChanges $item
        $item.SetEnabled($true); $item.SetEnabled($true)
        $item.SetName("営業"); $item.SetName("営業")
        $item.SetPath("C:\共有\営業部"); $item.SetPath("C:\共有\営業部")
        $item.Enabled | Should -Be $true
        $item.Name | Should -Be "営業"
        $item.Path | Should -Be "C:\共有\営業部"
        @($names) | Should -Be @("Enabled", "Name", "Path")
    }

    It "名前・パスがソフトハイフン・大文字と小文字だけ変わっても、変わったとして通知する" {
        $item = [FolderItem]::new()
        $item.SetName("ab"); $item.SetPath("C:\ab")
        $names = watchChanges $item
        $item.SetName("a$([char]0xAD)b"); $item.SetName("A$([char]0xAD)b")
        $item.SetPath("C:\a$([char]0xAD)b")
        @($names) | Should -Be @("Name", "Name", "Path")
        convertToCharCodes @($item.Name) | Should -Be (convertToCharCodes @("A$([char]0xAD)b"))
    }

    It "状態・件数をまとめて変えて通知する" {
        $item = [FolderItem]::new()
        $names = watchChanges $item
        $item.SetStatus("作成済み", "Green")
        $item.SetStats("12 件", "Excel 10 件", "2026/09/01")
        $item.StatusText | Should -Be "作成済み"
        $item.StatusBrush | Should -Be "Green"
        $item.FileCountText | Should -Be "12 件"
        $item.FileCountToolTip | Should -Be "Excel 10 件"
        $item.LastIngestedText | Should -Be "2026/09/01"
        @($names) | Should -Be @("StatusText", "StatusBrush", "FileCountText", "FileCountToolTip", "LastIngestedText")
    }

    It "ステータスの列をまとめて変えて通知する" {
        $item = [FolderItem]::new()
        $names = watchChanges $item
        $item.SetIndexState("最新", "更新済み 10 件", "Ok", "", 0)
        $item.IndexText | Should -Be "最新"
        $item.IndexToolTip | Should -Be "更新済み 10 件"
        $item.IndexLevel | Should -Be "Ok"
        @($names) | Should -Be @("IndexText", "IndexToolTip", "IndexLevel", "IndexSub", "IndexPercent")
    }

    It "行のボタンは、同じ値なら通知しない" {
        $item = [FolderItem]::new()
        $names = watchChanges $item
        $item.SetRowActions("Stop", $true); $item.SetRowActions("Stop", $true)
        $item.SetRowActions("Stop", $false)
        $item.RowAction | Should -Be "Stop"
        $item.RowUpdateEnabled | Should -Be $false
        @($names) | Should -Be @("RowAction", "RowUpdateEnabled", "RowAction", "RowUpdateEnabled")
    }

    It "更新中の進み具合は、補足と棒の 2 つだけを通知する" {
        $item = [FolderItem]::new()
        $item.SetIndexState("更新中", "ヒント", "Run", "10%", 10)
        $names = watchChanges $item
        $item.SetIndexProgress("45%", 45)
        $item.IndexSub | Should -Be "45%"
        $item.IndexPercent | Should -Be 45
        $item.IndexText | Should -Be "更新中"
        @($names) | Should -Be @("IndexSub", "IndexPercent")
    }
}
