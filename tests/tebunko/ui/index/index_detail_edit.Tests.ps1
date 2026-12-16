# 詳細欄の直し（tebunko\ui\index\index_store.ps1 の commitIndexDetailEdit・changeIndexSubfolders と、index_detail.ps1 の changeIndexTextExtensions）のテスト。
# 押せない間（更新中・ほかの処理の間）は、反映も、行の値への戻しも、ダイアログも出さないこと。画面は偽物にする。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"

    $script:calls = New-Object System.Collections.Generic.List[string]
    $script:blocker = ""
    $script:indexingNow = $false

    function getCurrentIndexJobBlocker { $script:blocker }
    function isIndexingOrPreparing { $script:indexingNow }
    function isIndexing { $script:indexingNow }
    function getIndexTargetItem { $script:targetItem }
    function getIndexTopOnlyTagText { param ([bool]$subfolders) "tag" }
    function saveTargets { param ([switch]$Quiet) $script:calls.Add("saveTargets") }
    function syncIndexTextExtensions { $script:calls.Add("syncIndexTextExtensions") }
    function showIndexTextExtensionsDialog { param ($Owner, $IndexName, $Excluded, $Counts, $CountsSource, $CountsTime) $script:calls.Add("dialog:$IndexName"); $null }
    function getIndexTextExtensionDetailRow { param ($current, $entry) @{ Counts = @(); Source = ""; Time = "" } }

    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_detail_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_store.ps1"
    # 反映の道（改名・元のフォルダの変更）は、index_store_job.Tests.ps1 が確かめる。ここでは呼ばれたことだけを見る
    function applyIndexEdit { param ($item, $changes) $script:calls.Add("applyIndexEdit:$($changes.Name)") }

    # index_detail.ps1 は、いちばん外側で画面の部品に触るため、読み込まずに必要な関数だけを取り出す
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\index\index_detail.ps1", [ref]$null, [ref]$null)
    foreach ($functionName in @("changeIndexTextExtensions", "getIndexTextExcludesOf", "setIndexDetailEditable", "testIndexDetailEditable", "setIndexTextExtChangeable")) {
        $node = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $functionName }, $true)
        . ([scriptblock]::Create($node.Extent.Text))
    }

    function newFakeUi {
        $fake = @{}
        foreach ($name in @("IndexDetailName", "IndexDetailPath", "IndexDetailSubfolders", "ChangeIndexTextExtensionsButton", "IndexDetailEditError")) {
            $fake[$name] = [pscustomobject]@{ IsEnabled = $true; Text = ""; IsChecked = $false; Visibility = "Collapsed" }
        }
        return $fake
    }

    function resetDetailEdit {
        # 毎回、画面と状態を初めの形に戻す
        $script:calls.Clear()
        $script:blocker = ""
        $script:indexingNow = $false
        $script:ui = newFakeUi
        $script:targetItems = @()
        $script:leftoverIndexes = @()
        $script:indexingState = $null
        $script:indexDetailApplying = $false
        $script:indexDetailEditable = $true
        $script:indexTextExtChangeable = $true
    }
}

Describe "commitIndexDetailEdit" -Tag Unit {
    BeforeEach {
        resetDetailEdit
        $script:detailEditItem = [pscustomobject]@{ Name = "営業"; Path = "C:\共有\営業部" }
        $script:targetItems = @($script:detailEditItem)
        $ui.IndexDetailName.Text = "営業2"
        $ui.IndexDetailPath.Text = "C:\共有\営業部"
    }

    It "欄が押せない間は、反映も、行の値への戻しもしない" {
        setIndexDetailEditable $false

        commitIndexDetailEdit

        $script:calls | Should -BeNullOrEmpty
        $ui.IndexDetailName.Text | Should -Be "営業2"
    }

    It "欄が押せても、ほかの処理が動いていれば、反映せずに行の値へ戻す" {
        setIndexDetailEditable $true
        $script:blocker = "インデックスの削除"

        commitIndexDetailEdit

        $script:calls | Should -BeNullOrEmpty
        $ui.IndexDetailName.Text | Should -Be "営業"
    }

    It "欄が押せて、動いている処理が無ければ、反映する" {
        setIndexDetailEditable $true

        commitIndexDetailEdit

        @($script:calls) | Should -Be @("applyIndexEdit:営業2")
    }
}

Describe "changeIndexSubfolders" -Tag Unit {
    BeforeEach {
        resetDetailEdit
        $script:targetItem = [pscustomobject]@{ Name = "営業"; Subfolders = $true; SetCalls = 0 }
        $script:targetItem | Add-Member ScriptMethod SetSubfolders { param ($value, $tag) $this.Subfolders = $value; $this.SetCalls++ }
        $ui.IndexDetailSubfolders.IsChecked = $false
    }

    It "チェックが押せない間は、行も設定も変えない" {
        setIndexDetailEditable $false

        changeIndexSubfolders

        $script:targetItem.SetCalls | Should -Be 0
        $script:calls | Should -BeNullOrEmpty
    }

    It "チェックが押せるときは、行を変えて設定に書く" {
        setIndexDetailEditable $true

        changeIndexSubfolders

        $script:targetItem.Subfolders | Should -Be $false
        @($script:calls) | Should -Be @("saveTargets")
    }
}

Describe "詳細の部品の可否と状態" -Tag Unit {
    BeforeEach {
        resetDetailEdit
    }

    It "setIndexDetailEditable は、名前・フォルダパスの欄とサブフォルダの可否と状態を同じ値にする（<enabled>）" -TestCases @(
        @{ enabled = $false }
        @{ enabled = $true }
    ) {
        param ($enabled)

        setIndexDetailEditable $enabled

        testIndexDetailEditable | Should -Be $enabled
        @($ui.IndexDetailName.IsEnabled, $ui.IndexDetailPath.IsEnabled, $ui.IndexDetailSubfolders.IsEnabled) | Should -Be @($enabled, $enabled, $enabled)
    }

    It "setIndexTextExtChangeable は、［変更…］の可否と状態を同じ値にし、名前の欄の状態は変えない" {
        setIndexTextExtChangeable $false

        $script:indexTextExtChangeable | Should -Be $false
        $ui.ChangeIndexTextExtensionsButton.IsEnabled | Should -Be $false
        testIndexDetailEditable | Should -Be $true
    }
}

Describe "changeIndexTextExtensions" -Tag Unit {
    BeforeEach {
        resetDetailEdit
        $script:targetItem = [pscustomobject]@{ Name = "営業" }
        $script:textExtState = @{ Excludes = @{}; Ingested = @{}; Counts = @{} }
        $script:window = $null
    }

    It "［変更…］が押せない間は、ダイアログを出さない" {
        setIndexTextExtChangeable $false

        changeIndexTextExtensions

        $script:calls | Should -BeNullOrEmpty
    }

    It "［変更…］が押せても、更新中ならダイアログを出さない" {
        setIndexTextExtChangeable $true
        $script:indexingNow = $true

        changeIndexTextExtensions

        $script:calls | Should -BeNullOrEmpty
    }

    It "［変更…］が押せて、更新中でなければ、ダイアログを出す" {
        setIndexTextExtChangeable $true

        changeIndexTextExtensions

        $script:calls | Should -Contain "dialog:営業"
    }
}
