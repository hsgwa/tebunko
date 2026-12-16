# 取り込んだファイルの一覧のダイアログ（scripts/tebunko/ui/index/index_files_dialog.ps1）のハンドラの失敗のテスト。
# 窓は出さない。showOwnedDialog を差し替え、開いている間の操作を、本物の部品で起こす。裏の仕事（startJob）はその場で結果を返す。
# ハンドラは関数の実体を変数に取って呼ぶため、Mock はその関数自体には効かない。中で名前で呼ぶ関数を Mock して失敗させる
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\message_view.ps1"
    . "${scriptsDir}\shared\ui\app_host.ps1"
    . "${scriptsDir}\shared\ui\shell.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\text_ext_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_detail_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_files_dialog.ps1"

    ${xamlDir}       = "${scriptsDir}\tebunko\xaml"
    ${sharedXamlDir} = "${scriptsDir}\shared\xaml"
    ${iconXamlFile}  = "${xamlDir}\app_icon.xaml"

    # 行のダブルクリックで開く先（index_detail.ps1）。このテストでは呼ばない
    function openListedFileFolder { param ($row) }
}

Describe "取り込んだファイルの一覧のダイアログのハンドラの失敗" -Tag Unit {
    It "［失敗のみ］の絞り込みの中の失敗を 1 回知らせ、ダイアログの外へ出さない" {
        $script:breakNotice = $false
        Mock reportUnexpectedError { }
        Mock getWorkspaceJobQueue { $null }
        # 読み込みは、その場で 0 件の一覧を返す
        Mock startJob { & $onDone @(@{ Rows = @(); Failed = 0; Pending = 0 }) $null }
        # 0 件の案内を作る処理を、開いた後だけ失敗させる
        Mock getIndexFilesEmptyNotice { if ($script:breakNotice) { throw "案内を作れない" }; "" }
        Mock showOwnedDialog {
            param ($dialog)
            $script:breakNotice = $true
            $dialog.FindName("IndexFilesFailedRadio").IsChecked = $true
            return $false
        }

        { showIndexFilesDialog -Owner $null -IndexName "営業" -Filter "All" } | Should -Not -Throw

        Should -Invoke reportUnexpectedError -Times 1 -Exactly
    }
}
