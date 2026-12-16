# テキストの開き方のダイアログ（scripts/tebunko/ui/settings/text_open_dialog.ps1）のハンドラの失敗のテスト。
# 窓は出さない。showOwnedDialog を差し替え、開いている間の操作を、本物の部品の RaiseEvent で起こす。
# ハンドラは関数の実体を変数に取って呼ぶため、Mock はその関数自体には効かない。中で名前で呼ぶ関数を Mock して失敗させる
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\message_view.ps1"
    . "${scriptsDir}\shared\ui\app_host.ps1"
    . "${scriptsDir}\shared\ui\shell.ps1"
    . "${scriptsDir}\tebunko\ui\settings\text_open_view.ps1"
    . "${scriptsDir}\tebunko\ui\settings\text_open_dialog.ps1"

    ${xamlDir}       = "${scriptsDir}\tebunko\xaml"
    ${sharedXamlDir} = "${scriptsDir}\shared\xaml"
    ${iconXamlFile}  = "${xamlDir}\app_icon.xaml"
    $window = $null
}

Describe "テキストの開き方のダイアログのハンドラの失敗" -Tag Unit {
    It "エディタの［変更…］の中の失敗を 1 回知らせ、ダイアログの外へ出さない" {
        Mock reportUnexpectedError { }
        Mock readTextExtensionSettings { @{ Notepad = @(); EditorPath = "" } }
        Mock pickAndSaveTextEditor { throw "エディタを選べない" }
        Mock showOwnedDialog {
            param ($dialog)
            $dialog.FindName("TextExtEditorChangeButton").RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            return $false
        }

        { showTextOpenDialog } | Should -Not -Throw

        Should -Invoke reportUnexpectedError -Times 1 -Exactly
        Should -Invoke pickAndSaveTextEditor -Times 1 -Exactly
    }
}
