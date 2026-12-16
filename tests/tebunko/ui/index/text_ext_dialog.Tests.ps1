# 取り込み対象の拡張子のダイアログ（scripts/tebunko/ui/index/text_ext_dialog.ps1）のハンドラの失敗のテスト。
# 窓は出さない。showOwnedDialog を差し替え、開いている間の操作を、本物の部品の RaiseEvent で起こす。
# ハンドラは関数の実体を変数に取って呼ぶため、Mock はその関数自体には効かない。中で名前で呼ぶ関数を Mock して失敗させる
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
    . "${scriptsDir}\shared\ui\message_view.ps1"
    . "${scriptsDir}\shared\ui\app_host.ps1"
    . "${scriptsDir}\shared\ui\shell.ps1"
    . "${scriptsDir}\tebunko\ui\index\text_ext_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\text_ext_dialog.ps1"

    ${xamlDir}       = "${scriptsDir}\tebunko\xaml"
    ${sharedXamlDir} = "${scriptsDir}\shared\xaml"
    ${iconXamlFile}  = "${xamlDir}\app_icon.xaml"
}

Describe "取り込み対象の拡張子のダイアログのハンドラの失敗" -Tag Unit {
    It "［既定に戻す］の中の失敗を 1 回知らせ、ダイアログの外へ出さない" {
        Mock reportUnexpectedError { }
        # まとめてチェックを変えた後の、見せ方を直す処理を失敗させる
        # （開いたときと 1 行ずつの変化は、実体を取った関数で呼ぶため、この Mock に当たらない）
        Mock updateIndexTextExtensionDialogView { throw "見せ方を直せない" }
        Mock showOwnedDialog {
            param ($dialog)
            $dialog.FindName("TextExtResetButton").RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
            return $false
        }

        $script:result = "未定"
        { $script:result = showIndexTextExtensionsDialog -Owner $null -IndexName "営業" -Excluded @(".log") } | Should -Not -Throw

        $script:result | Should -BeNullOrEmpty
        Should -Invoke reportUnexpectedError -Times 1 -Exactly
        Should -Invoke updateIndexTextExtensionDialogView -Times 1 -Exactly
    }
}
