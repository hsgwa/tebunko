# 画面のスモークテスト S14: 速くする部品（DLL）の知らせ（共通の関数は gui_helpers.ps1）。
# DLL を置いていなければ出さず、置いてあるのに古い（ソースが変わった後）ときだけ、ステータスバーの右に出して gui_error_log.txt に理由を書く。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"
}

Describe "S14 速くする部品（DLL）の知らせ" -Tag Gui {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
    }

    It "DLL を置いていなければ、ステータスバーに知らせを出さない" -Skip:($env:TEBUNKO_GUI_SINGLE -eq "1") {
        $tool = newGuiTool (Join-Path $TestDrive "nodll")
        # 手元でビルドした DLL が写っていれば消す（このテストでは「置いていない」形にする）
        Remove-Item -LiteralPath "$($tool.Dir)\scripts\native\tebunko.core.dll" -Force -ErrorAction SilentlyContinue
        $S = startGui $tool "S14 DLL なし"
        invokeGuiScene $S {
            setGuiStep $S "起動時の読み込みが終わる"
            waitGui $S "起動時の読み込みの終わり" ${guiDefaultTimeout} { (getGuiText (findGui $S.Window -Id "StatusText")) -ne "読み込んでいます…" } | Out-Null
            # 決めるのは裏の仕事なので、終わる時間を見込んで少し待ってから、出ていないことを確かめる
            Start-Sleep -Seconds 3
            testGuiVisible (findGui $S.Window -Id "NativeStatusText") | Should -Be $false
            closeGui $S
        }
    }

    It "DLL が古い（ソースが変わった後）ときは、ステータスバーの右に知らせを出し、理由を記録に書く" -Skip:($env:TEBUNKO_GUI_SINGLE -eq "1") {
        $tool = newGuiTool (Join-Path $TestDrive "stale")
        & "$($tool.Dir)\scripts\native\build.ps1" *> $null
        [System.IO.File]::AppendAllText("$($tool.Dir)\scripts\native\NativeInfo.cs", "// changed`r`n")
        $S = startGui $tool "S14 DLL が古い"
        invokeGuiScene $S {
            setGuiStep $S "ステータスバーの右の知らせ"
            # 隠れた部品も UI オートメーションに出るので、見えるまで待つ
            $notice = waitGui $S "ステータスバーの右の知らせ（NativeStatusText）" ${guiDefaultTimeout} {
                $e = findGui $S.Window -Id "NativeStatusText"
                if (testGuiVisible $e) { $e }
            }
            (getGuiText $notice) | Should -Be "速くする部品（DLL）を使えません: ビルドし直しが要ります"
            $log = waitGui $S "gui_error_log.txt の記録" ${guiDefaultTimeout} {
                $path = Join-Path $tool.Work "gui_error_log.txt"
                if (Test-Path -LiteralPath $path) {
                    $text = [System.IO.File]::ReadAllText($path)
                    if ($text -like "*理由: stale*") { $text }
                }
            }
            $log | Should -BeLike "*速くする部品（DLL）を使えません（起動時）*"
            # 同じ裏の仕事の結果が「バージョン情報」にも渡り、同じ短い理由で出る
            setGuiStep $S "「バージョン情報」の DLL の行"
            clickGui $S $S.Window "AboutLink" "バージョン情報"
            $about = waitGuiWindow $S "「バージョン情報」のダイアログ" -Id "VersionText"
            (getGuiText (findGui $about -Id "NativeText")) | Should -Be "使えません（ビルドし直しが要ります）"
            clickGui $S $about "CloseButton" "［OK］"
            waitGuiWindowClosed $S $about "「バージョン情報」"
            closeGui $S
        }
    }

    It "利用者の環境に触っていない" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}
