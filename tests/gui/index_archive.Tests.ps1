# 画面のスモークテスト: ［インデックス管理］のエクスポート・インポート（gui_helpers.ps1 の useGuiFileOpenPicker）。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"
}

Describe "S2b エクスポート・インポート" -Tag Gui {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
        $script:tool = newGuiTool $TestDrive
        $script:source = Join-Path $TestDrive "元のフォルダ\営業"
        newGuiSourceFolder $script:source
        $config = readGuiConfig $script:tool
        $config | Add-Member -NotePropertyName targetFolders -NotePropertyValue @(@{ name = "営業"; path = $script:source; enabled = $true }) -Force
        writeGuiConfig $script:tool.Dir $config
        $script:exportDest = Join-Path $TestDrive "エクスポート先"
        [void][IO.Directory]::CreateDirectory($script:exportDest)
    }

    It "エクスポート → 削除 → インポートで、同じインデックスが一覧に戻る" {
        $S = startGui $script:tool "S2b"
        invokeGuiScene $S {
            setGuiStep $S "起動時のタブ・取り込み"
            selectGuiTab $S "IndexTab" "IndexingButton"
            startGuiIndexing $S
            waitGui $S "取り込みの完了" ${guiIndexTimeout} {
                (getGuiText (findGui $S.Window -Id "IndexFooterFiles")) -like "合計: [1-9]*"
            } | Out-Null

            setGuiStep $S "［エクスポート…］"
            $row = @(getGuiGridRows (findGui $S.Window -Id "IndexGrid"))[0]
            selectGui $row
            checkGuiRow $S $row
            clickGuiAction $S "ActionExport" "［エクスポート…］"
            $dialog = waitGuiWindow $S "エクスポートのダイアログ" -Id "ExportPathBox"
            getGuiText (findGui $dialog -Id "ExportTitleText") | Should -Be "営業" -Because "見出しの代わりに対象の名前を枠に出す"
            getGuiText (findGui $dialog -Id "ExportSizeText") | Should -Match "^\d+ ファイル・\d+\.\d MB$" -Because "ダイアログを開く前に別スレッドで数えた大きさが出る"
            getGuiText (findGui $dialog -Id "ExportFileText") | Should -BeLike "営業_インデックス_*.zip として保存します"
            getGuiText (findGui $dialog -Id "CautionText") | Should -BeLike "このファイルには、元のファイルの本文と元のフォルダの場所が含まれます。*"
            setGuiText $S (findGui $dialog -Id "ExportPathBox") $script:exportDest
            clickGui $S $dialog "ExportButton" "［エクスポート］"
            waitGuiWindowClosed $S $dialog "エクスポートのダイアログ"
            waitGui $S "書き出しの完了" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "StatusText")) -like "*書き出しました*"
            } | Out-Null
            (getGuiText (findGui $S.Window -Id "StatusText")).Contains("インデックス [営業] を") | Should -BeTrue -Because "書き出したインデックスの名前がステータスに出る"
            $zip = @(Get-ChildItem -LiteralPath $script:exportDest -Filter "*.zip")
            $zip.Count | Should -Be 1
            $script:zipPath = $zip[0].FullName

            setGuiStep $S "一覧から削除（インポートし直すため）"
            clickGuiAction $S "ActionDelete" "［削除…］"
            answerGuiConfirm $S "削除の確認" "インデックスを削除しますか" "削除する"
            waitGui $S "一覧から消える" ${guiDefaultTimeout} { @(getGuiGridRows (findGui $S.Window -Id "IndexGrid")).Count -eq 0 } | Out-Null

            setGuiStep $S "［インポート…］"
            clickGuiAction $S "ActionImport" "［インポート…］"
            useGuiFileOpenPicker $S $zip[0].FullName
            $dialog = waitGuiWindow $S "インポートのダイアログ" -Id "NameBox"
            getGuiValue (findGui $dialog -Id "NameBox") | Should -Be "営業"
            getGuiValue (findGui $dialog -Id "FolderBox") | Should -Be $script:source
            getGuiText (findGui $dialog -Id "ImportTitleText") | Should -Be "営業" -Because "見出しの代わりに zip の中身を枠に出す"
            getGuiText (findGui $dialog -Id "ImportSizeText") | Should -Match "^\d+ ファイル・\d+\.\d MB"
            waitGui $S "元のフォルダが見つかった表示" ${guiDefaultTimeout} { (getGuiText (findGui $dialog -Id "SourceCheckText")) -eq "見つかりました" } | Out-Null
            clickGui $S $dialog "ImportButton" "［インポート］"
            waitGuiWindowClosed $S $dialog "インポートのダイアログ"

            setGuiStep $S "インポートの完了 → 続けて更新するかの確認（取りやめる）"
            # 更新の確認が 1 回だけ出る（題は「<名前> をインポートしました」。ほかの確認を挟まない）
            $confirm = waitGuiWindow $S "インポート後の更新の確認" -Id "HeadingText" -Text "高速化のためのインデックスを作成しますか？" -Timeout ${guiIndexTimeout}
            $confirm.Current.Name | Should -BeLike "*をインポートしました"
            getGuiText (findGui $confirm -Id "ImportIndexHint") | Should -Be "高速化のためのインデックスを作成します。作成しなくても検索はできます（結果は同じ）。"
            clickGui $S $confirm "CancelButton" "確認の［あとで］"
            waitGuiWindowClosed $S $confirm "インポート後の更新の確認"
            waitGui $S "インポートの完了" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "StatusText")) -like "*インポートしました*次の更新までは、検索が遅くなることがあります。"
            } | Out-Null
            # 取りやめでは何も取り込まずにインデクサが終わる（終わるまでは作成中の表示）。終わったあとも、ステータスは取りやめの文のまま
            waitGui $S "取りやめた更新が終わる" ${guiIndexTimeout} { -not (testGuiIndexing $S) } | Out-Null
            (getGuiText (findGui $S.Window -Id "StatusText")) | Should -BeLike "*次の更新までは、検索が遅くなることがあります。"
            # 更新を取りやめても、2-gram の索引は画面の裏の仕事が本文インデックスから作る
            waitGui $S "取りやめた後、2-gram の索引が裏でできる" ${guiIndexTimeout} {
                Test-Path -LiteralPath "$($script:tool.Work)\store\gram\営業\toc.tsv"
            } | Out-Null
            $row = waitGui $S "一覧に戻る" ${guiDefaultTimeout} { @(getGuiGridRows (findGui $S.Window -Id "IndexGrid")) | Select-Object -First 1 }
            (getGuiRowTexts $row) | Should -Contain "営業"
            Test-Path -LiteralPath "$($script:tool.Work)\store\content\営業" | Should -BeTrue

            setGuiStep $S "同じ名前のインポート（別の名前にする → 置き換える）"
            clickGuiAction $S "ActionImport" "［インポート…］"
            useGuiFileOpenPicker $S $zip[0].FullName
            $dialog = waitGuiWindow $S "インポートのダイアログ" -Id "NameBox"
            getGuiText (findGui $dialog -Id "CollisionHeading") | Should -Be "同じ名前のインデックス [営業] があります"
            getGuiValue (findGui $dialog -Id "NameBox") | Should -Be "営業(2)" -Because "初めの選択は別の名前にする"
            isGuiSelected (findGui $dialog -Id "RenameRadio") | Should -BeTrue
            selectGui (findGui $dialog -Id "OverwriteRadio")
            getGuiValue (findGui $dialog -Id "NameBox") | Should -Be "営業" -Because "置き換えるときは zip の名前に戻す"
            getGuiText (findGui $dialog -Id "CollisionNotice") | Should -Be "今のインデックス [営業] は、インポートするもので置き換わります。"
            clickGui $S $dialog "ImportButton" "［インポート］"
            waitGuiWindowClosed $S $dialog "インポートのダイアログ"
            setGuiStep $S "置き換えの完了 → 続けて更新する"
            $confirm = waitGuiWindow $S "インポート後の更新の確認" -Id "HeadingText" -Text "高速化のためのインデックスを作成しますか？" -Timeout ${guiIndexTimeout}
            $confirm.Current.Name | Should -BeLike "*をインポートしました" -Because "確認は 1 回だけで、題はインポート用の文言"
            clickGui $S $confirm "StartButton" "確認の［作成する（更新を開始）］"
            waitGuiWindowClosed $S $confirm "インポート後の更新の確認"
            waitGui $S "更新の完了で 2-gram の索引ができる" ${guiIndexTimeout} {
                Test-Path -LiteralPath "$($script:tool.Work)\store\gram\営業\toc.tsv"
            } | Out-Null
            @(getGuiGridRows (findGui $S.Window -Id "IndexGrid")).Count | Should -Be 1 -Because "置き換えたので増えない"

            # 2-gram の索引ができても、更新はまだ終わっていないことがある。更新中に閉じると「中止して閉じますか？」が出て、閉じる待ちが切れる
            waitGui $S "更新が終わる" ${guiIndexTimeout} { -not (testGuiIndexing $S) } | Out-Null
            closeGui $S
        }
    }

    It "2 件にチェックを付けると、まとめてエクスポートし、まとめて削除できる" {
        $tool3 = newGuiTool (Join-Path $TestDrive "まとめて")
        $sourceA = Join-Path $TestDrive "まとめて元\営業"
        $sourceB = Join-Path $TestDrive "まとめて元\総務"
        newGuiSourceFolder $sourceA
        newGuiSourceFolder $sourceB
        $config = readGuiConfig $tool3
        $config | Add-Member -NotePropertyName targetFolders -NotePropertyValue @(
            @{ name = "営業"; path = $sourceA; enabled = $true }, @{ name = "総務"; path = $sourceB; enabled = $true }) -Force
        writeGuiConfig $tool3.Dir $config
        $dest = Join-Path $TestDrive "まとめて先"
        [void][IO.Directory]::CreateDirectory($dest)

        $S = startGui $tool3 "S2d"
        invokeGuiScene $S {
            setGuiStep $S "取り込み"
            selectGuiTab $S "IndexTab" "IndexingButton"
            startGuiIndexing $S
            waitGui $S "取り込みの完了" ${guiIndexTimeout} {
                (getGuiText (findGui $S.Window -Id "IndexFooterFiles")) -like "合計: [1-9]*"
            } | Out-Null

            setGuiStep $S "2 件にチェックを付けてまとめて［エクスポート…］"
            foreach ($row in @(getGuiGridRows (findGui $S.Window -Id "IndexGrid"))) { checkGuiRow $S $row }

            setGuiStep $S "エクスポートのダイアログを［キャンセル］で閉じる"
            clickGuiAction $S "ActionExport" "［エクスポート…］"
            $cancelDialog = waitGuiWindow $S "エクスポートのダイアログ" -Id "ExportPathBox"
            clickGui $S $cancelDialog "CancelButton" "［キャンセル］"
            waitGuiWindowClosed $S $cancelDialog "エクスポートのダイアログ"
            (getGuiText (findGui $S.Window -Id "StatusText")) | Should -Be "エクスポートを取りやめました"

            setGuiStep $S "書き出し先が無いと、画面の上の帯に理由が出る"
            clickGuiAction $S "ActionExport" "［エクスポート…］"
            $failDialog = waitGuiWindow $S "エクスポートのダイアログ" -Id "ExportPathBox"
            setGuiText $S (findGui $failDialog -Id "ExportPathBox") (Join-Path $TestDrive "無い書き出し先")
            clickGui $S $failDialog "ExportButton" "［エクスポート］"
            waitGuiWindowClosed $S $failDialog "エクスポートのダイアログ"
            waitGui $S "帯に理由が出る" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "IndexNoticeText")) -like "*見つかりません*"
            } | Out-Null
            $noticeRect = (findGui $S.Window -Id "IndexNoticeText").Current.BoundingRectangle
            ($S.Window.Current.BoundingRectangle.Right - $noticeRect.Right) | Should -BeLessThan 80
            clickGui $S $S.Window "IndexNoticeClose" "帯の［閉じる］"
            waitGui $S "帯が消える" ${guiDefaultTimeout} { (findGui $S.Window -Id "IndexNoticeText").Current.IsOffscreen } | Out-Null

            setGuiStep $S "もう一度失敗させて帯を出し、続けて成功させると帯が自分で消える（閉じるボタンで消えたあとでは確かめにならないので、出したままにする）"
            clickGuiAction $S "ActionExport" "［エクスポート…］"
            $failDialog2 = waitGuiWindow $S "エクスポートのダイアログ" -Id "ExportPathBox"
            setGuiText $S (findGui $failDialog2 -Id "ExportPathBox") (Join-Path $TestDrive "無い書き出し先")
            clickGui $S $failDialog2 "ExportButton" "［エクスポート］"
            waitGuiWindowClosed $S $failDialog2 "エクスポートのダイアログ"
            waitGui $S "帯が出る" ${guiDefaultTimeout} { -not (findGui $S.Window -Id "IndexNoticeText").Current.IsOffscreen } | Out-Null

            setGuiStep $S "2 件にチェックを付けてまとめて［エクスポート…］"
            clickGuiAction $S "ActionExport" "［エクスポート…］"
            $dialog = waitGuiWindow $S "エクスポートのダイアログ" -Id "ExportPathBox"
            getGuiText (findGui $dialog -Id "ExportTitleText") | Should -Be "2 件のインデックス"
            getGuiText (findGui $dialog -Id "ExportSizeText") | Should -Match "^\d+ ファイル・\d+\.\d MB$"
            setGuiText $S (findGui $dialog -Id "ExportPathBox") $dest
            clickGui $S $dialog "ExportButton" "［エクスポート］"
            waitGuiWindowClosed $S $dialog "エクスポートのダイアログ"
            waitGui $S "書き出しの完了" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "StatusText")) -like "*2 件のインデックスをエクスポートしました*"
            } | Out-Null
            @(Get-ChildItem -LiteralPath $dest -Filter "*.zip").Count | Should -Be 2
            waitGui $S "成功で帯が消える" ${guiDefaultTimeout} { (findGui $S.Window -Id "IndexNoticeText").Current.IsOffscreen } | Out-Null

            setGuiStep $S "まとめて［削除…］"
            clickGuiAction $S "ActionDelete" "［削除…］"
            answerGuiConfirm $S "まとめての削除の確認" "2 件のインデックスを削除しますか" "削除する"
            waitGui $S "一覧から消える" ${guiDefaultTimeout} { @(getGuiGridRows (findGui $S.Window -Id "IndexGrid")).Count -eq 0 } | Out-Null
            (getGuiText (findGui $S.Window -Id "StatusText")) | Should -BeLike "*2 件のインデックスを削除しました*"

            closeGui $S
        }
    }

    It "別のワークスペース: ［設定］で空のフォルダに切り替えてから、書き出した zip をインポートすると、その中にインデックスができる" {
        $tool2 = newGuiTool (Join-Path $TestDrive "別のPC")
        $workspaceB = Join-Path $TestDrive "別のワークスペース"
        [void][IO.Directory]::CreateDirectory($workspaceB)

        $S = startGui $tool2 "S2c"
        invokeGuiScene $S {
            setGuiStep $S "［設定］で空のフォルダに切り替える"
            selectGuiTab $S "SettingsTab" "ChangeWorkspaceButton"
            clickGui $S $S.Window "ChangeWorkspaceButton" "［変更…］"
            useGuiFolderPicker $S $workspaceB
            answerGuiConfirm $S "ワークスペースを変える確認" "へ移動します" "移動する"
            waitGui $S "ワークスペースが切り替わる" ${guiDefaultTimeout} { (getGuiValue (findGui $S.Window -Id "WorkspaceBox")) -eq $workspaceB } | Out-Null

            setGuiStep $S "［インポート…］"
            selectGuiTab $S "IndexTab" "ActionsButton"
            clickGuiAction $S "ActionImport" "［インポート…］"
            useGuiFileOpenPicker $S $script:zipPath
            $dialog = waitGuiWindow $S "インポートのダイアログ" -Id "NameBox"
            getGuiValue (findGui $dialog -Id "NameBox") | Should -Be "営業"
            clickGui $S $dialog "ImportButton" "［インポート］"
            waitGuiWindowClosed $S $dialog "インポートのダイアログ"

            # 更新の確認が 1 回だけ出る（題は「<名前> をインポートしました」。ほかの確認を挟まない）
            $confirm = waitGuiWindow $S "インポート後の更新の確認" -Id "HeadingText" -Text "高速化のためのインデックスを作成しますか？" -Timeout ${guiIndexTimeout}
            $confirm.Current.Name | Should -BeLike "*をインポートしました"
            getGuiText (findGui $confirm -Id "ImportIndexHint") | Should -Be "高速化のためのインデックスを作成します。作成しなくても検索はできます（結果は同じ）。"
            clickGui $S $confirm "CancelButton" "確認の［あとで］"
            waitGuiWindowClosed $S $confirm "インポート後の更新の確認"
            waitGui $S "インポートの完了" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "StatusText")).Contains("インデックス [営業] をインポートしました")
            } | Out-Null
            $row = waitGui $S "一覧に出る" ${guiDefaultTimeout} { @(getGuiGridRows (findGui $S.Window -Id "IndexGrid")) | Select-Object -First 1 }
            (getGuiRowTexts $row) | Should -Contain "営業"
            Test-Path -LiteralPath "$workspaceB\store\content\営業" | Should -BeTrue -Because "切り替えた先のワークスペースに入る"
            Test-Path -LiteralPath "$($tool2.Work)\store\content\営業" | Should -BeFalse -Because "切り替える前のワークスペースには入らない"

            closeGui $S
        }
    }

    It "利用者の環境に触っていない（Office のプロセスの数も変わらない）" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}
