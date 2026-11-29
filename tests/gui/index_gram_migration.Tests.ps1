# 画面のスモークテスト: 前の版（版 1）の gram 索引があるときの、起動時の確認と作り直し。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"

    function script:getContentHash {
        # 本文インデックス（store\content）の全ファイルの中身のハッシュ（作り直しの前後で変わらないことの確かめ）
        param ($tool)
        return (@(Get-ChildItem -LiteralPath "$($tool.Work)\store\content" -Recurse -File | Sort-Object FullName | ForEach-Object { (Get-FileHash -LiteralPath $_.FullName).Hash }) -join "|")
    }

    function script:useLegacyGram {
        # 索引を、前の版（見本 compat\gram\v1）の形に置き換える
        param ($tool)
        $dir = "$($tool.Work)\store\gram\営業"
        if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
        [void][IO.Directory]::CreateDirectory($dir)
        Copy-Item "${testDataDir}\compat\gram\v1\*" $dir
        return $dir
    }
}

Describe "前の版の gram 索引の作り直し" -Tag Gui {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
        $script:tool = newGuiTool $TestDrive
        $script:source = Join-Path $TestDrive "元のフォルダ\営業"
        newGuiSourceFolder $script:source
        $config = readGuiConfig $script:tool
        $config | Add-Member -NotePropertyName targetFolders -NotePropertyValue @(@{ name = "営業"; path = $script:source; enabled = $true }) -Force
        writeGuiConfig $script:tool.Dir $config
    }

    It "版 1 の索引があると、起動時に確認が 1 回出て、［作り直す］で版 2 に作り直される（本文インデックスは変わらない）" {
        $S = startGui $script:tool "G1"
        invokeGuiScene $S {
            setGuiStep $S "取り込んで索引を作る"
            selectGuiTab $S "IndexTab" "IndexingButton"
            startGuiIndexing $S
            waitGui $S "索引ができる" ${guiIndexTimeout} { Test-Path -LiteralPath "$($script:tool.Work)\store\gram\営業\toc.tsv" } | Out-Null
            waitGui $S "更新が終わる" ${guiIndexTimeout} { -not (testGuiIndexing $S) } | Out-Null
            closeGui $S
        }
        (readGramTocVersion "$($script:tool.Work)\store\gram\営業") | Should -Be 2
        $dir = useLegacyGram $script:tool
        (readGramTocVersion $dir) | Should -Be 1
        $before = getContentHash $script:tool

        $S = startGui $script:tool "G2"
        invokeGuiScene $S {
            setGuiStep $S "起動時の確認（作り直す）"
            $confirm = waitGuiWindow $S "作り直しの確認" -Id "HeadingText" -Text "高速化のためのインデックスを作り直しますか？" -Timeout ${guiIndexTimeout}
            getGuiText (findGui $confirm -Id "HintText") | Should -Be "前の版で作った 1 件のインデックスの、高速化のための部分を新しい形に作り直します。元のファイルは読み直しません。作り直さなくても検索はできます（結果は同じ）。"
            clickGuiByName $S $confirm "作り直す"
            waitGuiWindowClosed $S $confirm "作り直しの確認"
            waitGui $S "索引が版 2 になる" ${guiIndexTimeout} { (readGramTocVersion $dir) -eq 2 } | Out-Null
            waitGui $S "作り直しが終わる" ${guiIndexTimeout} { -not (testGuiIndexing $S) } | Out-Null
            closeGui $S
        }
        getContentHash $script:tool | Should -Be $before
    }

    It "［あとで］なら何もせず、索引は前の版のまま" {
        $dir = useLegacyGram $script:tool
        $S = startGui $script:tool "G3"
        invokeGuiScene $S {
            setGuiStep $S "起動時の確認（あとで）"
            answerGuiConfirm $S "作り直しの確認" "高速化のためのインデックスを作り直しますか？" "あとで" -Timeout ${guiIndexTimeout}
            waitGui $S "あとでのステータス" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "StatusText")) -like "高速化のためのインデックスは作り直していません。*"
            } | Out-Null
            closeGui $S
        }
        (readGramTocVersion $dir) | Should -Be 1
    }

    It "利用者の環境に触っていない（Office のプロセスの数も変わらない）" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}
