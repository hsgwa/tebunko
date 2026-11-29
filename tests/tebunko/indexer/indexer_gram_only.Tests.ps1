# 「索引だけ作る」回（前の版の gram 索引の作り直し。invokeGramOnlyBody）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\indexer\indexer_lib.ps1"

    function script:newGramOnlyWorkspace {
        # 本文インデックスと、前の版の gram 索引（見本）を持つワークスペースを作る。元のファイル・取り込み一覧は無い
        param ([string]$dir)
        $ws = newTestWorkspace @{} $dir
        foreach ($item in @(@("a", "A.xlsx", "モニター 27インチ"), @("b", "B.xlsx", "千代田区 見積書"))) {
            $path = "$($ws.IndexDir)\営業\$($item[0])\content_index.xlsx.001.tsv"
            [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($path)) | Out-Null
            writeContentIndexFile $path (convertToContentIndexText @(@{ Name = $item[1]; Places = @(@{ Place = "S"; Text = $item[2] }) }))
        }
        [System.IO.Directory]::CreateDirectory("$($ws.GramDir)\営業") | Out-Null
        Copy-Item "${testDataDir}\compat\gram\v1\*" "$($ws.GramDir)\営業"
        return $ws
    }

    function script:getContentHashes {
        param ($ws)
        return (@(Get-ChildItem $ws.IndexDir -Recurse -File | Sort-Object FullName | ForEach-Object { (Get-FileHash $_.FullName).Hash }) -join "|")
    }
}

Describe "索引だけ作る起動（GramOnly）" -Tag Io {
    It "クロールも Office の起動もせず、版 2 の索引ができ、本文インデックスは変わらない" {
        $workspace = newGramOnlyWorkspace "$TestDrive\go1"
        $before = getContentHashes $workspace
        Mock getTargetFolders { throw "取り込みの準備はしないはず" }
        $channel = newIndexerChannel -gramOnly $true
        $script:indexerEcho = $false
        $code = invokeIndexer $channel
        $channel.Error | Should -Be ""
        $code | Should -Be 0
        $channel.ExitCode | Should -Be 0
        (readGramToc "$($workspace.GramDir)\営業").Version | Should -Be 2
        @(findLegacyGramIndexNames $workspace.IndexDir $workspace.GramDir).Count | Should -Be 0
        getContentHashes $workspace | Should -Be $before
        [System.IO.File]::Exists($workspace.StatusFile) | Should -BeFalse
        $channel.Progress.Remaining | Should -Be 0
    }

    It "中止を求められたら、目録を書き換えず終了コード 2 で終わる（前の版のまま検索できる）" {
        $workspace = newGramOnlyWorkspace "$TestDrive\go2"
        $channel = newIndexerChannel -gramOnly $true
        $channel.Stop = $true
        $script:indexerEcho = $false
        $code = invokeIndexer $channel
        $code | Should -Be 2
        (readGramTocVersion "$($workspace.GramDir)\営業") | Should -Be 1
    }
}
