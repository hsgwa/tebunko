# 処理の記録（shared\core\trace.ps1）の区切りが、決めた場所に入っていることを確かめる（docs\design\testing\perf.md「処理の記録（trace）」の入れ所の表）。
# 区切りを消す・関数を作り替えるときに、記録が黙って欠けないようにする。
# 区切りを入れる場所: File（scripts\tebunko 以下のパス）・Function（囲む関数。ファイルの先頭から外れた処理は ""）・
# Category（区分）・Marks（その関数の中に markTrace "<区分>" "<名前の一部>" があること）・Writes（その関数の中に writeTrace "<区分>" があること）
${tracePoints} = @(
    @{ File = "ui\splash.ps1"; Function = "stepSplash"; Category = "startup"; Marks = @("stepSplash"); Writes = $false }
    @{ File = "ui\shell\startup.ps1"; Function = "loadStartupData"; Category = "startup"; Marks = @("06 "); Writes = $false }
    @{ File = "ui\index_tree.ps1"; Function = "applyIndexTreeData"; Category = "startup"; Marks = @("07 "); Writes = $false }
    @{ File = "ui\search\search_session.ps1"; Function = "markSearchSentTrace"; Category = "startup"; Marks = @("08 ", "09 "); Writes = $false }
    @{ File = "ui\search\search_session.ps1"; Function = "afterPumpSearch"; Category = "startup"; Marks = @("10 "); Writes = $false }
    @{ File = "ui\search\search_session.ps1"; Function = "finishSearch"; Category = "startup"; Marks = @("11 "); Writes = $true }
    @{ File = "ui\search\search_session.ps1"; Function = "markSearchSentTrace"; Category = "search"; Marks = @("送り"); Writes = $false }
    @{ File = "ui\search\search_session.ps1"; Function = "afterPumpSearch"; Category = "search"; Marks = @("最初の行", "取り出し終わり（", "flush の終わり"); Writes = $false }
    @{ File = "ui\search\search_session.ps1"; Function = "finishSearch"; Category = "search"; Marks = @("総数"); Writes = $true }
    @{ File = "search\search_run.ps1"; Function = "invokeSearchRequest"; Category = "search"; Marks = @("受け取り", "終わり"); Writes = $true }
    @{ File = "search\search_run.ps1"; Function = "invokeSearchRequestBody"; Category = "search"; Marks = @("gram 索引で絞り終え", "列挙の終わり", "searchContentIndex の終わり"); Writes = $false }
    @{ File = "ui\preview.ps1"; Function = "showDetail"; Category = "preview"; Marks = @("行を選ぶ"); Writes = $false }
    @{ File = "ui\preview.ps1"; Function = "applyDetail"; Category = "preview"; Marks = @("本文が入る"); Writes = $true }
    @{ File = "ui\preview.ps1"; Function = "startReadMore"; Category = "preview"; Marks = @("続きを読む: 始め"); Writes = $false }
    @{ File = "ui\preview.ps1"; Function = "applyReadMore"; Category = "preview"; Marks = @("続きを読む: 表に入る"); Writes = $true }
    @{ File = "ui\index\index_archive.ps1"; Function = "startIndexArchiveJob"; Category = "archive"; Marks = @("始め", "裏の仕事の終わり", "読み直しの終わり"); Writes = $true }
    @{ File = "ui\index\index_archive.ps1"; Function = "updateImportProgress"; Category = "archive"; Marks = @("最初の進み具合"); Writes = $false }
    @{ File = "ui\settings\settings.ps1"; Function = "startWorkspaceMove"; Category = "workspace"; Marks = @("移動の始め"); Writes = $false }
    @{ File = "ui\settings\settings.ps1"; Function = "finishWorkspaceMove"; Category = "workspace"; Marks = @("裏の移動の終わり", "画面の読み直しの終わり"); Writes = $true }
    @{ File = "ui\indexing_tab.ps1"; Function = "startIndexing"; Category = "index"; Marks = @("開始の押下"); Writes = $false }
    @{ File = "ui\indexing_tab.ps1"; Function = "confirmIndexingTargets"; Category = "index"; Marks = @("確認の画面を閉じる"); Writes = $false }
    @{ File = "ui\indexing_tab.ps1"; Function = "continueStartIndexing"; Category = "index"; Marks = @("インデクサのプロセスを起動"); Writes = $false }
    @{ File = "ui\indexing_tab.ps1"; Function = "updateIndexingProgress"; Category = "index"; Marks = @("最初の進み具合"); Writes = $false }
    @{ File = "ui\indexing_tab.ps1"; Function = "finishIndexing"; Category = "index"; Marks = @("終わりを受ける", "読み直しの終わり"); Writes = $true }
    @{ File = "ui\result_list.ps1"; Function = "writeResultTrace"; Category = "result"; Marks = @(); Writes = $true }
    @{ File = "ui\result_list.ps1"; Function = "setResultItems"; Category = "result"; Marks = @("setResultItems: 始め（項目の数", "setResultItems: 印を付け終え", "setResultItems: ObservableCollection を作り終え", "setResultItems: ItemsSource を入れ終え", "setResultItems: ScrollIntoView の前", "setResultItems: 終わり（ScrollIntoView"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "rebuildResults"; Category = "result"; Marks = @("rebuildResults: 始め（見出しの数", "rebuildResults: 行と続きの行を作り終え", "rebuildResults: getResultItems の終わり（項目の数", "rebuildResults: 終わり"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "applySort"; Category = "result"; Marks = @("並べ替え: 始め", "並べ替え: 鍵と行を作り終え", "並べ替え: sortGroupOrder の終わり", "並べ替え: resetShownRows の終わり", "並べ替え: 終わり"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "toggleFileGroup"; Category = "result"; Marks = @("見出しの開閉: 始め", "見出しの開閉: 行を作り終え（行の数", "見出しの開閉: 終わり（続きの行"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "showMoreGroupRows"; Category = "result"; Marks = @("続きの行: 始め", "続きの行: 行を作り終え", "続きの行: ScrollIntoView の前", "続きの行: 終わり（続きの行"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "setAllFileGroupsExpanded"; Category = "result"; Marks = @("すべて開く・折りたたむ: 始め", "すべて開く・折りたたむ: 上限と開閉を付け終え", "すべて開く・折りたたむ: 終わり"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "traceResultDrawn"; Category = "result"; Marks = @("表の描画: 並べて描き終え", "表の描画: 手が空いた"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "finishResults"; Category = "result"; Marks = @("検索の終わり: 始め", "検索の終わり: flushResults の終わり", "検索の終わり: 終わり"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "getExportHits"; Category = "result"; Marks = @("出力の準備: 始め", "出力の準備: 終わり（ファイルの数"); Writes = $false }
    @{ File = "ui\result_list.ps1"; Function = "getSelectedRows"; Category = "result"; Marks = @("選んだ行を集める: 始め", "選んだ行を集める: 終わり（行の数"); Writes = $false }
    @{ File = "ui\open_source.ps1"; Function = "copySelectedRows"; Category = "result"; Marks = @("コピー: 文字にし終え（行の数", "コピー: 終わり"); Writes = $false }
    @{ File = "ui\index_tree.ps1"; Function = "setAllIndexChecked"; Category = "target"; Marks = @("ツリーの全選択: 始め（付ける", "ツリーの全選択: 印を付け終え", "ツリーの全選択: saveSearchExcludes の終わり", "ツリーの全選択: 終わり"); Writes = $true }
    @{ File = "ui\index\index_list.ps1"; Function = "toggleAllIndexRows"; Category = "target"; Marks = @("一覧の全選択: 始め（付ける", "一覧の全選択: 印を付け終え", "一覧の全選択: 終わり"); Writes = $true }
    @{ File = "search\search_export.ps1"; Function = "invokeSearchExportTraced"; Category = "export"; Marks = @("司令: 受け取り", "司令: 終わり"); Writes = $true }
    @{ File = "search\search_export.ps1"; Function = "writeSearchExportBody"; Category = "export"; Marks = @("司令: 表の分を書き終え（件数"); Writes = $false }
)

# 操作の終わりに、結果の表の記録（区分 result）を書く関数（writeResultTrace を呼ぶ）: File・Function
${resultTraceWriters} = @(
    @{ File = "ui\result_list.ps1"; Function = "applySort" }
    @{ File = "ui\result_list.ps1"; Function = "toggleFileGroup" }
    @{ File = "ui\result_list.ps1"; Function = "showMoreGroupRows" }
    @{ File = "ui\result_list.ps1"; Function = "setAllFileGroupsExpanded" }
    @{ File = "ui\result_list.ps1"; Function = "finishResults" }
    @{ File = "ui\open_source.ps1"; Function = "copySelectedRows" }
    @{ File = "ui\open_source.ps1"; Function = "startExport" }
)

# 関数でない場所（窓のイベントの処理）の区切り: File・Category・Mark（ファイルにこの markTrace があること）
${traceFilePoints} = @(
    @{ File = "ui\shell\window_events.ps1"; Category = "startup"; Mark = "04 " }
    @{ File = "ui\shell\window_events.ps1"; Category = "startup"; Mark = "05 " }
    @{ File = "gui.ps1"; Category = "startup"; Mark = "01 " }
)

BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"

    function getTraceFunctionText {
        param ([string]$File, [string]$Function)

        $path = Join-Path "${scriptsDir}\tebunko" $File
        $tokens = $null
        $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
        $found = $ast.FindAll({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $Function }, $true)
        if ($found.Count -eq 0) { return $null }
        return $found[0].Extent.Text
    }
}

Describe "処理の記録の区切りの入れ所" -Tag Meta {
    It "<File> の <Function> に、<Category> の区切り <Marks> がある" -TestCases $tracePoints {
        $text = getTraceFunctionText $File $Function
        $text | Should -Not -BeNullOrEmpty -Because "$Function が $File に無い（関数を移した・名前を変えたときは、この表と perf.md の入れ所の表を直す）"
        foreach ($mark in $Marks) {
            $text | Should -Match ('markTrace\s+"' + $Category + '"\s+"[^"]*' + [regex]::Escape($mark)) -Because "区切り「$mark」"
        }
        if ($Writes) {
            $text | Should -Match ('writeTrace\s+"' + $Category + '"')
        }
    }

    It "<File> の <Function> は、終わりに結果の表の記録を書く（writeResultTrace）" -TestCases $resultTraceWriters {
        $text = getTraceFunctionText $File $Function
        $text | Should -Not -BeNullOrEmpty -Because "$Function が $File に無い（関数を移した・名前を変えたときは、この表と perf.md の入れ所の表を直す）"
        $text | Should -Match '(?m)^\s*writeResultTrace\s*$'
    }

    It "<File> に、<Category> の区切り「<Mark>」がある" -TestCases $traceFilePoints {
        $text = [System.IO.File]::ReadAllText((Join-Path "${scriptsDir}\tebunko" $File), [System.Text.Encoding]::UTF8)
        $text | Should -Match ('markTrace\s+"' + $Category + '"\s+"' + [regex]::Escape($Mark))
    }

    It "区分ごとに writeTrace が 1 か所以上ある（書かれない記録を作らない）" -TestCases @(
        @{ Category = "startup" }, @{ Category = "search" }, @{ Category = "preview" }, @{ Category = "archive" }, @{ Category = "workspace" }, @{ Category = "index" }
        @{ Category = "result" }, @{ Category = "target" }, @{ Category = "export" }
    ) {
        $hits = @(Get-ChildItem -LiteralPath "${scriptsDir}\tebunko" -Recurse -Filter "*.ps1" | Select-String -Pattern ('writeTrace\s+"' + $Category + '"'))
        $hits.Count | Should -BeGreaterThan 0
    }

    It "GetNewClosure() したスクリプトブロックの中に、markTrace・writeTrace を直接書かない（クロージャの中からは関数を名前で呼べない）" {
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($file in Get-ChildItem -LiteralPath "${scriptsDir}\tebunko" -Recurse -Filter "*.ps1") {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$null, [ref]$null)
            $closures = $ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($n.Member.Value)" -eq "GetNewClosure" -and $n.Expression -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)
            foreach ($closure in $closures) {
                $calls = $closure.Expression.FindAll({ param ($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in @("markTrace", "writeTrace") }, $true)
                foreach ($call in $calls) { $found.Add("$($file.Name):$($call.Extent.StartLineNumber)") }
            }
        }
        @($found) | Should -BeNullOrEmpty
    }

    It "markTrace・writeTrace に渡す区分は、決めた 9 つだけ" {
        $known = @("startup", "search", "preview", "archive", "workspace", "index", "result", "target", "export")
        $used = @(Get-ChildItem -LiteralPath "${scriptsDir}\tebunko" -Recurse -Filter "*.ps1" | Select-String -Pattern '(?:markTrace|writeTrace)\s+"([^"]+)"' |
            ForEach-Object { $_.Matches[0].Groups[1].Value } | Sort-Object -Unique)
        @($used | Where-Object { $known -notcontains $_ }) | Should -BeNullOrEmpty
    }
}
