# PoC（画面の移し方を変える形）: 写したツールの screens.ps1 から、search_session.ps1 の直後（計測の口 poc_screen_hook.ps1 の前）に読み込む。
# 形は環境変数 TEBUNKO_POC_VARIANT で選ぶ（measure_screen.ps1 が起動ごとに渡す）。
#   base  … 今の製品のまま
#   chain … 1 回の移し（60 ms）で Queue が空にならなければ、タイマー（100 ms 後）を待たずに、次の移しを Dispatcher に積む（優先度 Background。入力と描画が先に動く）
#   cs    … ヒットを見出しに分ける繰り返しと、閉じた見出しを表に足す処理を C# にする（fast_types.cs。写しの FileGroup は C# の型）
#   fast  … cs と chain の両方

$script:pocVariant = $(if ($env:TEBUNKO_POC_VARIANT) { $env:TEBUNKO_POC_VARIANT } else { "base" })

if ($script:pocVariant -in @("cs", "fast")) {
    if (-not ("PocPump" -as [type])) { throw "PoC: C# の FileGroup が読み込まれていない（写しの形が違う）" }
    [PocPump]::KindOf = { param ($book) getContentIndexFileKind $book }
    [PocPump]::PlaceOf = { param ($book, $location, $kind) (getPlace $book $location $kind).Place }

    Set-Item -Path function:pocVariantOriginalFlushResults -Value ${function:flushResults}
    function flushResults {
        param ([switch]$SkipPaneHeight)
        # 閉じた見出しの分を C# で表に足し、残り（開いた見出し）は今の処理に任せる
        $added = 0
        if ($script:dirtyGroups.Count -gt 0 -and $script:filterText -eq "" -and !(testUiWorkRunning "resultTable")) {
            $added = [PocPump]::Flush($script:dirtyGroups, $script:resultItems)
        }
        if ($script:dirtyGroups.Count -gt 0) {
            pocVariantOriginalFlushResults -SkipPaneHeight:$SkipPaneHeight
        } elseif ($added -gt 0 -and !$SkipPaneHeight) {
            updateResultPaneHeight $script:resultItems.Count
        }
    }

    # search_session.ps1 の pumpSearch の繰り返しを [PocPump]::Drain にしたもの（後ろは同じ）
    function pumpSearch {
        $s = $script:search
        if ($null -eq $s) {
            $script:searchTimer.Stop()
            return
        }
        $shared = $s.Shared
        $script:hitCount += [PocPump]::Drain($shared.Queue, $script:fileGroups, $script:groupList, $script:dirtyGroups, ${searchPumpMilliseconds},
            [bool]$script:expandNew, [int]$script:expandRowLimit)
        flushResults
        if ($script:hitCount -gt 0 -and !$s.TraceFirstRow) {
            $s.TraceFirstRow = $true
            markTrace "search" "画面: 最初の行"
            markTrace "startup" "10 表に最初の行が出る"
        }
        showSearchProgress $s
        if (!$shared.Finished -and !$script:searchService.IsRunning()) {
            $shared.Error = $script:searchService.GetFailure()
            $shared.Finished = $true
        }
        if ($shared.Finished -and $shared.Queue.IsEmpty) {
            finishSearch
        }
    }
}

if ($script:pocVariant -in @("chain", "fast")) {
    $script:pocChainPending = $false
    Set-Item -Path function:pocVariantChainedPump -Value ${function:pumpSearch}
    function pumpSearch {
        pocVariantChainedPump
        $s = $script:search
        if ($null -ne $s -and !$s.Shared.Queue.IsEmpty -and !$script:pocChainPending) {
            # 移し残りがある: タイマーを待たずに次の回を積む。名前で呼ぶので、計測の口が包んだ pumpSearch が動く
            $script:pocChainPending = $true
            [void]$ui.ResultGrid.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
                $script:pocChainPending = $false
                safe { pumpSearch }
            })
        }
    }
}
